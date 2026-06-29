"""
=========================================================
 SISTEM KASIR OFFLINE - TOKO MOCHI
 TTS: Google Text-to-Speech (gTTS) + fallback SAPI5
 UI sederhana, scrollable, tombol +/− di keranjang
 Manajemen riwayat via popup (hapus per item atau semua)
=========================================================
"""

import tkinter as tk
from tkinter import ttk, messagebox
import json
import os
import threading
import queue as pyqueue
from datetime import datetime, date
import tempfile
import time

# ---------- Library TTS ----------
try:
    from gtts import gTTS
    GTTS_AVAILABLE = True
except ImportError:
    GTTS_AVAILABLE = False

try:
    import pygame
    pygame.mixer.init()
    PYGAME_AVAILABLE = True
except ImportError:
    PYGAME_AVAILABLE = False

try:
    import win32com.client
    SAPI_AVAILABLE = True
except ImportError:
    SAPI_AVAILABLE = False

# =========================================================
# KONFIGURASI DATA
# =========================================================
DATA_DIR = "data_kasir"
MENU_FILE = os.path.join(DATA_DIR, "menu.json")
QUEUE_STATE_FILE = os.path.join(DATA_DIR, "queue_state.json")
PROCESSING_FILE = os.path.join(DATA_DIR, "antrian_proses.json")
HISTORY_FILE = os.path.join(DATA_DIR, "riwayat.json")

DEFAULT_MENU = {
    "Mochi Coklat": 5000,
    "Mochi Kacang Merah": 5000,
    "Mochi Strawberry": 6000,
    "Mochi Matcha": 6000,
    "Mochi Durian": 7000,
    "Mochi Keju": 6000,
}


def load_json(path, default):
    if not os.path.exists(path):
        return default
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return default


def save_json(path, data):
    os.makedirs(DATA_DIR, exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def format_rupiah(angka):
    return "Rp " + f"{int(angka):,}".replace(",", ".")


def get_unique_id(order):
    """Ambil unique_id dari order, buat fallback jika tidak ada."""
    if "unique_id" in order:
        return order["unique_id"]
    # fallback: gabungan nomor + jam order (atau jam selesai)
    jam = order.get("jam_selesai", order.get("jam_order", ""))
    return f"{order['nomor']}_{jam}"


# =========================================================
# MANAJEMEN NOMOR ANTRIAN
# =========================================================
class QueueNumberManager:
    def __init__(self):
        self.state = load_json(
            QUEUE_STATE_FILE, {"tanggal": str(date.today()), "nomor_terakhir": 0}
        )
        self._cek_reset_harian()

    def _cek_reset_harian(self):
        hari_ini = str(date.today())
        if self.state.get("tanggal") != hari_ini:
            self.state = {"tanggal": hari_ini, "nomor_terakhir": 0}
            save_json(QUEUE_STATE_FILE, self.state)

    def nomor_baru(self):
        self._cek_reset_harian()
        self.state["nomor_terakhir"] += 1
        save_json(QUEUE_STATE_FILE, self.state)
        return self.state["nomor_terakhir"]


# =========================================================
# SUARA ANTRIAN (gTTS + fallback SAPI5)
# =========================================================
class SuaraAntrian:
    def __init__(self):
        self._q = pyqueue.Queue()
        self._engine = None
        self._sapi_voice = None

        if GTTS_AVAILABLE and PYGAME_AVAILABLE:
            try:
                self._engine = self._speak_gtts
                print("[TTS] Menggunakan gTTS + pygame")
            except Exception as e:
                print(f"[TTS] Gagal init gTTS: {e}")
                self._engine = None
        else:
            if not GTTS_AVAILABLE:
                print("[TTS] gTTS tidak terinstall.")
            if not PYGAME_AVAILABLE:
                print("[TTS] pygame tidak terinstall.")

        if self._engine is None and SAPI_AVAILABLE:
            try:
                self._sapi_voice = win32com.client.Dispatch("SAPI.SpVoice")
                voices = self._sapi_voice.GetVoices()
                for v in voices:
                    desc = v.GetDescription().lower()
                    if 'indonesian' in desc or 'indonesia' in desc:
                        self._sapi_voice.Voice = v
                        print(f"[TTS] Voice SAPI: {v.GetDescription()}")
                        break
                self._engine = self._speak_sapi
                print("[TTS] Menggunakan SAPI5 (fallback)")
            except Exception as e:
                print(f"[TTS] Gagal init SAPI5: {e}")
                self._engine = None

        if self._engine is None:
            print("[TTS] TIDAK ADA ENGINE! Suara dicetak ke console.")
            self._engine = self._speak_dummy

        t = threading.Thread(target=self._worker, daemon=True)
        t.start()

    def _speak_gtts(self, teks):
        temp_path = None
        try:
            with tempfile.NamedTemporaryFile(delete=False, suffix=".mp3") as f:
                temp_path = f.name
            tts = gTTS(text=teks, lang="id", slow=False)
            tts.save(temp_path)

            pygame.mixer.music.load(temp_path)
            pygame.mixer.music.play()
            while pygame.mixer.music.get_busy():
                time.sleep(0.1)

            time.sleep(0.3)
            for _ in range(3):
                try:
                    os.unlink(temp_path)
                    break
                except Exception:
                    time.sleep(0.2)
        except Exception as e:
            print(f"[gTTS error] {e}")
            if self._sapi_voice is not None:
                try:
                    self._sapi_voice.Speak(teks)
                except Exception as e2:
                    print(f"[SAPI fallback error] {e2}")

    def _speak_sapi(self, teks):
        try:
            self._sapi_voice.Speak(teks)
        except Exception as e:
            print(f"[SAPI error] {e}")

    def _speak_dummy(self, teks):
        print(f"[TTS DUMMY] {teks}")

    def _worker(self):
        while True:
            teks = self._q.get()
            if teks is None:
                break
            self._engine(teks)

    def ucapkan(self, teks):
        self._q.put(teks)

    def panggil_nomor(self, nomor):
        teks = f"Nomor antrian {nomor}, pesanan Anda sudah siap. Silakan menuju kasir."
        self.ucapkan(teks)


# =========================================================
# APLIKASI UTAMA
# =========================================================
class KasirMochiApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Kasir Mochi - Sistem Antrian Offline")
        self.root.state('zoomed')
        self.root.minsize(1100, 650)

        self.menu = load_json(MENU_FILE, dict(DEFAULT_MENU))
        if not os.path.exists(MENU_FILE):
            save_json(MENU_FILE, self.menu)

        self.queue_mgr = QueueNumberManager()
        self.suara = SuaraAntrian()

        self.keranjang = []
        self.antrian_proses = load_json(PROCESSING_FILE, [])
        self.riwayat = load_json(HISTORY_FILE, [])

        self.root.bind("<F11>", self._toggle_fullscreen)
        self.fullscreen = False

        self._build_ui()
        self._refresh_antrian_proses()
        self._refresh_riwayat()
        self._refresh_cart()

    def _toggle_fullscreen(self, event=None):
        self.fullscreen = not self.fullscreen
        self.root.attributes("-fullscreen", self.fullscreen)

    # ---------------- UI BUILD ----------------
    def _build_ui(self):
        header = tk.Frame(self.root, bg="#7b3fa0", height=55)
        header.pack(fill="x", side="top")
        tk.Label(
            header,
            text="MOCHI - KASIR & ANTRIAN (F11 Fullscreen)",
            bg="#7b3fa0",
            fg="white",
            font=("Segoe UI", 16, "bold"),
        ).pack(pady=10)

        main = tk.Frame(self.root)
        main.pack(fill="both", expand=True, padx=8, pady=8)
        main.columnconfigure(0, weight=5)
        main.columnconfigure(1, weight=4)
        main.rowconfigure(0, weight=1)

        left = tk.Frame(main)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
        left.rowconfigure(0, weight=0)
        left.rowconfigure(1, weight=0)
        left.rowconfigure(2, weight=3)
        left.rowconfigure(3, weight=0)
        left.columnconfigure(0, weight=1)

        right = tk.Frame(main)
        right.grid(row=0, column=1, sticky="nsew")
        right.rowconfigure(0, weight=2)
        right.rowconfigure(1, weight=3)
        right.columnconfigure(0, weight=1)

        self._build_left_panel(left)
        self._build_right_panel(right)

    # ---------- LEFT PANEL ----------
    def _build_left_panel(self, parent):
        frame_menu = tk.LabelFrame(
            parent,
            text="Menu Mochi (klik untuk tambah ke keranjang)",
            font=("Segoe UI", 10, "bold"),
        )
        frame_menu.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        self.frame_menu_buttons = tk.Frame(frame_menu)
        self.frame_menu_buttons.pack(fill="x", padx=6, pady=6)
        self._render_menu_buttons()

        tk.Button(frame_menu, text="Kelola Menu", command=self._buka_kelola_menu).pack(
            anchor="e", padx=6, pady=(0, 6)
        )

        frame_manual = tk.LabelFrame(
            parent, text="Input Manual (nama & harga bebas)", font=("Segoe UI", 10, "bold")
        )
        frame_manual.grid(row=1, column=0, sticky="ew", pady=(0, 6))
        row = tk.Frame(frame_manual)
        row.pack(fill="x", padx=6, pady=6)
        tk.Label(row, text="Nama").grid(row=0, column=0, sticky="w")
        tk.Label(row, text="Harga").grid(row=0, column=1, sticky="w")
        tk.Label(row, text="Qty").grid(row=0, column=2, sticky="w")
        self.ent_nama_manual = tk.Entry(row, width=15)
        self.ent_harga_manual = tk.Entry(row, width=10)
        self.ent_qty_manual = tk.Entry(row, width=5)
        self.ent_qty_manual.insert(0, "1")
        self.ent_nama_manual.grid(row=1, column=0, padx=2)
        self.ent_harga_manual.grid(row=1, column=1, padx=2)
        self.ent_qty_manual.grid(row=1, column=2, padx=2)
        tk.Button(row, text="+ Tambah", command=self._tambah_manual).grid(
            row=1, column=3, padx=6
        )

        frame_cart = tk.LabelFrame(
            parent, text="Keranjang Pesanan (klik +/- untuk ubah qty)", font=("Segoe UI", 10, "bold")
        )
        frame_cart.grid(row=2, column=0, sticky="nsew", pady=(0, 6))
        frame_cart.rowconfigure(0, weight=1)
        frame_cart.columnconfigure(0, weight=1)

        canvas = tk.Canvas(frame_cart, borderwidth=0, highlightthickness=0)
        scrollbar = tk.Scrollbar(frame_cart, orient="vertical", command=canvas.yview)
        self.cart_inner = tk.Frame(canvas)
        self.cart_inner.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        canvas.create_window((0, 0), window=self.cart_inner, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        canvas.grid(row=0, column=0, sticky="nsew")
        scrollbar.grid(row=0, column=1, sticky="ns")

        btn_frame = tk.Frame(frame_cart)
        btn_frame.grid(row=1, column=0, columnspan=2, sticky="ew", padx=6, pady=4)
        tk.Button(btn_frame, text="Kosongkan Keranjang", command=self._kosongkan_cart).pack(side="left")

        frame_bayar = tk.LabelFrame(parent, text="Pembayaran", font=("Segoe UI", 10, "bold"))
        frame_bayar.grid(row=3, column=0, sticky="ew")
        self.lbl_total = tk.Label(
            frame_bayar, text="Total: Rp 0", font=("Segoe UI", 14, "bold"), fg="#7b3fa0"
        )
        self.lbl_total.pack(anchor="w", padx=6, pady=(6, 0))

        row2 = tk.Frame(frame_bayar)
        row2.pack(fill="x", padx=6, pady=6)
        tk.Label(row2, text="Uang Diterima:").grid(row=0, column=0, sticky="w")
        self.ent_bayar = tk.Entry(row2, width=15, font=("Segoe UI", 11))
        self.ent_bayar.grid(row=0, column=1, padx=6)
        self.lbl_kembalian = tk.Label(row2, text="Kembalian: Rp 0", font=("Segoe UI", 11))
        self.lbl_kembalian.grid(row=0, column=2, padx=10)
        self.ent_bayar.bind("<KeyRelease>", lambda e: self._hitung_kembalian())

        tk.Button(
            frame_bayar,
            text="PROSES PEMBAYARAN & AMBIL NOMOR ANTRIAN",
            bg="#2e8b57",
            fg="white",
            font=("Segoe UI", 11, "bold"),
            command=self._proses_pembayaran,
        ).pack(fill="x", padx=6, pady=(0, 8))

    # ---------- RIGHT PANEL ----------
    def _build_right_panel(self, parent):
        frame_proses = tk.LabelFrame(
            parent, text="Antrian Sedang Diproses (Dapur)", font=("Segoe UI", 10, "bold")
        )
        frame_proses.grid(row=0, column=0, sticky="nsew", pady=(0, 6))
        frame_proses.rowconfigure(0, weight=1)
        frame_proses.columnconfigure(0, weight=1)

        cols_proses = ("no", "item", "total", "jam")
        self.tree_proses = ttk.Treeview(frame_proses, columns=cols_proses, show="headings", height=8)
        headers_proses = [
            ("no", "No. Antrian", 80),
            ("item", "Pesanan", 220),
            ("total", "Total", 90),
            ("jam", "Jam Order", 80),
        ]
        for c, label, w in headers_proses:
            self.tree_proses.heading(c, text=label)
            self.tree_proses.column(c, width=w, anchor="center" if c != "item" else "w")

        vsb_proses = ttk.Scrollbar(frame_proses, orient="vertical", command=self.tree_proses.yview)
        hsb_proses = ttk.Scrollbar(frame_proses, orient="horizontal", command=self.tree_proses.xview)
        self.tree_proses.configure(yscrollcommand=vsb_proses.set, xscrollcommand=hsb_proses.set)

        self.tree_proses.grid(row=0, column=0, sticky="nsew")
        vsb_proses.grid(row=0, column=1, sticky="ns")
        hsb_proses.grid(row=1, column=0, sticky="ew")

        tk.Button(
            frame_proses,
            text="PANGGIL ANTRIAN TERPILIH (Suara Otomatis)",
            bg="#d35400",
            fg="white",
            font=("Segoe UI", 11, "bold"),
            command=self._panggil_antrian,
        ).grid(row=2, column=0, columnspan=2, sticky="ew", padx=6, pady=6)

        # Riwayat
        frame_riwayat = tk.LabelFrame(
            parent, text="Riwayat Pesanan Selesai", font=("Segoe UI", 10, "bold")
        )
        frame_riwayat.grid(row=1, column=0, sticky="nsew")
        frame_riwayat.rowconfigure(0, weight=1)
        frame_riwayat.columnconfigure(0, weight=1)

        cols_riwayat = ("no", "item", "total", "selesai")
        self.tree_riwayat = ttk.Treeview(frame_riwayat, columns=cols_riwayat, show="headings", height=8)
        headers_riwayat = [
            ("no", "No. Antrian", 80),
            ("item", "Pesanan", 220),
            ("total", "Total", 90),
            ("selesai", "Jam Selesai", 80),
        ]
        for c, label, w in headers_riwayat:
            self.tree_riwayat.heading(c, text=label)
            self.tree_riwayat.column(c, width=w, anchor="center" if c != "item" else "w")

        vsb_riwayat = ttk.Scrollbar(frame_riwayat, orient="vertical", command=self.tree_riwayat.yview)
        hsb_riwayat = ttk.Scrollbar(frame_riwayat, orient="horizontal", command=self.tree_riwayat.xview)
        self.tree_riwayat.configure(yscrollcommand=vsb_riwayat.set, xscrollcommand=hsb_riwayat.set)

        self.tree_riwayat.grid(row=0, column=0, sticky="nsew")
        vsb_riwayat.grid(row=0, column=1, sticky="ns")
        hsb_riwayat.grid(row=1, column=0, sticky="ew")

        btn_riwayat = tk.Frame(frame_riwayat)
        btn_riwayat.grid(row=2, column=0, columnspan=2, sticky="ew", padx=6, pady=6)

        tk.Button(btn_riwayat, text="Panggil Ulang (Suara) Item Terpilih",
                  command=self._panggil_ulang_riwayat).pack(side="left")

        tk.Button(btn_riwayat, text="Lihat Semua Riwayat",
                  command=self._lihat_semua_riwayat, bg="#3498db", fg="white").pack(side="left", padx=6)

        self.tree_riwayat.bind("<Double-1>", self._lihat_detail_riwayat)
        self.tree_proses.bind("<Double-1>", self._lihat_detail_proses)

    # =====================================================
    # RENDER MENU
    # =====================================================
    def _render_menu_buttons(self):
        for w in self.frame_menu_buttons.winfo_children():
            w.destroy()
        col_count = 3
        for i, (nama, harga) in enumerate(self.menu.items()):
            b = tk.Button(
                self.frame_menu_buttons,
                text=f"{nama}\n{format_rupiah(harga)}",
                width=16,
                height=2,
                bg="#f3e5f5",
                command=lambda n=nama, h=harga: self._tambah_dari_menu(n, h),
            )
            b.grid(row=i // col_count, column=i % col_count, padx=3, pady=3)

    # =====================================================
    # KERANJANG
    # =====================================================
    def _refresh_cart(self):
        for w in self.cart_inner.winfo_children():
            w.destroy()

        if not self.keranjang:
            tk.Label(self.cart_inner, text="Keranjang kosong", fg="gray").pack(pady=10)
        else:
            for idx, item in enumerate(self.keranjang):
                frame = tk.Frame(self.cart_inner, bd=1, relief="solid", padx=4, pady=4)
                frame.pack(fill="x", pady=2)

                lbl_nama = tk.Label(frame, text=item["nama"], font=("Segoe UI", 10), width=20, anchor="w")
                lbl_nama.pack(side="left", padx=(0, 10))

                lbl_harga = tk.Label(frame, text=format_rupiah(item["harga"]), font=("Segoe UI", 10), width=10, anchor="e")
                lbl_harga.pack(side="left", padx=(0, 10))

                qty_frame = tk.Frame(frame)
                qty_frame.pack(side="left")

                btn_minus = tk.Button(qty_frame, text="-", width=2, command=lambda i=idx: self._kurangi_qty(i))
                btn_minus.pack(side="left")
                lbl_qty = tk.Label(qty_frame, text=str(item["qty"]), font=("Segoe UI", 10), width=4)
                lbl_qty.pack(side="left")
                btn_plus = tk.Button(qty_frame, text="+", width=2, command=lambda i=idx: self._tambah_qty(i))
                btn_plus.pack(side="left")

                subtotal = item["harga"] * item["qty"]
                lbl_subtotal = tk.Label(frame, text=format_rupiah(subtotal), font=("Segoe UI", 10, "bold"), fg="#2e8b57")
                lbl_subtotal.pack(side="right", padx=(10, 0))

                btn_hapus = tk.Button(frame, text="✕", fg="red", command=lambda i=idx: self._hapus_item_cart(i))
                btn_hapus.pack(side="right", padx=(5, 0))

        total = sum(i["harga"] * i["qty"] for i in self.keranjang)
        self.lbl_total.config(text=f"Total: {format_rupiah(total)}")
        self._hitung_kembalian()

    def _tambah_qty(self, idx):
        self.keranjang[idx]["qty"] += 1
        self._refresh_cart()

    def _kurangi_qty(self, idx):
        if self.keranjang[idx]["qty"] > 1:
            self.keranjang[idx]["qty"] -= 1
        else:
            del self.keranjang[idx]
        self._refresh_cart()

    def _hapus_item_cart(self, idx):
        del self.keranjang[idx]
        self._refresh_cart()

    def _kosongkan_cart(self):
        if self.keranjang and messagebox.askyesno("Kosongkan Keranjang", "Yakin ingin mengosongkan keranjang?"):
            self.keranjang = []
            self._refresh_cart()

    def _tambah_dari_menu(self, nama, harga):
        for item in self.keranjang:
            if item["nama"] == nama and item["harga"] == harga:
                item["qty"] += 1
                self._refresh_cart()
                return
        self.keranjang.append({"nama": nama, "harga": harga, "qty": 1})
        self._refresh_cart()

    def _tambah_manual(self):
        nama = self.ent_nama_manual.get().strip()
        harga_str = self.ent_harga_manual.get().strip()
        qty_str = self.ent_qty_manual.get().strip() or "1"
        if not nama:
            messagebox.showwarning("Input Kurang", "Nama item tidak boleh kosong.")
            return
        try:
            harga = float(harga_str)
            qty = int(qty_str)
            if harga <= 0 or qty <= 0:
                raise ValueError
        except ValueError:
            messagebox.showwarning("Input Salah", "Harga dan Qty harus angka positif.")
            return
        for item in self.keranjang:
            if item["nama"] == nama and item["harga"] == harga:
                item["qty"] += qty
                self._refresh_cart()
                self.ent_nama_manual.delete(0, "end")
                self.ent_harga_manual.delete(0, "end")
                self.ent_qty_manual.delete(0, "end")
                self.ent_qty_manual.insert(0, "1")
                return
        self.keranjang.append({"nama": nama, "harga": harga, "qty": qty})
        self._refresh_cart()
        self.ent_nama_manual.delete(0, "end")
        self.ent_harga_manual.delete(0, "end")
        self.ent_qty_manual.delete(0, "end")
        self.ent_qty_manual.insert(0, "1")

    # =====================================================
    # PEMBAYARAN
    # =====================================================
    def _total_belanja(self):
        return sum(i["harga"] * i["qty"] for i in self.keranjang)

    def _hitung_kembalian(self):
        total = self._total_belanja()
        try:
            bayar = float(self.ent_bayar.get().strip() or 0)
        except ValueError:
            bayar = 0
        kembalian = bayar - total
        if kembalian >= 0:
            teks = f"Kembalian: {format_rupiah(kembalian)}"
            warna = "#2e8b57"
        else:
            teks = f"Kurang: {format_rupiah(-kembalian)}"
            warna = "#c0392b"
        self.lbl_kembalian.config(text=teks, fg=warna)

    def _proses_pembayaran(self):
        if not self.keranjang:
            messagebox.showwarning("Keranjang Kosong", "Belum ada item di keranjang.")
            return
        total = self._total_belanja()
        try:
            bayar = float(self.ent_bayar.get().strip() or 0)
        except ValueError:
            messagebox.showwarning("Input Salah", "Uang diterima harus berupa angka.")
            return
        if bayar < total:
            messagebox.showwarning("Uang Kurang", "Uang yang diterima kurang dari total belanja.")
            return

        kembalian = bayar - total
        nomor = self.queue_mgr.nomor_baru()

        # Buat unique_id: nomor + timestamp unik
        unique_id = f"{nomor}_{datetime.now().strftime('%H%M%S%f')}"

        order = {
            "unique_id": unique_id,
            "nomor": nomor,
            "items": list(self.keranjang),
            "total": total,
            "bayar": bayar,
            "kembalian": kembalian,
            "jam_order": datetime.now().strftime("%H:%M:%S"),
        }
        self.antrian_proses.append(order)
        save_json(PROCESSING_FILE, self.antrian_proses)
        self._refresh_antrian_proses()

        ringkas = "\n".join(f"- {i['nama']} x{i['qty']}" for i in order["items"])
        messagebox.showinfo(
            "Pembayaran Berhasil",
            f"NOMOR ANTRIAN ANDA: {nomor}\n\n{ringkas}\n\n"
            f"Total: {format_rupiah(total)}\n"
            f"Bayar: {format_rupiah(bayar)}\n"
            f"Kembalian: {format_rupiah(kembalian)}\n\n"
            f"Pesanan masuk ke dapur untuk diproses.",
        )

        self.keranjang = []
        self._refresh_cart()
        self.ent_bayar.delete(0, "end")
        self._hitung_kembalian()

    # =====================================================
    # ANTRIAN PROSES & RIWAYAT (dengan fallback unique_id)
    # =====================================================
    def _refresh_antrian_proses(self):
        for r in self.tree_proses.get_children():
            self.tree_proses.delete(r)
        for order in self.antrian_proses:
            uid = get_unique_id(order)
            ringkas = ", ".join(f"{i['nama']} x{i['qty']}" for i in order["items"])
            self.tree_proses.insert(
                "",
                "end",
                iid=uid,
                values=(order["nomor"], ringkas, format_rupiah(order["total"]), order["jam_order"]),
            )

    def _refresh_riwayat(self):
        for r in self.tree_riwayat.get_children():
            self.tree_riwayat.delete(r)
        for order in reversed(self.riwayat):
            uid = get_unique_id(order)
            ringkas = ", ".join(f"{i['nama']} x{i['qty']}" for i in order["items"])
            self.tree_riwayat.insert(
                "",
                "end",
                iid=uid,
                values=(
                    order["nomor"],
                    ringkas,
                    format_rupiah(order["total"]),
                    order.get("jam_selesai", "-"),
                ),
            )

    # =====================================================
    # PANGGIL ANTRIAN
    # =====================================================
    def _panggil_antrian(self):
        sel = self.tree_proses.selection()
        if not sel:
            messagebox.showinfo("Pilih Antrian", "Pilih nomor antrian yang sudah jadi.")
            return
        uid = sel[0]
        # cari order dengan unique_id
        order = None
        for o in self.antrian_proses:
            if get_unique_id(o) == uid:
                order = o
                break
        if not order:
            return

        self.suara.panggil_nomor(order["nomor"])

        order["jam_selesai"] = datetime.now().strftime("%H:%M:%S")
        self.antrian_proses = [o for o in self.antrian_proses if get_unique_id(o) != uid]
        self.riwayat.append(order)
        save_json(PROCESSING_FILE, self.antrian_proses)
        save_json(HISTORY_FILE, self.riwayat)

        self._refresh_antrian_proses()
        self._refresh_riwayat()

    def _panggil_ulang_riwayat(self):
        sel = self.tree_riwayat.selection()
        if not sel:
            messagebox.showinfo("Pilih Riwayat", "Pilih nomor antrian yang ingin dipanggil ulang.")
            return
        uid = sel[0]
        order = None
        for o in reversed(self.riwayat):
            if get_unique_id(o) == uid:
                order = o
                break
        if order:
            self.suara.panggil_nomor(order["nomor"])

    # =====================================================
    # LIHAT SEMUA RIWAYAT (POPUP) - pakai unique_id fallback
    # =====================================================
    def _lihat_semua_riwayat(self):
        if not self.riwayat:
            messagebox.showinfo("Info", "Riwayat kosong.")
            return

        win = tk.Toplevel(self.root)
        win.title("Manajemen Riwayat")
        win.geometry("750x500")
        win.transient(self.root)
        win.grab_set()

        frame = tk.Frame(win)
        frame.pack(fill="both", expand=True, padx=10, pady=10)

        cols = ("no", "item", "total", "selesai")
        tree = ttk.Treeview(frame, columns=cols, show="headings", height=12)
        vsb = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        hsb = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        headers = [
            ("no", "No. Antrian", 80),
            ("item", "Pesanan", 300),
            ("total", "Total", 100),
            ("selesai", "Jam Selesai", 100),
        ]
        for c, label, w in headers:
            tree.heading(c, text=label)
            tree.column(c, width=w, anchor="center" if c != "item" else "w")

        tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)

        # Isi data dengan unique_id (fallback)
        for order in reversed(self.riwayat):
            uid = get_unique_id(order)
            ringkas = ", ".join(f"{i['nama']} x{i['qty']}" for i in order["items"])
            tree.insert("", "end", iid=uid, values=(
                order["nomor"],
                ringkas,
                format_rupiah(order["total"]),
                order.get("jam_selesai", "-"),
            ))

        # Tombol aksi
        btn_frame = tk.Frame(win)
        btn_frame.pack(fill="x", padx=10, pady=(0, 10))

        def hapus_terpilih():
            sel = tree.selection()
            if not sel:
                messagebox.showinfo("Pilih Riwayat", "Pilih satu riwayat yang akan dihapus.")
                return
            uid = sel[0]
            # cari order dengan uid
            target = None
            for o in self.riwayat:
                if get_unique_id(o) == uid:
                    target = o
                    break
            if not target:
                return
            if messagebox.askyesno("Konfirmasi Hapus", f"Hapus riwayat antrian No. {target['nomor']}?"):
                self.riwayat = [o for o in self.riwayat if get_unique_id(o) != uid]
                save_json(HISTORY_FILE, self.riwayat)
                self._refresh_riwayat()
                # Refresh tree di popup
                for item in tree.get_children():
                    tree.delete(item)
                for o in reversed(self.riwayat):
                    uid2 = get_unique_id(o)
                    ringkas = ", ".join(f"{i['nama']} x{i['qty']}" for i in o["items"])
                    tree.insert("", "end", iid=uid2, values=(
                        o["nomor"],
                        ringkas,
                        format_rupiah(o["total"]),
                        o.get("jam_selesai", "-"),
                    ))
                if not self.riwayat:
                    messagebox.showinfo("Info", "Riwayat sudah kosong.")
                    win.destroy()

        def hapus_semua():
            if not self.riwayat:
                messagebox.showinfo("Info", "Riwayat sudah kosong.")
                return
            if messagebox.askyesno("Konfirmasi Hapus Semua", "Yakin ingin menghapus SEMUA riwayat?"):
                self.riwayat = []
                save_json(HISTORY_FILE, self.riwayat)
                self._refresh_riwayat()
                messagebox.showinfo("Berhasil", "Semua riwayat telah dihapus.")
                win.destroy()

        tk.Button(btn_frame, text="Hapus Terpilih", command=hapus_terpilih, bg="#e67e22", fg="white").pack(side="left", padx=5)
        tk.Button(btn_frame, text="Hapus Semua", command=hapus_semua, bg="#e74c3c", fg="white").pack(side="left", padx=5)
        tk.Button(btn_frame, text="Tutup", command=win.destroy).pack(side="right", padx=5)

    # =====================================================
    # DETAIL POPUP (Double-click)
    # =====================================================
    def _lihat_detail_proses(self, event):
        sel = self.tree_proses.selection()
        if not sel:
            return
        uid = sel[0]
        order = None
        for o in self.antrian_proses:
            if get_unique_id(o) == uid:
                order = o
                break
        if order:
            self._tampilkan_detail(order)

    def _lihat_detail_riwayat(self, event):
        sel = self.tree_riwayat.selection()
        if not sel:
            return
        uid = sel[0]
        order = None
        for o in reversed(self.riwayat):
            if get_unique_id(o) == uid:
                order = o
                break
        if order:
            self._tampilkan_detail(order)

    def _tampilkan_detail(self, order):
        detail = "\n".join(
            f"- {i['nama']} x{i['qty']} @ {format_rupiah(i['harga'])} = "
            f"{format_rupiah(i['harga'] * i['qty'])}"
            for i in order["items"]
        )
        messagebox.showinfo(
            f"Detail Antrian No. {order['nomor']}",
            f"{detail}\n\nTotal: {format_rupiah(order['total'])}\n"
            f"Jam Order: {order.get('jam_order', '-')}\n"
            f"Jam Selesai: {order.get('jam_selesai', '-')}",
        )

    # =====================================================
    # KELOLA MENU
    # =====================================================
    def _buka_kelola_menu(self):
        win = tk.Toplevel(self.root)
        win.title("Kelola Menu Mochi")
        win.geometry("380x420")

        lb = tk.Listbox(win, width=40)
        lb.pack(padx=10, pady=10, fill="both", expand=True)

        def refresh_lb():
            lb.delete(0, "end")
            for nama, harga in self.menu.items():
                lb.insert("end", f"{nama} - {format_rupiah(harga)}")

        refresh_lb()

        frm = tk.Frame(win)
        frm.pack(fill="x", padx=10, pady=(0, 10))
        ent_nama = tk.Entry(frm, width=18)
        ent_harga = tk.Entry(frm, width=10)
        ent_nama.grid(row=0, column=0, padx=2)
        ent_harga.grid(row=0, column=1, padx=2)

        def tambah_menu():
            nama = ent_nama.get().strip()
            try:
                harga = float(ent_harga.get().strip())
            except ValueError:
                messagebox.showwarning("Input Salah", "Harga harus berupa angka.")
                return
            if not nama:
                messagebox.showwarning("Input Kurang", "Nama tidak boleh kosong.")
                return
            self.menu[nama] = harga
            save_json(MENU_FILE, self.menu)
            refresh_lb()
            self._render_menu_buttons()
            ent_nama.delete(0, "end")
            ent_harga.delete(0, "end")

        def hapus_menu():
            sel = lb.curselection()
            if not sel:
                return
            nama = list(self.menu.keys())[sel[0]]
            del self.menu[nama]
            save_json(MENU_FILE, self.menu)
            refresh_lb()
            self._render_menu_buttons()

        tk.Button(frm, text="+ Tambah/Update", command=tambah_menu).grid(row=0, column=2, padx=4)
        tk.Button(win, text="Hapus Item Terpilih", command=hapus_menu).pack(pady=(0, 10))


# =========================================================
# MAIN
# =========================================================
def main():
    os.makedirs(DATA_DIR, exist_ok=True)
    if not os.path.exists(MENU_FILE):
        save_json(MENU_FILE, dict(DEFAULT_MENU))

    root = tk.Tk()
    app = KasirMochiApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()