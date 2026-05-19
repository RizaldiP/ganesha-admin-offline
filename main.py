import sqlite3
import os
import re
import subprocess
import shutil
import sys
import hashlib
from datetime import datetime
import customtkinter as ctk
from tkinter import messagebox, ttk, filedialog
from tkcalendar import DateEntry
from fpdf import FPDF
from docxtpl import DocxTemplate

ctk.set_appearance_mode("light")
ctk.set_default_color_theme("blue")

DB_FILE = "ptganesha.db"
DOC_DIR = "documents"


class Database:
    def __init__(self):
        self.conn = sqlite3.connect(DB_FILE)
        self.cursor = self.conn.cursor()
        self.create_tables()

    def create_tables(self):
        self.cursor.execute("""
            CREATE TABLE IF NOT EXISTS pekerjaan (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                kapal TEXT NOT NULL,
                pekerjaan TEXT NOT NULL,
                sumber TEXT NOT NULL,
                nilai REAL DEFAULT 0,
                kontrak TEXT NOT NULL,
                tgl_kontrak TEXT,
                no_kontrak TEXT,
                deadline TEXT,
                created_at TEXT DEFAULT (datetime('now','localtime'))
            )
        """)
        self.cursor.execute("""
            CREATE TABLE IF NOT EXISTS belanja (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                nama_barang TEXT NOT NULL,
                harga REAL DEFAULT 0,
                nama_toko TEXT NOT NULL,
                tgl_pembelian TEXT,
                created_at TEXT DEFAULT (datetime('now','localtime'))
            )
        """)
        self.cursor.execute("""
            CREATE TABLE IF NOT EXISTS kelengkapan_dokumen (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                kapal_id INTEGER NOT NULL,
                surat_izin_kerja TEXT,
                spektek_pekerjaan TEXT,
                daftar_belanja TEXT,
                dok_pra_kualifikasi INTEGER DEFAULT 0,
                dok_tagihan INTEGER DEFAULT 0,
                lelang INTEGER DEFAULT 0,
                tds TEXT,
                tdm TEXT,
                pengumuman_lelang TEXT,
                verifikasi_i INTEGER DEFAULT 0,
                verifikasi_ii INTEGER DEFAULT 0,
                verifikasi_iii INTEGER DEFAULT 0,
                created_at TEXT DEFAULT (datetime('now','localtime')),
                FOREIGN KEY (kapal_id) REFERENCES pekerjaan(id),
                UNIQUE(kapal_id)
            )
        """)
        # All new columns added via ALTER TABLE so indices are consistent
        for col in ["surat_penawaran_harga", "spk", "ba_mulai", "ba_selesai"]:
            try:
                self.cursor.execute(f"ALTER TABLE kelengkapan_dokumen ADD COLUMN {col} TEXT")
            except sqlite3.OperationalError:
                pass
        try:
            self.cursor.execute("ALTER TABLE kelengkapan_dokumen ADD COLUMN progres TEXT DEFAULT 'Penawaran Harga'")
        except sqlite3.OperationalError:
            pass
        try:
            self.cursor.execute("ALTER TABLE kelengkapan_dokumen ADD COLUMN catatan TEXT")
        except sqlite3.OperationalError:
            pass
        try:
            self.cursor.execute("ALTER TABLE kelengkapan_dokumen ADD COLUMN nilai_kontrak_deal REAL DEFAULT 0")
        except sqlite3.OperationalError:
            pass
        self.cursor.execute("""
            CREATE TABLE IF NOT EXISTS settings (
                key TEXT PRIMARY KEY,
                value TEXT NOT NULL
            )
        """)
        self.conn.commit()

    def get_setting(self, key, default=None):
        self.cursor.execute("SELECT value FROM settings WHERE key=?", (key,))
        row = self.cursor.fetchone()
        return row[0] if row else default

    def set_setting(self, key, value):
        self.cursor.execute("""
            INSERT OR REPLACE INTO settings (key, value) VALUES (?, ?)
        """, (key, value))
        self.conn.commit()

    def password_exists(self):
        val = self.get_setting("password_hash")
        return val is not None and val != ""

    def set_password(self, plain_password):
        h = hashlib.sha256(plain_password.encode()).hexdigest()
        self.set_setting("password_hash", h)

    def verify_password(self, plain_password):
        h = hashlib.sha256(plain_password.encode()).hexdigest()
        return h == self.get_setting("password_hash")

    # ── Pekerjaan CRUD ──

    def add_pekerjaan(self, data):
        self.cursor.execute("""
            INSERT INTO pekerjaan (kapal, pekerjaan, sumber, nilai, kontrak, tgl_kontrak, no_kontrak, deadline)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """, data)
        self.conn.commit()
        return self.cursor.lastrowid

    def update_pekerjaan(self, id, data):
        sql = """UPDATE pekerjaan SET kapal=?, pekerjaan=?, sumber=?, nilai=?,
                 kontrak=?, tgl_kontrak=?, no_kontrak=?, deadline=? WHERE id=?"""
        self.cursor.execute(sql, (*data, id))
        self.conn.commit()

    def delete_pekerjaan(self, id):
        self.cursor.execute("DELETE FROM pekerjaan WHERE id=?", (id,))
        self.conn.commit()

    def get_all_pekerjaan(self):
        self.cursor.execute("""
            SELECT id, kapal, pekerjaan, sumber, nilai, kontrak, tgl_kontrak, no_kontrak, deadline
            FROM pekerjaan ORDER BY id DESC
        """)
        return self.cursor.fetchall()

    def get_pekerjaan_by_id(self, id):
        self.cursor.execute("SELECT * FROM pekerjaan WHERE id=?", (id,))
        return self.cursor.fetchone()

    def search_pekerjaan(self, keyword):
        self.cursor.execute("""
            SELECT id, kapal, pekerjaan, sumber, nilai, kontrak, tgl_kontrak, no_kontrak, deadline
            FROM pekerjaan
            WHERE kapal LIKE ? OR pekerjaan LIKE ? OR sumber LIKE ? OR no_kontrak LIKE ?
            ORDER BY id DESC
        """, (f"%{keyword}%", f"%{keyword}%", f"%{keyword}%", f"%{keyword}%"))
        return self.cursor.fetchall()

    def get_all_kapal_list(self):
        self.cursor.execute("""
            SELECT id, kapal, pekerjaan FROM pekerjaan ORDER BY kapal ASC
        """)
        return self.cursor.fetchall()

    # ── Belanja CRUD ──

    def add_belanja(self, data):
        self.cursor.execute("""
            INSERT INTO belanja (nama_barang, harga, nama_toko, tgl_pembelian)
            VALUES (?, ?, ?, ?)
        """, data)
        self.conn.commit()
        return self.cursor.lastrowid

    def update_belanja(self, id, data):
        self.cursor.execute("""
            UPDATE belanja SET nama_barang=?, harga=?, nama_toko=?, tgl_pembelian=?
            WHERE id=?
        """, (*data, id))
        self.conn.commit()

    def delete_belanja(self, id):
        self.cursor.execute("DELETE FROM belanja WHERE id=?", (id,))
        self.conn.commit()

    def get_all_belanja(self):
        self.cursor.execute("""
            SELECT id, nama_barang, harga, nama_toko, tgl_pembelian
            FROM belanja ORDER BY id DESC
        """)
        return self.cursor.fetchall()

    def get_belanja_by_id(self, id):
        self.cursor.execute("SELECT * FROM belanja WHERE id=?", (id,))
        return self.cursor.fetchone()

    def search_belanja(self, keyword):
        self.cursor.execute("""
            SELECT id, nama_barang, harga, nama_toko, tgl_pembelian
            FROM belanja
            WHERE nama_barang LIKE ? OR nama_toko LIKE ?
            ORDER BY id DESC
        """, (f"%{keyword}%", f"%{keyword}%"))
        return self.cursor.fetchall()

    # ── Kelengkapan Dokumen CRUD ──

    def get_dokumen_by_kapal(self, kapal_id):
        self.cursor.execute("SELECT * FROM kelengkapan_dokumen WHERE kapal_id=?", (kapal_id,))
        return self.cursor.fetchone()

    def upsert_dokumen(self, kapal_id, data):
        existing = self.get_dokumen_by_kapal(kapal_id)
        if existing:
            sql = """UPDATE kelengkapan_dokumen SET
                surat_izin_kerja=?, spektek_pekerjaan=?, daftar_belanja=?,
                dok_pra_kualifikasi=?, dok_tagihan=?, lelang=?,
                tds=?, tdm=?, pengumuman_lelang=?,
                surat_penawaran_harga=?, spk=?, ba_mulai=?, ba_selesai=?,
                verifikasi_i=?, verifikasi_ii=?, verifikasi_iii=?,
                progres=?, catatan=?, nilai_kontrak_deal=?
                WHERE kapal_id=?"""
            self.cursor.execute(sql, (*data, kapal_id))
        else:
            sql = """INSERT INTO kelengkapan_dokumen
                (kapal_id, surat_izin_kerja, spektek_pekerjaan, daftar_belanja,
                 dok_pra_kualifikasi, dok_tagihan, lelang,
                 tds, tdm, pengumuman_lelang,
                 surat_penawaran_harga, spk, ba_mulai, ba_selesai,
                 verifikasi_i, verifikasi_ii, verifikasi_iii,
                 progres, catatan, nilai_kontrak_deal)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)"""
            self.cursor.execute(sql, (kapal_id, *data))
        self.conn.commit()

    # ── Database Export/Import ──

    def close(self):
        self.conn.close()

    def reconnect(self):
        self.conn = sqlite3.connect(DB_FILE)
        self.cursor = self.conn.cursor()

    def export_db(self, dest_path):
        self.close()
        shutil.copy2(DB_FILE, dest_path)
        self.reconnect()
        return True

    def import_db(self, src_path):
        self.close()
        shutil.copy2(src_path, DB_FILE)
        self.reconnect()
        self.create_tables()
        return True


class PDF(FPDF):
    def header(self):
        self.set_font("Helvetica", "B", 14)
        self.set_text_color(27, 58, 92)
        self.cell(0, 8, "PT GANESHA", 0, 1, "L")
        self.set_font("Helvetica", "", 8)
        self.set_text_color(100, 116, 139)
        self.cell(0, 4, self.page_title, 0, 1, "L")
        self.line(10, 22, 290, 22)
        self.ln(4)

    def footer(self):
        self.set_y(-15)
        self.set_font("Helvetica", "I", 7)
        self.set_text_color(150, 150, 150)
        self.cell(0, 10, f"Halaman {self.page_no()}/{{nb}}", 0, 0, "C")


def generate_pekerjaan_pdf(data, filepath="laporan.pdf"):
    pdf = PDF(orientation="L", unit="mm", format="A4")
    pdf.page_title = "Sistem Pencatatan Pekerjaan"
    pdf.alias_nb_pages()
    pdf.set_auto_page_break(auto=True, margin=20)
    pdf.add_page()

    pdf.set_font("Helvetica", "B", 11)
    pdf.set_text_color(27, 58, 92)
    pdf.cell(0, 7, "LAPORAN PEKERJAAN", 0, 1, "L")
    pdf.set_font("Helvetica", "", 8)
    pdf.set_text_color(100, 116, 139)
    pdf.cell(0, 5, f"Tanggal cetak: {datetime.now().strftime('%d %B %Y %H:%M')}", 0, 1, "L")
    pdf.ln(3)

    cols = [("No", 8), ("Kapal", 32), ("Pekerjaan", 38), ("Sumber", 28),
            ("Nilai (Rp)", 28), ("Kontrak", 22), ("Tgl Kontrak", 22),
            ("No Kontrak", 28), ("Deadline", 22)]
    widths = [c[1] for c in cols]
    total_w = sum(widths)

    pdf.set_font("Helvetica", "B", 8)
    pdf.set_fill_color(27, 58, 92)
    pdf.set_text_color(255, 255, 255)
    for i, (col, w) in enumerate(cols):
        pdf.cell(w, 7, col, 1, 0, "C" if i == 0 else "L", True)
    pdf.ln()

    pdf.set_font("Helvetica", "", 8)
    fill = False
    for idx, row in enumerate(data):
        if pdf.get_y() > 185:
            pdf.add_page()
            pdf.set_font("Helvetica", "B", 8)
            pdf.set_fill_color(27, 58, 92)
            pdf.set_text_color(255, 255, 255)
            for i, (col, w) in enumerate(cols):
                pdf.cell(w, 7, col, 1, 0, "C" if i == 0 else "L", True)
            pdf.ln()
            pdf.set_font("Helvetica", "", 8)

        nilai_str = f"Rp{row[4]:,.0f}" if row[4] else "Rp0"
        vals = [str(idx + 1), row[1], row[2], row[3], nilai_str,
                row[5], row[6] or "-", row[7] or "-", row[8] or "-"]

        if fill:
            pdf.set_fill_color(240, 244, 248)
        else:
            pdf.set_fill_color(255, 255, 255)

        pdf.set_text_color(30, 40, 50)
        for i, (val, w) in enumerate(zip(vals, widths)):
            align = "C" if i == 0 else "L"
            pdf.cell(w, 6, val, 1, 0, align, True)
        pdf.ln()
        fill = not fill

    total = sum(r[4] for r in data if r[4])
    pdf.ln(3)
    pdf.set_font("Helvetica", "B", 10)
    pdf.set_text_color(27, 58, 92)
    pdf.cell(total_w - 40, 7, f"Total Pekerjaan: {len(data)}", 0, 0, "R")
    pdf.cell(40, 7, f"Rp{total:,.0f}", 0, 1, "R")

    pdf.output(filepath)
    return filepath


def generate_belanja_pdf(data, filepath="laporan_belanja.pdf"):
    pdf = PDF(orientation="L", unit="mm", format="A4")
    pdf.page_title = "Sistem Pencatatan Belanja"
    pdf.alias_nb_pages()
    pdf.set_auto_page_break(auto=True, margin=20)
    pdf.add_page()

    pdf.set_font("Helvetica", "B", 11)
    pdf.set_text_color(27, 58, 92)
    pdf.cell(0, 7, "LAPORAN BELANJA", 0, 1, "L")
    pdf.set_font("Helvetica", "", 8)
    pdf.set_text_color(100, 116, 139)
    pdf.cell(0, 5, f"Tanggal cetak: {datetime.now().strftime('%d %B %Y %H:%M')}", 0, 1, "L")
    pdf.ln(3)

    cols = [("No", 10), ("Nama Barang", 60), ("Harga (Rp)", 40),
            ("Nama Toko", 60), ("Tgl Pembelian", 30)]
    widths = [c[1] for c in cols]
    total_w = sum(widths)

    pdf.set_font("Helvetica", "B", 8)
    pdf.set_fill_color(27, 58, 92)
    pdf.set_text_color(255, 255, 255)
    for i, (col, w) in enumerate(cols):
        pdf.cell(w, 7, col, 1, 0, "C" if i == 0 else "L", True)
    pdf.ln()

    pdf.set_font("Helvetica", "", 8)
    fill = False
    for idx, row in enumerate(data):
        if pdf.get_y() > 195:
            pdf.add_page()
            pdf.set_font("Helvetica", "B", 8)
            pdf.set_fill_color(27, 58, 92)
            pdf.set_text_color(255, 255, 255)
            for i, (col, w) in enumerate(cols):
                pdf.cell(w, 7, col, 1, 0, "C" if i == 0 else "L", True)
            pdf.ln()
            pdf.set_font("Helvetica", "", 8)

        harga_str = f"Rp{row[2]:,.0f}" if row[2] else "Rp0"
        vals = [str(idx + 1), row[1], harga_str, row[3], row[4] or "-"]

        if fill:
            pdf.set_fill_color(240, 244, 248)
        else:
            pdf.set_fill_color(255, 255, 255)

        pdf.set_text_color(30, 40, 50)
        for i, (val, w) in enumerate(zip(vals, widths)):
            align = "C" if i == 0 else "L"
            pdf.cell(w, 6, val, 1, 0, align, True)
        pdf.ln()
        fill = not fill

    total = sum(r[2] for r in data if r[2])
    pdf.ln(3)
    pdf.set_font("Helvetica", "B", 10)
    pdf.set_text_color(27, 58, 92)
    pdf.cell(total_w - 40, 7, f"Total Belanja: {len(data)}", 0, 0, "R")
    pdf.cell(40, 7, f"Rp{total:,.0f}", 0, 1, "R")

    pdf.output(filepath)
    return filepath


class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.db = Database()

        self.title("PT Ganesha")
        self.geometry("1200x720")
        self.minsize(1000, 650)

        self.show_auth()

    # ─────────────────────── AUTH ───────────────────────

    def show_auth(self):
        self.geometry("400x480")
        self.minsize(400, 480)

        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(0, weight=1)

        self.auth_frame = ctk.CTkFrame(self, corner_radius=16,
                                        fg_color="white")
        self.auth_frame.grid(row=0, column=0)

        inner = ctk.CTkFrame(self.auth_frame, fg_color="transparent")
        inner.pack(padx=60, pady=50)

        logo = ctk.CTkFrame(inner, fg_color="#1B3A5C", corner_radius=12,
                             width=60, height=60)
        logo.pack(pady=(0, 15))
        ctk.CTkLabel(logo, text="PG", font=("Segoe UI", 24, "bold"),
                      text_color="white").place(relx=0.5, rely=0.5,
                                                  anchor="center")

        ctk.CTkLabel(inner, text="PT GANESHA",
                      font=("Segoe UI", 22, "bold"),
                      text_color="#1B3A5C").pack()

        ctk.CTkLabel(inner, text="Aplikasi Perusahaan",
                      font=("Segoe UI", 11),
                      text_color="gray").pack(pady=(2, 20))

        if self.db.password_exists():
            ctk.CTkLabel(inner, text="Masuk ke Aplikasi",
                          font=("Segoe UI", 14, "bold")).pack()

            self.login_entry = ctk.CTkEntry(inner, placeholder_text="Password",
                                              font=("Segoe UI", 12),
                                              show="*", width=250, height=38)
            self.login_entry.pack(pady=(10, 5))
            self.login_entry.bind("<Return>", lambda e: self.do_login())
            self.login_entry.focus()

            self.login_btn = ctk.CTkButton(inner, text="Masuk",
                                             font=("Segoe UI", 13, "bold"),
                                             fg_color="#1B3A5C",
                                             hover_color="#2A5A8C",
                                             command=self.do_login,
                                             width=250, height=38)
            self.login_btn.pack(pady=(5, 0))
            self.login_error = ctk.CTkLabel(inner, text="",
                                              text_color="#E74C3C",
                                              font=("Segoe UI", 11))
            self.login_error.pack(pady=(5, 0))

            forgot = ctk.CTkButton(inner, text="Lupa Password?",
                                     font=("Segoe UI", 11),
                                     fg_color="transparent",
                                     hover_color="#F0F0F0",
                                     text_color="#7F8C8D",
                                     command=self.do_forgot_password,
                                     width=250, height=28)
            forgot.pack(pady=(0, 0))
        else:
            ctk.CTkLabel(inner, text="Buat Password Baru",
                          font=("Segoe UI", 14, "bold")).pack()

            self.pass1 = ctk.CTkEntry(inner, placeholder_text="Password baru",
                                        font=("Segoe UI", 12),
                                        show="*", width=250, height=38)
            self.pass1.pack(pady=(10, 5))
            self.pass1.focus()

            self.pass2 = ctk.CTkEntry(inner, placeholder_text="Konfirmasi password",
                                        font=("Segoe UI", 12),
                                        show="*", width=250, height=38)
            self.pass2.pack(pady=(0, 5))
            self.pass2.bind("<Return>", lambda e: self.do_create_password())

            self.create_btn = ctk.CTkButton(inner, text="Buat Password",
                                              font=("Segoe UI", 13, "bold"),
                                              fg_color="#1B3A5C",
                                              hover_color="#2A5A8C",
                                              command=self.do_create_password,
                                              width=250, height=38)
            self.create_btn.pack(pady=(5, 0))
            self.create_error = ctk.CTkLabel(inner, text="",
                                               text_color="#E74C3C",
                                               font=("Segoe UI", 11))
            self.create_error.pack(pady=(5, 0))

    def do_login(self):
        pw = self.login_entry.get()
        if not pw:
            self.login_error.configure(text="Masukkan password!")
            return
        if self.db.verify_password(pw):
            self.auth_frame.destroy()
            self.after(100, self.setup_main)
        else:
            self.login_error.configure(text="Password salah!")
            self.login_entry.delete(0, "end")
            self.login_entry.focus()

    def do_forgot_password(self):
        if messagebox.askyesno("Lupa Password",
                                "Password akan direset.\nData tetap aman.\nLanjutkan?"):
            self.db.set_setting("password_hash", "")
            messagebox.showinfo("Berhasil",
                                "Password telah direset.\nSilahkan buat password baru.")
            self.auth_frame.destroy()
            self.after(100, self.show_auth)

    def do_create_password(self):
        p1 = self.pass1.get()
        p2 = self.pass2.get()
        if not p1 or len(p1) < 4:
            self.create_error.configure(text="Password minimal 4 karakter!")
            return
        if p1 != p2:
            self.create_error.configure(text="Password tidak cocok!")
            return
        self.db.set_password(p1)
        self.auth_frame.destroy()
        self.after(100, self.setup_main)

    # ─────────────────────── LAYOUT ───────────────────────

    def setup_main(self):
        self.geometry("1200x720")
        self.minsize(1000, 650)

        self.current_page = None
        self.menu_btns = {}

        self.grid_columnconfigure(0, weight=0)
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        # Sidebar
        self.sidebar = ctk.CTkFrame(self, fg_color="#1B3A5C", width=230,
                                     corner_radius=0)
        self.sidebar.grid(row=0, column=0, sticky="ns")
        self.sidebar.grid_propagate(False)
        self.create_sidebar()

        # Content
        self.content = ctk.CTkFrame(self, fg_color="#F4F6F9", corner_radius=0)
        self.content.grid(row=0, column=1, sticky="nsew")
        self.content.grid_columnconfigure(0, weight=1)

        self.show_page("pekerjaan")
        self.after(500, self.check_auto_backup)

    def create_sidebar(self):
        # Logo
        logo_frame = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        logo_frame.pack(fill="x", padx=18, pady=(25, 25))

        logo = ctk.CTkFrame(logo_frame, fg_color="#2A5A8C", corner_radius=8,
                             width=36, height=36)
        logo.pack(side="left", padx=(0, 10))
        ctk.CTkLabel(logo, text="PG", font=("Segoe UI", 16, "bold"),
                      text_color="white").place(relx=0.5, rely=0.5,
                                                  anchor="center")

        ctk.CTkLabel(logo_frame, text="PT GANESHA",
                      font=("Segoe UI", 15, "bold"),
                      text_color="white").pack(side="left")

        sep = ctk.CTkFrame(self.sidebar, fg_color="#2A5A8C", height=1)
        sep.pack(fill="x", padx=18, pady=(0, 10))

        # Menu container
        self.menu_container = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        self.menu_container.pack(fill="x", padx=12)

        # ── Grup Pekerjaan (expandable) ──
        self.pekerjaan_group_expanded = True

        self.pekerjaan_header = ctk.CTkButton(
            self.menu_container, text="  Pekerjaan",
            font=("Segoe UI", 13, "bold"),
            fg_color="transparent",
            hover_color="#2A5A8C",
            text_color="white",
            anchor="w",
            height=36,
            corner_radius=8,
            command=self.toggle_pekerjaan_group
        )
        self.pekerjaan_header.pack(fill="x", pady=(0, 1))

        # Sub-frame untuk sub-menu pekerjaan
        self.pekerjaan_sub_frame = ctk.CTkFrame(self.menu_container,
                                                 fg_color="transparent")
        self.pekerjaan_sub_frame.pack(fill="x", padx=(0, 0))

        sub_menus = [
            ("pekerjaan", "     \u25b8  Data Pekerjaan"),
            ("dokumen", "     \u25b8  Kelengkapan Dokumen"),
        ]
        for key, label in sub_menus:
            btn = ctk.CTkButton(self.pekerjaan_sub_frame, text=label,
                                font=("Segoe UI", 11),
                                fg_color="transparent",
                                hover_color="#2A5A8C",
                                text_color="#8DB4E2",
                                anchor="w",
                                height=26,
                                corner_radius=4,
                                command=lambda k=key: self.show_page(k))
            btn.pack(fill="x", pady=1)
            self.menu_btns[key] = btn

        # Separator between menu groups
        sep2 = ctk.CTkFrame(self.menu_container, fg_color="#2A5A8C", height=1)
        sep2.pack(fill="x", pady=(6, 4))

        # ── Belanja ──
        self.belanja_btn = ctk.CTkButton(
            self.menu_container, text="  Catatan Belanja",
            font=("Segoe UI", 13, "bold"),
            fg_color="transparent",
            hover_color="#2A5A8C",
            text_color="white",
            anchor="w",
            height=36,
            corner_radius=8,
            command=lambda: self.show_page("belanja")
        )
        self.belanja_btn.pack(fill="x", pady=(2, 0))
        self.menu_btns["belanja"] = self.belanja_btn

        # Separator between menu groups
        sep3 = ctk.CTkFrame(self.menu_container, fg_color="#2A5A8C", height=1)
        sep3.pack(fill="x", pady=(6, 4))

        # ── Grup Buat Surat (expandable) ──
        self.buatsurat_group_expanded = True

        self.buatsurat_header = ctk.CTkButton(
            self.menu_container, text="  Buat Surat",
            font=("Segoe UI", 13, "bold"),
            fg_color="transparent",
            hover_color="#2A5A8C",
            text_color="white",
            anchor="w",
            height=36,
            corner_radius=8,
            command=self.toggle_buatsurat_group
        )
        self.buatsurat_header.pack(fill="x", pady=(0, 1))

        # Sub-frame untuk sub-menu buat surat
        self.buatsurat_sub_frame = ctk.CTkFrame(self.menu_container,
                                                  fg_color="transparent")
        self.buatsurat_sub_frame.pack(fill="x", padx=(0, 0))

        surat_menus = [
            ("surat_izin", "     \u25b8  Permohonan SIK - ASINTEL"),
            ("surat_izin_kasubwas", "     \u25b8  Permohonan SIK - KASUBWAS"),
            ("surat_btl", "     \u25b8  Permohonan BTL"),
            ("undangan_verif", "     \u25b8  Undangan Verifikasi"),
        ]
        for key, label in surat_menus:
            btn = ctk.CTkButton(self.buatsurat_sub_frame, text=label,
                                font=("Segoe UI", 11),
                                fg_color="transparent",
                                hover_color="#2A5A8C",
                                text_color="#8DB4E2",
                                anchor="w",
                                height=26,
                                corner_radius=4,
                                command=lambda k=key: self.show_page(k))
            btn.pack(fill="x", pady=1)
            self.menu_btns[key] = btn

        # Separator between menu groups
        sep4 = ctk.CTkFrame(self.menu_container, fg_color="#2A5A8C", height=1)
        sep4.pack(fill="x", pady=(6, 4))

        # ── Grup Settings (expandable) ──
        self.settings_group_expanded = True

        self.settings_header = ctk.CTkButton(
            self.menu_container, text="  Settings",
            font=("Segoe UI", 13, "bold"),
            fg_color="transparent",
            hover_color="#2A5A8C",
            text_color="white",
            anchor="w",
            height=36,
            corner_radius=8,
            command=self.toggle_settings_group
        )
        self.settings_header.pack(fill="x", pady=(0, 1))

        self.settings_sub_frame = ctk.CTkFrame(self.menu_container,
                                                  fg_color="transparent")
        self.settings_sub_frame.pack(fill="x", padx=(0, 0))

        settings_menus = [
            ("export_db", "     \u25b8  Export Database"),
            ("import_db", "     \u25b8  Import Database"),
        ]
        for key, label in settings_menus:
            btn = ctk.CTkButton(self.settings_sub_frame, text=label,
                                font=("Segoe UI", 11),
                                fg_color="transparent",
                                hover_color="#2A5A8C",
                                text_color="#8DB4E2",
                                anchor="w",
                                height=26,
                                corner_radius=4,
                                command=lambda k=key: self.handle_settings(k))
            btn.pack(fill="x", pady=1)
            self.menu_btns[key] = btn

        # Version
        ctk.CTkLabel(self.sidebar, text="v1.1",
                      font=("Segoe UI", 10),
                      text_color="#5A7DA8").pack(side="bottom", pady=12)

    def toggle_pekerjaan_group(self):
        self.pekerjaan_group_expanded = not self.pekerjaan_group_expanded
        if self.pekerjaan_group_expanded:
            self.pekerjaan_sub_frame.pack(fill="x", before=self.belanja_btn)
        else:
            self.pekerjaan_sub_frame.pack_forget()

    def toggle_buatsurat_group(self):
        self.buatsurat_group_expanded = not self.buatsurat_group_expanded
        if self.buatsurat_group_expanded:
            self.buatsurat_sub_frame.pack(fill="x")
        else:
            self.buatsurat_sub_frame.pack_forget()

    def toggle_settings_group(self):
        self.settings_group_expanded = not self.settings_group_expanded
        if self.settings_group_expanded:
            self.settings_sub_frame.pack(fill="x")
        else:
            self.settings_sub_frame.pack_forget()

    def handle_settings(self, action):
        if action == "export_db":
            self.export_database()
        elif action == "import_db":
            self.import_database()

    # ─────────────────────── PAGE SWITCHING ───────────────────────

    def show_page(self, page_name):
        self.current_page = page_name

        # Highlight active menu
        for key, btn in self.menu_btns.items():
            target = "white" if key == page_name else "#8DB4E2"
            btn.configure(text_color=target)

        # Ensure groups are expanded if sub-page
        if page_name in ("pekerjaan", "dokumen"):
            if not self.pekerjaan_group_expanded:
                self.pekerjaan_group_expanded = True
                self.pekerjaan_sub_frame.pack(fill="x", before=self.belanja_btn)
        if page_name in ("surat_izin", "surat_izin_kasubwas", "surat_btl", "undangan_verif"):
            if not self.buatsurat_group_expanded:
                self.buatsurat_group_expanded = True
                self.buatsurat_sub_frame.pack(fill="x")
        if page_name in ("export_db", "import_db"):
            if not self.settings_group_expanded:
                self.settings_group_expanded = True
                self.settings_sub_frame.pack(fill="x")

        # Clear content
        for w in self.content.winfo_children():
            w.destroy()

        if page_name == "pekerjaan":
            self.build_page_pekerjaan()
        elif page_name == "dokumen":
            self.build_page_dokumen()
        elif page_name == "belanja":
            self.build_page_belanja()

        elif page_name == "surat_izin":
            self.build_page_surat_izin()
        elif page_name == "surat_izin_kasubwas":
            self.build_page_surat_izin_kasubwas()
        elif page_name == "surat_btl":
            self.build_page_surat_btl()
        elif page_name == "undangan_verif":
            self.build_page_undangan_verif()

    # ════════════════════════════════════════════════
    #  PAGE: DATA PEKERJAAN
    # ════════════════════════════════════════════════

    def build_page_pekerjaan(self):
        self.pekerjaan = {}
        p = self.pekerjaan
        p["selected_id"] = None

        # Header
        hdr = ctk.CTkFrame(self.content, fg_color="#1B3A5C", height=70,
                            corner_radius=0)
        hdr.grid(row=0, column=0, sticky="ew")
        hdr.grid_propagate(False)

        container = ctk.CTkFrame(hdr, fg_color="transparent")
        container.pack(fill="both", expand=True, padx=30)

        title_frame = ctk.CTkFrame(container, fg_color="transparent")
        title_frame.pack(side="left", fill="y")

        ctk.CTkLabel(title_frame, text="Data Pekerjaan",
                      font=("Segoe UI", 20, "bold"),
                      text_color="#FFFFFF").pack(anchor="w", pady=(12, 0))
        ctk.CTkLabel(title_frame, text="Kelola data pekerjaan kapal",
                      font=("Segoe UI", 11),
                      text_color="#8DB4E2").pack(anchor="w")

        now = datetime.now().strftime("%d %B %Y")
        ctk.CTkLabel(container, text=now,
                      font=("Segoe UI", 12),
                      text_color="#8DB4E2").pack(side="right")

        # Scroll
        scroll = ctk.CTkScrollableFrame(self.content, fg_color="transparent",
                                         corner_radius=0)
        scroll.grid(row=1, column=0, sticky="nsew")
        scroll.grid_columnconfigure(0, weight=1)
        self.content.grid_rowconfigure(1, weight=1)

        # ── FORM ──
        form_frame = ctk.CTkFrame(scroll, corner_radius=12)
        form_frame.pack(fill="x", padx=20, pady=(15, 0))
        form_frame.grid_columnconfigure(tuple(range(4)), weight=1)

        p["entries"] = {}
        p["kontrak_var"] = ctk.StringVar(value="Belum Deal")

        field_defs = [
            ("Nama Kapal", "entry", 0, 0),
            ("Nama Pekerjaan", "entry", 0, 1),
            ("Sumber Pekerjaan", "entry", 0, 2),
            ("Nilai Pekerjaan (Rp)", "entry", 0, 3),
            ("Kontrak", "option", 1, 0),
            ("Tanggal Kontrak", "date", 1, 1),
            ("Nomor Kontrak", "entry", 1, 2),
            ("Deadline", "date", 1, 3),
        ]

        style = ttk.Style()
        style.theme_use("clam")
        style.configure("DateEntry", fieldbackground="white",
                         background="#1B3A5C", foreground="white",
                         arrowcolor="#1B3A5C")

        for label, ftype, row, col in field_defs:
            fr = ctk.CTkFrame(form_frame, fg_color="transparent")
            fr.grid(row=row, column=col, padx=8, pady=(10, 5), sticky="ew")
            fr.grid_columnconfigure(0, weight=1)

            ctk.CTkLabel(fr, text=label, font=("Segoe UI", 11, "bold"),
                          anchor="w").pack(fill="x")

            if ftype == "option":
                menu = ctk.CTkOptionMenu(
                    fr, values=["Belum Deal", "Sudah Deal"],
                    variable=p["kontrak_var"],
                    font=("Segoe UI", 12),
                    dropdown_font=("Segoe UI", 12),
                    fg_color="#E8F0FE",
                    button_color="#1B3A5C",
                    button_hover_color="#2A5A8C",
                    text_color="#1C2833",
                    dropdown_text_color="#1C2833",
                    dropdown_fg_color="#FFFFFF",
                    dynamic_resizing=False
                )
                menu.pack(fill="x", ipady=2)
                p["entries"][label] = menu

            elif ftype == "date":
                container = ctk.CTkFrame(fr, fg_color="white",
                                          corner_radius=6, border_width=1,
                                          border_color="#D0D5DD")
                container.pack(fill="x", ipady=0)

                p["entries"][label] = {}
                p["entries"][label]["frame"] = container

                date_entry = DateEntry(
                    container,
                    date_pattern="yyyy-mm-dd",
                    font=("Segoe UI", 11),
                    background="#1B3A5C",
                    foreground="white",
                    borderwidth=0,
                    arrowcolor="#1B3A5C",
                    selectbackground="#1B3A5C",
                    selectforeground="white",
                    normalbackground="white",
                    normalforeground="black",
                    weekendbackground="white",
                    weekendforeground="#E74C3C",
                    othermonthbackground="#F0F0F0",
                    othermonthforeground="#999",
                    headersbackground="#1B3A5C",
                    headersforeground="white",
                    state="readonly"
                )
                date_entry.pack(fill="x", padx=2, pady=2)
                date_entry.set_date(datetime.now())
                p["entries"][label]["widget"] = date_entry

                clear_btn = ctk.CTkButton(
                    container, text="X", width=20, height=20,
                    fg_color="transparent", hover_color="#E74C3C",
                    text_color="#999", font=("Segoe UI", 10),
                    command=lambda de=date_entry: de.set_date(datetime.now())
                )
            else:
                entry = ctk.CTkEntry(fr, font=("Segoe UI", 12), height=35)
                entry.pack(fill="x", ipady=2)
                p["entries"][label] = entry

        # Buttons
        btn_frame = ctk.CTkFrame(form_frame, fg_color="transparent")
        btn_frame.grid(row=2, column=0, columnspan=4, pady=(8, 12))

        p["add_btn"] = ctk.CTkButton(btn_frame, text="+ Tambah",
                                       font=("Segoe UI", 13, "bold"),
                                       fg_color="#1B3A5C",
                                       hover_color="#2A5A8C",
                                       command=self.add_pekerjaan,
                                       width=120)
        p["add_btn"].pack(side="left", padx=5)

        p["edit_btn"] = ctk.CTkButton(btn_frame, text="Edit",
                                        font=("Segoe UI", 13, "bold"),
                                        fg_color="#E67E22",
                                        hover_color="#D35400",
                                        command=self.edit_pekerjaan,
                                        width=100, state="disabled")
        p["edit_btn"].pack(side="left", padx=5)

        p["del_btn"] = ctk.CTkButton(btn_frame, text="Hapus",
                                       font=("Segoe UI", 13, "bold"),
                                       fg_color="#E74C3C",
                                       hover_color="#C0392B",
                                       command=self.delete_pekerjaan,
                                       width=100, state="disabled")
        p["del_btn"].pack(side="left", padx=5)

        ctk.CTkButton(btn_frame, text="Reset",
                       font=("Segoe UI", 13, "bold"),
                       fg_color="#7F8C8D",
                       hover_color="#616A6B",
                       command=self.reset_pekerjaan,
                       width=100).pack(side="left", padx=5)

        # ── TABLE ──
        table_frame = ctk.CTkFrame(scroll, corner_radius=12)
        table_frame.pack(fill="both", expand=True, padx=20, pady=(10, 20))
        table_frame.grid_columnconfigure(0, weight=1)
        table_frame.grid_rowconfigure(2, weight=1)

        # Search
        search_frame = ctk.CTkFrame(table_frame, fg_color="transparent")
        search_frame.pack(fill="x", padx=15, pady=(12, 5))

        ctk.CTkLabel(search_frame, text="Cari:",
                      font=("Segoe UI", 12)).pack(side="left", padx=(0, 8))

        p["search_entry"] = ctk.CTkEntry(search_frame,
                                           placeholder_text="Kapal / pekerjaan / sumber / no kontrak...",
                                           font=("Segoe UI", 12), height=32,
                                           width=350)
        p["search_entry"].pack(side="left")
        p["search_entry"].bind("<KeyRelease>", lambda e: self.search_pekerjaan())

        pdf_frame = ctk.CTkFrame(table_frame, fg_color="transparent")
        pdf_frame.pack(fill="x", padx=15, pady=(0, 6))

        ctk.CTkButton(pdf_frame, text="  Cetak PDF",
                       font=("Segoe UI", 12, "bold"),
                       fg_color="#1B3A5C",
                       hover_color="#2A5A8C",
                       command=self.pdf_pekerjaan_print,
                       width=110).pack(side="right", padx=(4, 0))

        ctk.CTkButton(pdf_frame, text="  Download PDF",
                       font=("Segoe UI", 12, "bold"),
                       fg_color="#27AE60",
                       hover_color="#219A52",
                       command=self.pdf_pekerjaan_download,
                       width=120).pack(side="right", padx=4)

        # Table header
        columns = ["ID", "Kapal", "Pekerjaan", "Sumber", "Nilai (Rp)",
                    "Kontrak", "Tgl Kontrak", "No Kontrak", "Deadline"]
        col_widths = [40, 120, 140, 100, 100, 95, 95, 100, 95]

        header_frame = ctk.CTkFrame(table_frame, fg_color="#1B3A5C",
                                     corner_radius=6)
        header_frame.pack(fill="x", padx=15, pady=(5, 2))

        for i, col in enumerate(columns):
            ctk.CTkLabel(header_frame, text=col,
                          font=("Segoe UI", 11, "bold"),
                          text_color="white",
                          width=col_widths[i]).pack(side="left", padx=2, pady=6)

        p["rows_frame"] = ctk.CTkFrame(table_frame, fg_color="transparent")
        p["rows_frame"].pack(fill="both", expand=True, padx=15, pady=(0, 12))

        self.load_pekerjaan_data()

    def load_pekerjaan_data(self, data=None):
        p = self.pekerjaan
        for w in p["rows_frame"].winfo_children():
            w.destroy()

        if data is None:
            data = self.db.get_all_pekerjaan()

        if not data:
            empty = ctk.CTkFrame(p["rows_frame"], fg_color="transparent")
            empty.pack(fill="both", expand=True, pady=40)
            ctk.CTkLabel(empty, text="Belum ada data pekerjaan",
                          font=("Segoe UI", 14), text_color="gray").pack()
            return

        widths = [40, 120, 140, 100, 100, 95, 95, 100, 95]
        for i, row in enumerate(data):
            bg = "white" if i % 2 == 0 else "#F4F6F9"
            fr = ctk.CTkFrame(p["rows_frame"], fg_color=bg, corner_radius=4)
            fr.pack(fill="x", pady=1)

            vals = [
                str(row[0]), row[1], row[2], row[3],
                f"Rp{row[4]:,.0f}" if row[4] else "Rp0",
                row[5], row[6] or "-", row[7] or "-", row[8] or "-"
            ]

            for j, val in enumerate(vals):
                if j == 5:
                    is_deal = val == "Sudah Deal"
                    badge_fg = "#27AE60" if is_deal else "#E74C3C"
                    badge_text = "white"
                    badge = ctk.CTkLabel(fr, text=f" {val} ",
                                          font=("Segoe UI", 11, "bold"),
                                          text_color=badge_text,
                                          fg_color=badge_fg,
                                          corner_radius=4,
                                          width=widths[j])
                    badge.pack(side="left", padx=2, pady=4)
                    badge.bind("<Button-1>",
                               lambda e, rid=row[0]: self.select_pekerjaan(rid))
                else:
                    lbl = ctk.CTkLabel(fr, text=val, width=widths[j],
                                        wraplength=widths[j],
                                        font=("Segoe UI", 11),
                                        anchor="w", text_color="#1C2833")
                    lbl.pack(side="left", padx=2, pady=5)
                    lbl.bind("<Button-1>",
                             lambda e, rid=row[0]: self.select_pekerjaan(rid))

    def select_pekerjaan(self, rid):
        p = self.pekerjaan
        p["selected_id"] = rid
        p["edit_btn"].configure(state="normal")
        p["del_btn"].configure(state="normal")

        row = self.db.get_pekerjaan_by_id(rid)
        if row:
            p["entries"]["Nama Kapal"].delete(0, "end")
            p["entries"]["Nama Kapal"].insert(0, row[1])
            p["entries"]["Nama Pekerjaan"].delete(0, "end")
            p["entries"]["Nama Pekerjaan"].insert(0, row[2])
            p["entries"]["Sumber Pekerjaan"].delete(0, "end")
            p["entries"]["Sumber Pekerjaan"].insert(0, row[3])

            p["entries"]["Nilai Pekerjaan (Rp)"].delete(0, "end")
            val = int(row[4]) if row[4] else 0
            p["entries"]["Nilai Pekerjaan (Rp)"].insert(0, str(val))

            p["kontrak_var"].set(row[5])

            tgl_k = row[6] if row[6] else datetime.now().strftime("%Y-%m-%d")
            try:
                p["entries"]["Tanggal Kontrak"]["widget"].set_date(
                    datetime.strptime(tgl_k, "%Y-%m-%d"))
            except:
                pass

            p["entries"]["Nomor Kontrak"].delete(0, "end")
            if row[7]:
                p["entries"]["Nomor Kontrak"].insert(0, row[7])

            deadline = row[8] if row[8] else datetime.now().strftime("%Y-%m-%d")
            try:
                p["entries"]["Deadline"]["widget"].set_date(
                    datetime.strptime(deadline, "%Y-%m-%d"))
            except:
                pass

    def get_pekerjaan_data(self):
        p = self.pekerjaan
        kapal = p["entries"]["Nama Kapal"].get().strip()
        pekerjaan = p["entries"]["Nama Pekerjaan"].get().strip()
        sumber = p["entries"]["Sumber Pekerjaan"].get().strip()
        nilai_str = p["entries"]["Nilai Pekerjaan (Rp)"].get().strip()
        kontrak = p["kontrak_var"].get()

        tgl_widget = p["entries"]["Tanggal Kontrak"]["widget"]
        tgl = tgl_widget.get()

        no = p["entries"]["Nomor Kontrak"].get().strip()
        deadline_widget = p["entries"]["Deadline"]["widget"]
        deadline = deadline_widget.get()

        if not all([kapal, pekerjaan, sumber]):
            messagebox.showwarning("Lengkapi",
                                    "Isi Nama Kapal, Pekerjaan, dan Sumber!")
            return None

        try:
            nilai_str_clean = nilai_str.replace(",", "").replace(".", "")
            nilai = float(nilai_str_clean) if nilai_str else 0
        except ValueError:
            messagebox.showwarning("Error", "Nilai pekerjaan harus angka!")
            return None

        if kontrak == "Sudah Deal" and not tgl:
            messagebox.showwarning("Lengkapi",
                                    "Tanggal kontrak wajib diisi jika sudah deal!")
            return None

        return (kapal, pekerjaan, sumber, nilai, kontrak,
                tgl or None, no or None, deadline or None)

    def add_pekerjaan(self):
        data = self.get_pekerjaan_data()
        if not data:
            return
        self.db.add_pekerjaan(data)
        self.reset_pekerjaan()
        messagebox.showinfo("Sukses", "Pekerjaan berhasil ditambahkan!")

    def edit_pekerjaan(self):
        p = self.pekerjaan
        if not p["selected_id"]:
            messagebox.showwarning("Pilih", "Pilih pekerjaan yang akan diedit!")
            return
        data = self.get_pekerjaan_data()
        if not data:
            return
        self.db.update_pekerjaan(p["selected_id"], data)
        self.reset_pekerjaan()
        messagebox.showinfo("Sukses", "Pekerjaan berhasil diupdate!")

    def delete_pekerjaan(self):
        p = self.pekerjaan
        if not p["selected_id"]:
            messagebox.showwarning("Pilih", "Pilih pekerjaan yang akan dihapus!")
            return
        if messagebox.askyesno("Konfirmasi", "Yakin hapus pekerjaan ini?"):
            self.db.delete_pekerjaan(p["selected_id"])
            self.reset_pekerjaan()
            messagebox.showinfo("Sukses", "Pekerjaan berhasil dihapus!")

    def search_pekerjaan(self):
        p = self.pekerjaan
        keyword = p["search_entry"].get().strip()
        if keyword:
            data = self.db.search_pekerjaan(keyword)
        else:
            data = self.db.get_all_pekerjaan()
        self.load_pekerjaan_data(data)

    def reset_pekerjaan(self):
        p = self.pekerjaan
        p["selected_id"] = None
        p["edit_btn"].configure(state="disabled")
        p["del_btn"].configure(state="disabled")
        for key, entry in p["entries"].items():
            if isinstance(entry, ctk.CTkEntry):
                entry.delete(0, "end")
        p["kontrak_var"].set("Belum Deal")
        for key in ["Tanggal Kontrak", "Deadline"]:
            p["entries"][key]["widget"].set_date(datetime.now())
        p["search_entry"].delete(0, "end")
        self.load_pekerjaan_data()

    def get_pekerjaan_current_data(self):
        p = self.pekerjaan
        keyword = p["search_entry"].get().strip()
        if keyword:
            return self.db.search_pekerjaan(keyword)
        return self.db.get_all_pekerjaan()

    def pdf_pekerjaan_download(self):
        data = self.get_pekerjaan_current_data()
        if not data:
            messagebox.showinfo("Kosong", "Tidak ada data untuk dicetak!")
            return

        filepath = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            filetypes=[("PDF files", "*.pdf")],
            initialfile=f"Laporan_Pekerjaan_{datetime.now().strftime('%Y%m%d')}.pdf"
        )
        if not filepath:
            return

        try:
            generate_pekerjaan_pdf(data, filepath)
            messagebox.showinfo("Sukses", f"PDF berhasil disimpan!\n{filepath}")
        except Exception as e:
            messagebox.showerror("Error", f"Gagal menyimpan PDF:\n{e}")

    def pdf_pekerjaan_print(self):
        data = self.get_pekerjaan_current_data()
        if not data:
            messagebox.showinfo("Kosong", "Tidak ada data untuk dicetak!")
            return

        temp_file = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                  "_temp_laporan_pekerjaan.pdf")
        if hasattr(sys, '_MEIPASS'):
            temp_file = os.path.join(os.environ.get('TEMP', ''),
                                      "_temp_laporan_pekerjaan.pdf")

        try:
            generate_pekerjaan_pdf(data, temp_file)
            subprocess.Popen([temp_file], shell=True)
            messagebox.showinfo("Cetak",
                                "File PDF telah dibuka.\nSilahkan cetak dari aplikasi PDF viewer.")
        except Exception as e:
            messagebox.showerror("Error", f"Gagal membuka PDF:\n{e}")

    # ════════════════════════════════════════════════
    #  PAGE: KELENGKAPAN DOKUMEN
    # ════════════════════════════════════════════════

    def build_page_dokumen(self):
        self.dokumen = {}
        d = self.dokumen
        d["selected_kapal_id"] = None

        # Header
        hdr = ctk.CTkFrame(self.content, fg_color="#1B3A5C", height=70,
                            corner_radius=0)
        hdr.grid(row=0, column=0, sticky="ew")
        hdr.grid_propagate(False)

        container = ctk.CTkFrame(hdr, fg_color="transparent")
        container.pack(fill="both", expand=True, padx=30)

        title_frame = ctk.CTkFrame(container, fg_color="transparent")
        title_frame.pack(side="left", fill="y")

        ctk.CTkLabel(title_frame, text="Kelengkapan Dokumen",
                      font=("Segoe UI", 20, "bold"),
                      text_color="#FFFFFF").pack(anchor="w", pady=(12, 0))
        ctk.CTkLabel(title_frame, text="Kelola dokumen kelengkapan pekerjaan kapal",
                      font=("Segoe UI", 11),
                      text_color="#8DB4E2").pack(anchor="w")

        now = datetime.now().strftime("%d %B %Y")
        ctk.CTkLabel(container, text=now,
                      font=("Segoe UI", 12),
                      text_color="#8DB4E2").pack(side="right")

        # Scroll
        scroll = ctk.CTkScrollableFrame(self.content, fg_color="transparent",
                                         corner_radius=0)
        scroll.grid(row=1, column=0, sticky="nsew")
        scroll.grid_columnconfigure(0, weight=1)
        self.content.grid_rowconfigure(1, weight=1)

        # ── Daftar Kapal ──
        table_frame = ctk.CTkFrame(scroll, corner_radius=12)
        table_frame.pack(fill="x", padx=20, pady=(15, 0))
        table_frame.grid_columnconfigure(0, weight=1)
        table_frame.grid_rowconfigure(1, weight=1)

        ctk.CTkLabel(table_frame, text="Daftar Pekerjaan Kapal",
                      font=("Segoe UI", 13, "bold"),
                      text_color="#1C2833").pack(anchor="w", padx=15,
                                                   pady=(10, 0))

        # Search
        search_frame = ctk.CTkFrame(table_frame, fg_color="transparent")
        search_frame.pack(fill="x", padx=15, pady=(5, 8))

        ctk.CTkLabel(search_frame, text="Cari:",
                      font=("Segoe UI", 12)).pack(side="left", padx=(0, 8))

        d["search_entry"] = ctk.CTkEntry(search_frame,
                                           placeholder_text="Kapal / pekerjaan...",
                                           font=("Segoe UI", 12), height=32,
                                           width=300)
        d["search_entry"].pack(side="left")
        d["search_entry"].bind("<KeyRelease>",
                                lambda e: self.load_dokumen_kapal_list())

        kapal_cols = ["ID", "Kapal", "Pekerjaan", "Sumber", "Kontrak"]
        kapal_widths = [40, 140, 160, 120, 100]

        header_frame = ctk.CTkFrame(table_frame, fg_color="#1B3A5C",
                                     corner_radius=6)
        header_frame.pack(fill="x", padx=15, pady=(0, 2))

        for i, col in enumerate(kapal_cols):
            ctk.CTkLabel(header_frame, text=col,
                          font=("Segoe UI", 11, "bold"),
                          text_color="white",
                          width=kapal_widths[i]).pack(side="left", padx=2,
                                                       pady=6)

        d["kapal_rows_frame"] = ctk.CTkFrame(table_frame, fg_color="transparent")
        d["kapal_rows_frame"].pack(fill="x", padx=15, pady=(0, 10))

        self.load_dokumen_kapal_list()

        # ── Detail Dokumen ──
        detail_frame = ctk.CTkFrame(scroll, corner_radius=12)
        detail_frame.pack(fill="x", padx=20, pady=(15, 0))

        ctk.CTkLabel(detail_frame, text="Dokumen Kapal Terpilih",
                      font=("Segoe UI", 13, "bold"),
                      text_color="#1C2833").pack(anchor="w", padx=20,
                                                   pady=(10, 0))

        d["detail_container"] = ctk.CTkFrame(detail_frame, fg_color="transparent")
        d["detail_container"].pack(fill="x", padx=20, pady=(5, 15))

        # Label status kapal terpilih
        d["kapal_status"] = ctk.CTkLabel(
            d["detail_container"],
            text="Belum ada kapal dipilih. Klik salah satu kapal dari daftar di atas.",
            font=("Segoe UI", 12),
            text_color="#7F8C8D"
        )
        d["kapal_status"].pack(anchor="w")

        # ── Progres Pekerjaan ──
        progres_label = ctk.CTkLabel(d["detail_container"], text="Progres Pekerjaan",
                                      font=("Segoe UI", 13, "bold"),
                                      text_color="#1C2833")
        progres_label.pack(anchor="w", pady=(12, 5))

        progres_row = ctk.CTkFrame(d["detail_container"], fg_color="transparent")
        progres_row.pack(fill="x")

        progres_options = [
            "Penawaran Harga", "Menunggu konfirmasi penawaran",
            "Survey Pekerjaan", "Pembelian Material",
            "Pembongkaran", "Perbaikan", "Pemasangan", "Finishing",
            "Verifikasi I", "Verifikasi II", "Verifikasi III",
            "Sea Trial", "Penagihan", "Proses Pencairan", "Dana Masuk",
            "Selesai pekerjaan"
        ]
        d["progres_var"] = ctk.StringVar(value=progres_options[0])
        d["progres_menu"] = ctk.CTkOptionMenu(
            progres_row, values=progres_options,
            variable=d["progres_var"],
            font=("Segoe UI", 12),
            dropdown_font=("Segoe UI", 12),
            fg_color="#E8F0FE",
            button_color="#1B3A5C",
            button_hover_color="#2A5A8C",
            text_color="#1C2833",
            dropdown_text_color="#1C2833",
            dropdown_fg_color="#FFFFFF",
            state="disabled",
            dynamic_resizing=False
        )
        d["progres_menu"].pack(fill="x", ipady=2)

        # ── Nilai Kontrak Deal ──
        nilai_deal_label = ctk.CTkLabel(d["detail_container"], text="Nilai Kontrak Deal (Rp)",
                                          font=("Segoe UI", 13, "bold"),
                                          text_color="#1C2833")
        nilai_deal_label.pack(anchor="w", pady=(12, 5))

        d["nilai_kontrak_deal"] = ctk.CTkEntry(d["detail_container"],
                                                 font=("Segoe UI", 12),
                                                 height=35,
                                                 placeholder_text="0",
                                                 state="disabled")
        d["nilai_kontrak_deal"].pack(fill="x", ipady=2)

        # ── Catatan ──
        catatan_label = ctk.CTkLabel(d["detail_container"], text="Catatan",
                                      font=("Segoe UI", 13, "bold"),
                                      text_color="#1C2833")
        catatan_label.pack(anchor="w", pady=(12, 5))

        d["catatan_text"] = ctk.CTkTextbox(d["detail_container"],
                                            font=("Segoe UI", 11),
                                            height=80,
                                            corner_radius=6,
                                            border_width=1,
                                            border_color="#D0D5DD",
                                            fg_color="white",
                                            text_color="#1C2833",
                                            wrap="word",
                                            state="disabled")
        d["catatan_text"].pack(fill="x", ipady=4)

        # ── Separator ──
        ctk.CTkFrame(d["detail_container"], fg_color="#E0E0E0",
                      height=1).pack(fill="x", pady=(12, 8))

        # Dokumen Upload fields
        d["file_refs"] = {}
        file_fields = [
            ("surat_izin_kerja", "Surat Izin Kerja", "PDF"),
            ("spektek_pekerjaan", "Spektek Pekerjaan", "PDF / Excel"),
            ("daftar_belanja", "Daftar Belanja", "PDF / Excel"),
            ("pengumuman_lelang", "Pengumuman Lelang", "PDF"),
            ("surat_penawaran_harga", "Surat Penawaran Harga", "PDF / Excel"),
            ("spk", "SPK (Surat Perintah Kerja)", "PDF"),
            ("ba_mulai", "BA Mulai", "PDF"),
            ("ba_selesai", "BA Selesai", "PDF"),
        ]

        for fkey, flabel, ftype in file_fields:
            row = ctk.CTkFrame(d["detail_container"], fg_color="transparent")
            row.pack(fill="x", pady=3)

            ctk.CTkLabel(row, text=flabel,
                          font=("Segoe UI", 12),
                          text_color="#1C2833",
                          width=200, anchor="w").pack(side="left")

            ctk.CTkLabel(row, text=f"({ftype})",
                          font=("Segoe UI", 10),
                          text_color="#7F8C8D",
                          width=90, anchor="w").pack(side="left")

            status = ctk.CTkLabel(row, text="Belum diupload",
                                   font=("Segoe UI", 11),
                                   text_color="#E74C3C",
                                   width=200, anchor="w")
            status.pack(side="left", padx=(10, 0))

            upload_btn = ctk.CTkButton(row, text="Pilih File",
                                        font=("Segoe UI", 11),
                                        fg_color="#1B3A5C",
                                        hover_color="#2A5A8C",
                                        width=90, height=28,
                                        state="disabled",
                                        command=lambda k=fkey: self.dok_upload(k))
            upload_btn.pack(side="left", padx=4)

            open_btn = ctk.CTkButton(row, text="Buka",
                                      font=("Segoe UI", 11),
                                      fg_color="#27AE60",
                                      hover_color="#219A52",
                                      width=70, height=28,
                                      state="disabled",
                                      command=lambda k=fkey: self.dok_open(k))
            open_btn.pack(side="left", padx=2)

            hapus_btn = ctk.CTkButton(row, text="Hapus",
                                       font=("Segoe UI", 11),
                                       fg_color="#E74C3C",
                                       hover_color="#C0392B",
                                       width=70, height=28,
                                       state="disabled",
                                       command=lambda k=fkey: self.dok_remove(k))
            hapus_btn.pack(side="left", padx=2)

            d["file_refs"][fkey] = {
                "status": status,
                "upload_btn": upload_btn,
                "open_btn": open_btn,
                "hapus_btn": hapus_btn,
                "path": None,
            }

        # ── Checkboxes ──
        cb_label = ctk.CTkLabel(d["detail_container"], text="Verifikasi Dokumen",
                                 font=("Segoe UI", 12, "bold"),
                                 text_color="#1C2833")
        cb_label.pack(anchor="w", pady=(15, 5))

        cb_inner = ctk.CTkFrame(d["detail_container"], fg_color="transparent")
        cb_inner.pack(fill="x")
        cb_inner.grid_columnconfigure(tuple(range(3)), weight=1)

        d["checkboxes"] = {}
        checkbox_fields = [
            ("dok_pra_kualifikasi", "Dok. Pra Kualifikasi", 0, 0, "#27AE60"),
            ("dok_tagihan", "Dok. Tagihan", 0, 1, "#2980B9"),
            ("lelang", "Lelang", 0, 2, "#8E44AD"),
            ("verifikasi_i", "Verifikasi I", 1, 0, "#E67E22"),
            ("verifikasi_ii", "Verifikasi II", 1, 1, "#D35400"),
            ("verifikasi_iii", "Verifikasi III", 1, 2, "#C0392B"),
        ]

        for ckey, clabel, crow, ccol, color in checkbox_fields:
            var = ctk.BooleanVar(value=False)
            cb = ctk.CTkCheckBox(cb_inner, text=clabel,
                                  variable=var,
                                  font=("Segoe UI", 12),
                                  fg_color=color,
                                  hover_color=color,
                                  checkmark_color="white",
                                  border_color="#B0BEC5",
                                  text_color="#1C2833")
            cb.grid(row=crow, column=ccol, sticky="w", padx=5, pady=4)
            d["checkboxes"][ckey] = var

        # ── TDS / TDM ──
        td_label = ctk.CTkLabel(d["detail_container"], text="Data Lainnya",
                                 font=("Segoe UI", 12, "bold"),
                                 text_color="#1C2833")
        td_label.pack(anchor="w", pady=(15, 5))

        tds_inner = ctk.CTkFrame(d["detail_container"], fg_color="transparent")
        tds_inner.pack(fill="x")
        tds_inner.grid_columnconfigure(tuple(range(2)), weight=1)

        style = ttk.Style()
        style.theme_use("clam")
        style.configure("DateEntry", fieldbackground="white",
                         background="#1B3A5C", foreground="white",
                         arrowcolor="#1B3A5C")

        d["td_entries"] = {}
        td_fields = [
            ("TDS", 0, 0),
            ("TDM", 0, 1),
        ]

        for tdlabel, tdrow, tdcol in td_fields:
            fr = ctk.CTkFrame(tds_inner, fg_color="transparent")
            fr.grid(row=tdrow, column=tdcol, sticky="ew", padx=5, pady=5)
            fr.grid_columnconfigure(0, weight=1)
            ctk.CTkLabel(fr, text=tdlabel, font=("Segoe UI", 11, "bold"),
                          anchor="w").pack(fill="x")

            container = ctk.CTkFrame(fr, fg_color="white",
                                      corner_radius=6, border_width=1,
                                      border_color="#D0D5DD")
            container.pack(fill="x", ipady=0)

            date_entry = DateEntry(
                container,
                date_pattern="yyyy-mm-dd",
                font=("Segoe UI", 11),
                background="#1B3A5C",
                foreground="white",
                borderwidth=0,
                arrowcolor="#1B3A5C",
                selectbackground="#1B3A5C",
                selectforeground="white",
                normalbackground="white",
                normalforeground="black",
                weekendbackground="white",
                weekendforeground="#E74C3C",
                othermonthbackground="#F0F0F0",
                othermonthforeground="#999",
                headersbackground="#1B3A5C",
                headersforeground="white",
                state="readonly"
            )
            date_entry.pack(fill="x", padx=2, pady=2)
            date_entry.set_date(datetime.now())
            d["td_entries"][tdlabel] = date_entry

        # ── Tombol ──
        btn_frame = ctk.CTkFrame(d["detail_container"], fg_color="transparent")
        btn_frame.pack(fill="x", pady=(15, 0))

        d["simpan_btn"] = ctk.CTkButton(btn_frame, text="Simpan",
                                          font=("Segoe UI", 13, "bold"),
                                          fg_color="#1B3A5C",
                                          hover_color="#2A5A8C",
                                          command=self.simpan_dokumen,
                                          width=120, state="disabled")
        d["simpan_btn"].pack(side="left", padx=5)

        ctk.CTkButton(btn_frame, text="Reset",
                       font=("Segoe UI", 13, "bold"),
                       fg_color="#7F8C8D",
                       hover_color="#616A6B",
                       command=self.reset_dokumen,
                       width=100).pack(side="left", padx=5)

    def load_dokumen_kapal_list(self, highlight_id=None):
        d = self.dokumen
        for w in d["kapal_rows_frame"].winfo_children():
            w.destroy()

        keyword = d.get("search_entry", None)
        if keyword:
            kw = keyword.get().strip()
            data = self.db.search_pekerjaan(kw) if kw else self.db.get_all_pekerjaan()
        else:
            data = self.db.get_all_pekerjaan()
        if not data:
            empty = ctk.CTkFrame(d["kapal_rows_frame"], fg_color="transparent")
            empty.pack(fill="both", expand=True, pady=10)
            ctk.CTkLabel(empty, text="Belum ada data pekerjaan",
                          font=("Segoe UI", 12), text_color="gray").pack()
            return

        widths = [40, 140, 160, 120, 100]
        for i, row in enumerate(data):
            bg = "white" if i % 2 == 0 else "#F4F6F9"
            if highlight_id and row[0] == highlight_id:
                bg = "#D4E6F1"
            fr = ctk.CTkFrame(d["kapal_rows_frame"], fg_color=bg,
                               corner_radius=4)
            fr.pack(fill="x", pady=1)

            vals = [str(row[0]), row[1], row[2], row[3], row[5]]
            for j, val in enumerate(vals):
                lbl = ctk.CTkLabel(fr, text=val, width=widths[j],
                                    wraplength=widths[j],
                                    font=("Segoe UI", 11),
                                    anchor="w", text_color="#1C2833")
                lbl.pack(side="left", padx=2, pady=5)
                lbl.bind("<Button-1>",
                         lambda e, rid=row[0]: self.on_dokumen_kapal_click(rid))

    def on_dokumen_kapal_click(self, kapal_id):
        d = self.dokumen
        d["selected_kapal_id"] = kapal_id

        # Highlight row and show kapal name
        self.load_dokumen_kapal_list(highlight_id=kapal_id)
        row = self.db.get_pekerjaan_by_id(kapal_id)
        kapal_name = row[1] if row else f"#{kapal_id}"
        d["kapal_status"].configure(
            text=f"Kapal: {kapal_name}",
            text_color="#1B3A5C"
        )

        # Enable form
        for ref in d["file_refs"].values():
            ref["upload_btn"].configure(state="normal")
        for entry in d["td_entries"].values():
            entry.configure(state="readonly")
        d["progres_menu"].configure(state="normal")
        d["nilai_kontrak_deal"].configure(state="normal")
        d["catatan_text"].configure(state="normal")
        d["simpan_btn"].configure(state="normal")

        # Load existing data
        dok_row = self.db.get_dokumen_by_kapal(kapal_id)
        if dok_row:
            fkey_col = {
                "surat_izin_kerja": 2,
                "spektek_pekerjaan": 3,
                "daftar_belanja": 4,
                "pengumuman_lelang": 10,
                "surat_penawaran_harga": 15,
                "spk": 16,
                "ba_mulai": 17,
                "ba_selesai": 18,
            }
            for fkey, col_idx in fkey_col.items():
                path = dok_row[col_idx]
                self.dok_update_file_ui(fkey, path)

            cb_map = {
                "dok_pra_kualifikasi": 5,
                "dok_tagihan": 6,
                "lelang": 7,
                "verifikasi_i": 11,
                "verifikasi_ii": 12,
                "verifikasi_iii": 13,
            }
            for ckey, col_idx in cb_map.items():
                val = dok_row[col_idx] or 0
                d["checkboxes"][ckey].set(bool(val))

            # Progres
            progres_val = dok_row[19] or "Penawaran Harga"
            d["progres_var"].set(progres_val)

            # Catatan
            d["catatan_text"].delete("1.0", "end")
            catatan_val = dok_row[20] or ""
            if catatan_val:
                d["catatan_text"].insert("1.0", catatan_val)

            # Nilai Kontrak Deal
            nilai_deal = dok_row[21] or 0
            d["nilai_kontrak_deal"].delete(0, "end")
            if nilai_deal:
                d["nilai_kontrak_deal"].insert(0, str(int(nilai_deal)))

            for tdkey, date_entry in d["td_entries"].items():
                col = 8 if tdkey == "TDS" else 9
                val = dok_row[col]
                try:
                    if val:
                        date_entry.set_date(datetime.strptime(val, "%Y-%m-%d"))
                    else:
                        date_entry.set_date(datetime.now())
                except:
                    date_entry.set_date(datetime.now())
        else:
            for fkey in d["file_refs"]:
                self.dok_update_file_ui(fkey, None)
            for ckey in d["checkboxes"]:
                d["checkboxes"][ckey].set(False)
            for entry in d["td_entries"].values():
                try:
                    entry.set_date(datetime.now())
                except:
                    pass
            d["progres_var"].set("Penawaran Harga")
            d["catatan_text"].delete("1.0", "end")
            d["nilai_kontrak_deal"].delete(0, "end")

    def dok_update_file_ui(self, fkey, path):
        d = self.dokumen
        ref = d["file_refs"][fkey]
        if path and os.path.exists(path):
            ref["path"] = path
            ref["status"].configure(text=os.path.basename(path),
                                     text_color="#27AE60")
            ref["open_btn"].configure(state="normal")
            ref["hapus_btn"].configure(state="normal")
        else:
            ref["path"] = None
            ref["status"].configure(text="Belum diupload", text_color="#E74C3C")
            ref["open_btn"].configure(state="disabled")
            ref["hapus_btn"].configure(state="disabled")

    def dok_upload(self, fkey):
        d = self.dokumen
        if not d["selected_kapal_id"]:
            return

        if fkey in ("surat_izin_kerja", "pengumuman_lelang", "spk", "ba_mulai", "ba_selesai"):
            ft = [("PDF files", "*.pdf")]
        elif fkey in ("spektek_pekerjaan", "daftar_belanja", "surat_penawaran_harga"):
            ft = [("PDF / Excel", "*.pdf *.xlsx *.xls"),
                   ("PDF files", "*.pdf"),
                   ("Excel files", "*.xlsx *.xls")]
        else:
            ft = [("All files", "*.*")]

        filepath = filedialog.askopenfilename(
            title="Pilih file untuk diupload",
            filetypes=ft
        )
        if not filepath:
            return

        os.makedirs(DOC_DIR, exist_ok=True)
        ext = os.path.splitext(filepath)[1]
        dest_name = f"{d['selected_kapal_id']}_{fkey}{ext}"
        dest = os.path.join(DOC_DIR, dest_name)

        try:
            shutil.copy2(filepath, dest)
            self.dok_update_file_ui(fkey, dest)
        except Exception as e:
            messagebox.showerror("Error", f"Gagal mengcopy file:\n{e}")

    def dok_open(self, fkey):
        ref = self.dokumen["file_refs"].get(fkey)
        if ref and ref["path"] and os.path.exists(ref["path"]):
            try:
                subprocess.Popen([ref["path"]], shell=True)
            except Exception as e:
                messagebox.showerror("Error", f"Gagal membuka file:\n{e}")

    def dok_remove(self, fkey):
        d = self.dokumen
        ref = d["file_refs"].get(fkey)
        if not ref or not ref["path"]:
            return
        if messagebox.askyesno("Konfirmasi", f"Hapus file {fkey}?"):
            try:
                if os.path.exists(ref["path"]):
                    os.remove(ref["path"])
            except:
                pass
            self.dok_update_file_ui(fkey, None)

    def simpan_dokumen(self):
        d = self.dokumen
        kapal_id = d["selected_kapal_id"]
        if not kapal_id:
            messagebox.showwarning("Pilih", "Pilih kapal terlebih dahulu!")
            return

        try:
            tds_val = d["td_entries"]["TDS"].get()
            tdm_val = d["td_entries"]["TDM"].get()
        except Exception:
            tds_val = ""
            tdm_val = ""

        data = (
            d["file_refs"]["surat_izin_kerja"]["path"],
            d["file_refs"]["spektek_pekerjaan"]["path"],
            d["file_refs"]["daftar_belanja"]["path"],
            int(d["checkboxes"]["dok_pra_kualifikasi"].get()),
            int(d["checkboxes"]["dok_tagihan"].get()),
            int(d["checkboxes"]["lelang"].get()),
            tds_val,
            tdm_val,
            d["file_refs"]["pengumuman_lelang"]["path"],
            d["file_refs"]["surat_penawaran_harga"]["path"],
            d["file_refs"]["spk"]["path"],
            d["file_refs"]["ba_mulai"]["path"],
            d["file_refs"]["ba_selesai"]["path"],
            int(d["checkboxes"]["verifikasi_i"].get()),
            int(d["checkboxes"]["verifikasi_ii"].get()),
            int(d["checkboxes"]["verifikasi_iii"].get()),
            d["progres_var"].get(),
            d["catatan_text"].get("1.0", "end-1c"),
            float(d["nilai_kontrak_deal"].get().replace(",", "").replace(".", "") or 0),
        )

        try:
            self.db.upsert_dokumen(kapal_id, data)
            messagebox.showinfo("Sukses", "Dokumen berhasil disimpan!")
        except Exception as e:
            messagebox.showerror("Error", f"Gagal menyimpan:\n{e}")

    def reset_dokumen(self):
        d = self.dokumen
        d["selected_kapal_id"] = None
        d["kapal_status"].configure(
            text="Belum ada kapal dipilih. Klik salah satu kapal dari daftar di atas.",
            text_color="#7F8C8D"
        )
        for fkey in d["file_refs"]:
            ref = d["file_refs"][fkey]
            ref["upload_btn"].configure(state="disabled")
            self.dok_update_file_ui(fkey, None)
        for ckey in d["checkboxes"]:
            d["checkboxes"][ckey].set(False)
        for entry in d["td_entries"].values():
            try:
                entry.set_date(datetime.now())
                entry.configure(state="disabled")
            except:
                pass
        d["progres_var"].set("Penawaran Harga")
        d["progres_menu"].configure(state="disabled")
        d["catatan_text"].configure(state="disabled")
        d["catatan_text"].delete("1.0", "end")
        d["nilai_kontrak_deal"].configure(state="disabled")
        d["nilai_kontrak_deal"].delete(0, "end")
        d["simpan_btn"].configure(state="disabled")
        self.load_dokumen_kapal_list()

    # ════════════════════════════════════════════════
    #  PAGE: CATATAN BELANJA
    # ════════════════════════════════════════════════

    def build_page_belanja(self):
        self.belanja = {}
        b = self.belanja
        b["selected_id"] = None

        hdr = ctk.CTkFrame(self.content, fg_color="#1B3A5C", height=70,
                            corner_radius=0)
        hdr.grid(row=0, column=0, sticky="ew")
        hdr.grid_propagate(False)

        container = ctk.CTkFrame(hdr, fg_color="transparent")
        container.pack(fill="both", expand=True, padx=30)

        title_frame = ctk.CTkFrame(container, fg_color="transparent")
        title_frame.pack(side="left", fill="y")

        ctk.CTkLabel(title_frame, text="Catatan Belanja",
                      font=("Segoe UI", 20, "bold"),
                      text_color="#FFFFFF").pack(anchor="w", pady=(12, 0))
        ctk.CTkLabel(title_frame, text="Kelola catatan belanja harian",
                      font=("Segoe UI", 11),
                      text_color="#8DB4E2").pack(anchor="w")

        now = datetime.now().strftime("%d %B %Y")
        ctk.CTkLabel(container, text=now,
                      font=("Segoe UI", 12),
                      text_color="#8DB4E2").pack(side="right")

        scroll = ctk.CTkScrollableFrame(self.content, fg_color="transparent",
                                         corner_radius=0)
        scroll.grid(row=1, column=0, sticky="nsew")
        scroll.grid_columnconfigure(0, weight=1)
        self.content.grid_rowconfigure(1, weight=1)

        # ── FORM ──
        form_frame = ctk.CTkFrame(scroll, corner_radius=12)
        form_frame.pack(fill="x", padx=20, pady=(15, 0))
        form_frame.grid_columnconfigure(tuple(range(4)), weight=1)

        b["entries"] = {}

        belanja_fields = [
            ("Nama Barang", "entry", 0, 0),
            ("Harga (Rp)", "entry", 0, 1),
            ("Nama Toko", "entry", 0, 2),
            ("Tanggal Pembelian", "date", 0, 3),
        ]

        style = ttk.Style()
        style.theme_use("clam")
        style.configure("DateEntry", fieldbackground="white",
                         background="#1B3A5C", foreground="white",
                         arrowcolor="#1B3A5C")

        for label, ftype, row, col in belanja_fields:
            fr = ctk.CTkFrame(form_frame, fg_color="transparent")
            fr.grid(row=row, column=col, padx=8, pady=(10, 5), sticky="ew")
            fr.grid_columnconfigure(0, weight=1)

            ctk.CTkLabel(fr, text=label, font=("Segoe UI", 11, "bold"),
                          anchor="w").pack(fill="x")

            if ftype == "date":
                container = ctk.CTkFrame(fr, fg_color="white",
                                          corner_radius=6, border_width=1,
                                          border_color="#D0D5DD")
                container.pack(fill="x", ipady=0)

                b["entries"][label] = {}
                b["entries"][label]["frame"] = container

                date_entry = DateEntry(
                    container,
                    date_pattern="yyyy-mm-dd",
                    font=("Segoe UI", 11),
                    background="#1B3A5C",
                    foreground="white",
                    borderwidth=0,
                    arrowcolor="#1B3A5C",
                    selectbackground="#1B3A5C",
                    selectforeground="white",
                    normalbackground="white",
                    normalforeground="black",
                    weekendbackground="white",
                    weekendforeground="#E74C3C",
                    othermonthbackground="#F0F0F0",
                    othermonthforeground="#999",
                    headersbackground="#1B3A5C",
                    headersforeground="white",
                    state="readonly"
                )
                date_entry.pack(fill="x", padx=2, pady=2)
                date_entry.set_date(datetime.now())
                b["entries"][label]["widget"] = date_entry

                clear_btn = ctk.CTkButton(
                    container, text="X", width=20, height=20,
                    fg_color="transparent", hover_color="#E74C3C",
                    text_color="#999", font=("Segoe UI", 10),
                    command=lambda de=date_entry: de.set_date(datetime.now())
                )
                clear_btn.pack(side="right", padx=(0, 4))
            else:
                entry = ctk.CTkEntry(fr, font=("Segoe UI", 12), height=35)
                entry.pack(fill="x", ipady=2)
                b["entries"][label] = entry

        btn_frame = ctk.CTkFrame(form_frame, fg_color="transparent")
        btn_frame.grid(row=1, column=0, columnspan=4, pady=(8, 12))

        b["add_btn"] = ctk.CTkButton(btn_frame, text="+ Tambah",
                                       font=("Segoe UI", 13, "bold"),
                                       fg_color="#1B3A5C",
                                       hover_color="#2A5A8C",
                                       command=self.add_belanja,
                                       width=120)
        b["add_btn"].pack(side="left", padx=5)

        b["edit_btn"] = ctk.CTkButton(btn_frame, text="Edit",
                                        font=("Segoe UI", 13, "bold"),
                                        fg_color="#E67E22",
                                        hover_color="#D35400",
                                        command=self.edit_belanja,
                                        width=100, state="disabled")
        b["edit_btn"].pack(side="left", padx=5)

        b["del_btn"] = ctk.CTkButton(btn_frame, text="Hapus",
                                       font=("Segoe UI", 13, "bold"),
                                       fg_color="#E74C3C",
                                       hover_color="#C0392B",
                                       command=self.delete_belanja,
                                       width=100, state="disabled")
        b["del_btn"].pack(side="left", padx=5)

        ctk.CTkButton(btn_frame, text="Reset",
                       font=("Segoe UI", 13, "bold"),
                       fg_color="#7F8C8D",
                       hover_color="#616A6B",
                       command=self.reset_belanja,
                       width=100).pack(side="left", padx=5)

        # ── TABLE ──
        table_frame = ctk.CTkFrame(scroll, corner_radius=12)
        table_frame.pack(fill="both", expand=True, padx=20, pady=(10, 20))
        table_frame.grid_columnconfigure(0, weight=1)
        table_frame.grid_rowconfigure(2, weight=1)

        search_frame = ctk.CTkFrame(table_frame, fg_color="transparent")
        search_frame.pack(fill="x", padx=15, pady=(12, 5))

        ctk.CTkLabel(search_frame, text="Cari:",
                      font=("Segoe UI", 12)).pack(side="left", padx=(0, 8))

        b["search_entry"] = ctk.CTkEntry(search_frame,
                                           placeholder_text="Nama barang / toko...",
                                           font=("Segoe UI", 12), height=32,
                                           width=350)
        b["search_entry"].pack(side="left")
        b["search_entry"].bind("<KeyRelease>", lambda e: self.search_belanja())

        pdf_frame = ctk.CTkFrame(table_frame, fg_color="transparent")
        pdf_frame.pack(fill="x", padx=15, pady=(0, 6))

        ctk.CTkButton(pdf_frame, text="  Cetak PDF",
                       font=("Segoe UI", 12, "bold"),
                       fg_color="#1B3A5C",
                       hover_color="#2A5A8C",
                       command=self.pdf_belanja_print,
                       width=110).pack(side="right", padx=(4, 0))

        ctk.CTkButton(pdf_frame, text="  Download PDF",
                       font=("Segoe UI", 12, "bold"),
                       fg_color="#27AE60",
                       hover_color="#219A52",
                       command=self.pdf_belanja_download,
                       width=120).pack(side="right", padx=4)

        columns = ["ID", "Nama Barang", "Harga (Rp)", "Nama Toko",
                    "Tgl Pembelian"]
        col_widths = [40, 160, 120, 140, 120]

        header_frame = ctk.CTkFrame(table_frame, fg_color="#1B3A5C",
                                     corner_radius=6)
        header_frame.pack(fill="x", padx=15, pady=(5, 2))

        for i, col in enumerate(columns):
            ctk.CTkLabel(header_frame, text=col,
                          font=("Segoe UI", 11, "bold"),
                          text_color="white",
                          width=col_widths[i]).pack(side="left", padx=2, pady=6)

        b["rows_frame"] = ctk.CTkFrame(table_frame, fg_color="transparent")
        b["rows_frame"].pack(fill="both", expand=True, padx=15, pady=(0, 12))

        self.load_belanja_data()

    def load_belanja_data(self, data=None):
        b = self.belanja
        for w in b["rows_frame"].winfo_children():
            w.destroy()

        if data is None:
            data = self.db.get_all_belanja()

        if not data:
            empty = ctk.CTkFrame(b["rows_frame"], fg_color="transparent")
            empty.pack(fill="both", expand=True, pady=40)
            ctk.CTkLabel(empty, text="Belum ada data belanja",
                          font=("Segoe UI", 14), text_color="gray").pack()
            return

        widths = [40, 160, 120, 140, 120]
        for i, row in enumerate(data):
            bg = "white" if i % 2 == 0 else "#F4F6F9"
            fr = ctk.CTkFrame(b["rows_frame"], fg_color=bg, corner_radius=4)
            fr.pack(fill="x", pady=1)

            vals = [
                str(row[0]), row[1],
                f"Rp{row[2]:,.0f}" if row[2] else "Rp0",
                row[3], row[4] or "-"
            ]

            for j, val in enumerate(vals):
                lbl = ctk.CTkLabel(fr, text=val, width=widths[j],
                                    wraplength=widths[j],
                                    font=("Segoe UI", 11),
                                    anchor="w", text_color="#1C2833")
                lbl.pack(side="left", padx=2, pady=5)
                lbl.bind("<Button-1>",
                         lambda e, rid=row[0]: self.select_belanja(rid))

    def select_belanja(self, rid):
        b = self.belanja
        b["selected_id"] = rid
        b["edit_btn"].configure(state="normal")
        b["del_btn"].configure(state="normal")

        row = self.db.get_belanja_by_id(rid)
        if row:
            b["entries"]["Nama Barang"].delete(0, "end")
            b["entries"]["Nama Barang"].insert(0, row[1])

            b["entries"]["Harga (Rp)"].delete(0, "end")
            val = int(row[2]) if row[2] else 0
            b["entries"]["Harga (Rp)"].insert(0, str(val))

            b["entries"]["Nama Toko"].delete(0, "end")
            b["entries"]["Nama Toko"].insert(0, row[3])

            tgl = row[4] if row[4] else datetime.now().strftime("%Y-%m-%d")
            try:
                b["entries"]["Tanggal Pembelian"]["widget"].set_date(
                    datetime.strptime(tgl, "%Y-%m-%d"))
            except:
                pass

    def get_belanja_data(self):
        b = self.belanja
        nama = b["entries"]["Nama Barang"].get().strip()
        harga_str = b["entries"]["Harga (Rp)"].get().strip()
        toko = b["entries"]["Nama Toko"].get().strip()
        tgl_widget = b["entries"]["Tanggal Pembelian"]["widget"]
        tgl = tgl_widget.get()

        if not all([nama, toko]):
            messagebox.showwarning("Lengkapi", "Isi Nama Barang dan Nama Toko!")
            return None

        try:
            harga_str_clean = harga_str.replace(",", "").replace(".", "")
            harga = float(harga_str_clean) if harga_str else 0
        except ValueError:
            messagebox.showwarning("Error", "Harga harus angka!")
            return None

        return (nama, harga, toko, tgl or None)

    def add_belanja(self):
        data = self.get_belanja_data()
        if not data:
            return
        self.db.add_belanja(data)
        self.reset_belanja()
        messagebox.showinfo("Sukses", "Belanja berhasil ditambahkan!")

    def edit_belanja(self):
        b = self.belanja
        if not b["selected_id"]:
            messagebox.showwarning("Pilih", "Pilih belanja yang akan diedit!")
            return
        data = self.get_belanja_data()
        if not data:
            return
        self.db.update_belanja(b["selected_id"], data)
        self.reset_belanja()
        messagebox.showinfo("Sukses", "Belanja berhasil diupdate!")

    def delete_belanja(self):
        b = self.belanja
        if not b["selected_id"]:
            messagebox.showwarning("Pilih", "Pilih belanja yang akan dihapus!")
            return
        if messagebox.askyesno("Konfirmasi", "Yakin hapus belanja ini?"):
            self.db.delete_belanja(b["selected_id"])
            self.reset_belanja()
            messagebox.showinfo("Sukses", "Belanja berhasil dihapus!")

    def search_belanja(self):
        b = self.belanja
        keyword = b["search_entry"].get().strip()
        if keyword:
            data = self.db.search_belanja(keyword)
        else:
            data = self.db.get_all_belanja()
        self.load_belanja_data(data)

    def reset_belanja(self):
        b = self.belanja
        b["selected_id"] = None
        b["edit_btn"].configure(state="disabled")
        b["del_btn"].configure(state="disabled")
        for key, entry in b["entries"].items():
            if isinstance(entry, ctk.CTkEntry):
                entry.delete(0, "end")
        try:
            b["entries"]["Tanggal Pembelian"]["widget"].set_date(datetime.now())
        except:
            pass
        b["search_entry"].delete(0, "end")
        self.load_belanja_data()

    def get_belanja_current_data(self):
        b = self.belanja
        keyword = b["search_entry"].get().strip()
        if keyword:
            return self.db.search_belanja(keyword)
        return self.db.get_all_belanja()

    def pdf_belanja_download(self):
        data = self.get_belanja_current_data()
        if not data:
            messagebox.showinfo("Kosong", "Tidak ada data untuk dicetak!")
            return

        filepath = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            filetypes=[("PDF files", "*.pdf")],
            initialfile=f"Laporan_Belanja_{datetime.now().strftime('%Y%m%d')}.pdf"
        )
        if not filepath:
            return

        try:
            generate_belanja_pdf(data, filepath)
            messagebox.showinfo("Sukses", f"PDF berhasil disimpan!\n{filepath}")
        except Exception as e:
            messagebox.showerror("Error", f"Gagal menyimpan PDF:\n{e}")

    # ════════════════════════════════════════════════
    #  PAGE: PERMOHONAN SURAT IZIN KERJA - ASINTEL
    # ════════════════════════════════════════════════

    TEMPLATE_SURAT_IZIN = "PERMOHONAN SIK - ASINTEL.docx"
    TEMPLATE_SURAT_IZIN_KASUBWAS = "PERMOHONAN SIK - KASUBWAS.docx"
    TEMPLATE_BTL = "PERMOHONAN BTL.docx"
    TEMPLATE_UNDANGAN = "UNDANGAN VERIFIKASI.docx"

    def parse_placeholders(self, filepath):
        try:
            from docx import Document
            doc = Document(filepath)
            full_text = []
            for p in doc.paragraphs:
                full_text.append(p.text)
            text = "\n".join(full_text)
            for table in doc.tables:
                for row in table.rows:
                    for cell in row.cells:
                        text += "\n" + cell.text
            found = set(re.findall(r"\{\{(.+?)\}\}", text))
            return sorted(found)
        except:
            return []

    def build_page_surat_izin(self):
        self.surat_izin = {}
        s = self.surat_izin

        hdr = ctk.CTkFrame(self.content, fg_color="#1B3A5C", height=70,
                            corner_radius=0)
        hdr.grid(row=0, column=0, sticky="ew")
        hdr.grid_propagate(False)

        container = ctk.CTkFrame(hdr, fg_color="transparent")
        container.pack(fill="both", expand=True, padx=30)

        title_frame = ctk.CTkFrame(container, fg_color="transparent")
        title_frame.pack(side="left", fill="y")

        ctk.CTkLabel(title_frame, text="Permohonan Surat Izin Kerja",
                      font=("Segoe UI", 20, "bold"),
                      text_color="#FFFFFF").pack(anchor="w", pady=(12, 0))
        ctk.CTkLabel(title_frame, text="PT Ganesha - ASINTEL",
                      font=("Segoe UI", 11),
                      text_color="#8DB4E2").pack(anchor="w")

        now = datetime.now().strftime("%d %B %Y")
        ctk.CTkLabel(container, text=now,
                      font=("Segoe UI", 12),
                      text_color="#8DB4E2").pack(side="right")

        scroll = ctk.CTkScrollableFrame(self.content, fg_color="transparent",
                                         corner_radius=0)
        scroll.grid(row=1, column=0, sticky="nsew")
        scroll.grid_columnconfigure(0, weight=1)
        self.content.grid_rowconfigure(1, weight=1)

        # ── Form ──
        form = ctk.CTkFrame(scroll, corner_radius=12)
        form.pack(fill="x", padx=20, pady=(15, 0))
        form.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(form, text="Data Surat",
                      font=("Segoe UI", 13, "bold"),
                      text_color="#1C2833").grid(row=0, column=0, columnspan=2,
                                                  padx=20, pady=(12, 10), sticky="w")

        style = ttk.Style()
        style.theme_use("clam")
        style.configure("DateEntry", fieldbackground="white",
                         background="#1B3A5C", foreground="white",
                         arrowcolor="#1B3A5C")

        # Load placeholders from template silently
        tmpl_path = self.resolve_template_path_silent(self.TEMPLATE_SURAT_IZIN)
        placeholders = self.parse_placeholders(tmpl_path) if tmpl_path else []

        s["entries"] = {}
        date_keywords = ["tanggal", "tgl", "date", "tahun", "bulan"]
        option_keywords = ["status", "jenis", "tipe", "type"]

        row_idx = 1
        for ph in placeholders:
            label = ph.replace("_", " ").replace("-", " ").title()
            ctk.CTkLabel(form, text=label,
                          font=("Segoe UI", 12),
                          text_color="#1C2833").grid(
                row=row_idx, column=0, padx=(20, 5), pady=5, sticky="w"
            )

            ph_lower = ph.lower()
            if any(kw in ph_lower for kw in date_keywords):
                fr = ctk.CTkFrame(form, fg_color="white",
                                   corner_radius=6, border_width=1,
                                   border_color="#D0D5DD")
                fr.grid(row=row_idx, column=1, padx=(0, 20), pady=5, sticky="ew")
                de = DateEntry(fr, date_pattern="yyyy-mm-dd",
                                font=("Segoe UI", 11),
                                background="#1B3A5C", foreground="white",
                                borderwidth=0, arrowcolor="#1B3A5C",
                                selectbackground="#1B3A5C", selectforeground="white",
                                normalbackground="white", normalforeground="black",
                                weekendbackground="white", weekendforeground="#E74C3C",
                                othermonthbackground="#F0F0F0", othermonthforeground="#999",
                                headersbackground="#1B3A5C", headersforeground="white",
                                state="readonly")
                de.pack(fill="x", padx=2, pady=2)
                de.set_date(datetime.now())
                s["entries"][ph] = de
            elif any(kw in ph_lower for kw in option_keywords):
                om = ctk.CTkOptionMenu(
                    form, values=["Permohonan Baru", "Perpanjangan"],
                    font=("Segoe UI", 12),
                    dropdown_font=("Segoe UI", 12),
                    fg_color="#E8F0FE", button_color="#1B3A5C",
                    button_hover_color="#2A5A8C",
                    text_color="#1C2833", dropdown_text_color="#1C2833",
                    dropdown_fg_color="#FFFFFF",
                    dynamic_resizing=False
                )
                om.grid(row=row_idx, column=1, padx=(0, 20), pady=5, sticky="ew")
                s["entries"][ph] = om
            else:
                en = ctk.CTkEntry(form, font=("Segoe UI", 12), height=32)
                en.grid(row=row_idx, column=1, padx=(0, 20), pady=5, sticky="ew")
                s["entries"][ph] = en
            row_idx += 1

        # ── Buttons ──
        btn_frame = ctk.CTkFrame(scroll, fg_color="transparent")
        btn_frame.pack(fill="x", padx=20, pady=(12, 20))

        ctk.CTkButton(btn_frame, text="  Generate Dokumen",
                       font=("Segoe UI", 13, "bold"),
                       fg_color="#1B3A5C",
                       hover_color="#2A5A8C",
                       command=self.generate_surat_izin,
                       width=160).pack(side="left", padx=5)

        ctk.CTkButton(btn_frame, text="Reset",
                       font=("Segoe UI", 13, "bold"),
                       fg_color="#7F8C8D",
                       hover_color="#616A6B",
                       command=self.reset_surat_izin,
                       width=100).pack(side="left", padx=5)

    def resolve_template_path_silent(self, filename):
        if getattr(sys, 'frozen', False):
            base = sys._MEIPASS
        else:
            base = os.path.dirname(os.path.abspath(__file__))
        tmpl_path = os.path.join(base, "templates", filename)
        if not os.path.exists(tmpl_path):
            tmpl_path = os.path.join(os.getcwd(), "templates", filename)
        if os.path.exists(tmpl_path):
            return tmpl_path
        return None

    def resolve_template_path(self, filename):
        tmpl_path = self.resolve_template_path_silent(filename)
        if not tmpl_path:
            messagebox.showerror("Error", f"Template tidak ditemukan:\n{filename}")
        return tmpl_path

    def generate_surat_izin(self):
        s = self.surat_izin
        tmpl_path = self.resolve_template_path(self.TEMPLATE_SURAT_IZIN)
        if not tmpl_path:
            return

        # Build context from form
        context = {}
        for key, widget in s["entries"].items():
            if isinstance(widget, DateEntry):
                try:
                    context[key] = widget.get()
                except:
                    context[key] = datetime.now().strftime("%Y-%m-%d")
            elif isinstance(widget, ctk.CTkOptionMenu):
                context[key] = widget.get()
            else:
                context[key] = widget.get().strip()

        try:
            doc = DocxTemplate(tmpl_path)
            doc.render(context)
            out_path = filedialog.asksaveasfilename(
                defaultextension=".docx",
                filetypes=[("Word Document", "*.docx")],
                title="Simpan dokumen",
                initialfile=f"SIK_{context.get('nomor_surat', 'draft')}"
            )
            if not out_path:
                return
            doc.save(out_path)
            messagebox.showinfo("Sukses", f"Dokumen berhasil disimpan:\n{out_path}")
        except Exception as e:
            messagebox.showerror("Error", f"Gagal membuat dokumen:\n{e}")

    def reset_surat_izin(self):
        s = self.surat_izin
        for key, widget in s["entries"].items():
            if isinstance(widget, DateEntry):
                widget.set_date(datetime.now())
            elif isinstance(widget, ctk.CTkOptionMenu):
                widget.set("Permohonan Baru")
            else:
                widget.delete(0, "end")

    # ════════════════════════════════════════════════
    #  PAGE: PERMOHONAN SURAT IZIN KERJA - KASUBWAS
    # ════════════════════════════════════════════════

    def build_page_surat_izin_kasubwas(self):
        self.surat_izin_kasubwas = {}
        s = self.surat_izin_kasubwas

        hdr = ctk.CTkFrame(self.content, fg_color="#1B3A5C", height=70,
                            corner_radius=0)
        hdr.grid(row=0, column=0, sticky="ew")
        hdr.grid_propagate(False)

        container = ctk.CTkFrame(hdr, fg_color="transparent")
        container.pack(fill="both", expand=True, padx=30)

        title_frame = ctk.CTkFrame(container, fg_color="transparent")
        title_frame.pack(side="left", fill="y")

        ctk.CTkLabel(title_frame, text="Permohonan Surat Izin Kerja",
                      font=("Segoe UI", 20, "bold"),
                      text_color="#FFFFFF").pack(anchor="w", pady=(12, 0))
        ctk.CTkLabel(title_frame, text="PT Ganesha - KASUBWAS",
                      font=("Segoe UI", 11),
                      text_color="#8DB4E2").pack(anchor="w")

        now = datetime.now().strftime("%d %B %Y")
        ctk.CTkLabel(container, text=now,
                      font=("Segoe UI", 12),
                      text_color="#8DB4E2").pack(side="right")

        scroll = ctk.CTkScrollableFrame(self.content, fg_color="transparent",
                                         corner_radius=0)
        scroll.grid(row=1, column=0, sticky="nsew")
        scroll.grid_columnconfigure(0, weight=1)
        self.content.grid_rowconfigure(1, weight=1)

        form = ctk.CTkFrame(scroll, corner_radius=12)
        form.pack(fill="x", padx=20, pady=(15, 0))
        form.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(form, text="Data Surat",
                      font=("Segoe UI", 13, "bold"),
                      text_color="#1C2833").grid(row=0, column=0, columnspan=2,
                                                  padx=20, pady=(12, 10), sticky="w")

        style = ttk.Style()
        style.theme_use("clam")
        style.configure("DateEntry", fieldbackground="white",
                         background="#1B3A5C", foreground="white",
                         arrowcolor="#1B3A5C")

        tmpl_path = self.resolve_template_path_silent(self.TEMPLATE_SURAT_IZIN_KASUBWAS)
        placeholders = self.parse_placeholders(tmpl_path) if tmpl_path else []

        s["entries"] = {}
        date_keywords = ["tanggal", "tgl", "date", "tahun", "bulan"]
        option_keywords = ["status", "jenis", "tipe", "type"]

        row_idx = 1
        for ph in placeholders:
            label = ph.replace("_", " ").replace("-", " ").title()
            ctk.CTkLabel(form, text=label,
                          font=("Segoe UI", 12),
                          text_color="#1C2833").grid(
                row=row_idx, column=0, padx=(20, 5), pady=5, sticky="w"
            )

            ph_lower = ph.lower()
            if any(kw in ph_lower for kw in date_keywords):
                fr = ctk.CTkFrame(form, fg_color="white",
                                   corner_radius=6, border_width=1,
                                   border_color="#D0D5DD")
                fr.grid(row=row_idx, column=1, padx=(0, 20), pady=5, sticky="ew")
                de = DateEntry(fr, date_pattern="yyyy-mm-dd",
                                font=("Segoe UI", 11),
                                background="#1B3A5C", foreground="white",
                                borderwidth=0, arrowcolor="#1B3A5C",
                                selectbackground="#1B3A5C", selectforeground="white",
                                normalbackground="white", normalforeground="black",
                                weekendbackground="white", weekendforeground="#E74C3C",
                                othermonthbackground="#F0F0F0", othermonthforeground="#999",
                                headersbackground="#1B3A5C", headersforeground="white",
                                state="readonly")
                de.pack(fill="x", padx=2, pady=2)
                de.set_date(datetime.now())
                s["entries"][ph] = de
            elif any(kw in ph_lower for kw in option_keywords):
                om = ctk.CTkOptionMenu(
                    form, values=["Permohonan Baru", "Perpanjangan"],
                    font=("Segoe UI", 12),
                    dropdown_font=("Segoe UI", 12),
                    fg_color="#E8F0FE", button_color="#1B3A5C",
                    button_hover_color="#2A5A8C",
                    text_color="#1C2833", dropdown_text_color="#1C2833",
                    dropdown_fg_color="#FFFFFF",
                    dynamic_resizing=False
                )
                om.grid(row=row_idx, column=1, padx=(0, 20), pady=5, sticky="ew")
                s["entries"][ph] = om
            else:
                en = ctk.CTkEntry(form, font=("Segoe UI", 12), height=32)
                en.grid(row=row_idx, column=1, padx=(0, 20), pady=5, sticky="ew")
                s["entries"][ph] = en
            row_idx += 1

        btn_frame = ctk.CTkFrame(scroll, fg_color="transparent")
        btn_frame.pack(fill="x", padx=20, pady=(12, 20))

        ctk.CTkButton(btn_frame, text="  Generate Dokumen",
                       font=("Segoe UI", 13, "bold"),
                       fg_color="#1B3A5C",
                       hover_color="#2A5A8C",
                       command=self.generate_surat_izin_kasubwas,
                       width=160).pack(side="left", padx=5)

        ctk.CTkButton(btn_frame, text="Reset",
                       font=("Segoe UI", 13, "bold"),
                       fg_color="#7F8C8D",
                       hover_color="#616A6B",
                       command=self.reset_surat_izin_kasubwas,
                       width=100).pack(side="left", padx=5)

    def generate_surat_izin_kasubwas(self):
        s = self.surat_izin_kasubwas
        tmpl_path = self.resolve_template_path(self.TEMPLATE_SURAT_IZIN_KASUBWAS)
        if not tmpl_path:
            return

        context = {}
        for key, widget in s["entries"].items():
            if isinstance(widget, DateEntry):
                try:
                    context[key] = widget.get()
                except:
                    context[key] = datetime.now().strftime("%Y-%m-%d")
            elif isinstance(widget, ctk.CTkOptionMenu):
                context[key] = widget.get()
            else:
                context[key] = widget.get().strip()

        try:
            doc = DocxTemplate(tmpl_path)
            doc.render(context)
            out_path = filedialog.asksaveasfilename(
                defaultextension=".docx",
                filetypes=[("Word Document", "*.docx")],
                title="Simpan dokumen",
                initialfile=f"SIK_KASUBWAS_{context.get('nomor_surat', 'draft')}"
            )
            if not out_path:
                return
            doc.save(out_path)
            messagebox.showinfo("Sukses", f"Dokumen berhasil disimpan:\n{out_path}")
        except Exception as e:
            messagebox.showerror("Error", f"Gagal membuat dokumen:\n{e}")

    def reset_surat_izin_kasubwas(self):
        s = self.surat_izin_kasubwas
        for key, widget in s["entries"].items():
            if isinstance(widget, DateEntry):
                widget.set_date(datetime.now())
            elif isinstance(widget, ctk.CTkOptionMenu):
                widget.set("Permohonan Baru")
            else:
                widget.delete(0, "end")

    # ════════════════════════════════════════════════
    #  PAGE: PERMOHONAN BTL
    # ════════════════════════════════════════════════

    def build_page_surat_btl(self):
        self.surat_btl = {}
        s = self.surat_btl
        self._build_surat_page(s, "Permohonan BTL", self.TEMPLATE_BTL, "BTL",
            fallback_fields=[
                ("nomor_surat", "Nomor Surat", "entry"),
                ("tanggal_surat", "Tanggal Surat", "date"),
                ("nama_kapal", "Nama Kapal", "entry"),
                ("nomor_kontrak", "Nomor Kontrak", "entry"),
                ("tanggal_kontrak", "Tanggal Kontrak", "date"),
                ("nama_pekerjaan", "Nama Pekerjaan", "entry"),
            ],
            generate_cmd=self.generate_surat_btl,
            reset_cmd=self.reset_surat_btl
        )

    def generate_surat_btl(self):
        self._generate_surat(self.surat_btl, self.TEMPLATE_BTL, "BTL")

    def reset_surat_btl(self):
        self._reset_surat(self.surat_btl)

    # ════════════════════════════════════════════════
    #  PAGE: UNDANGAN VERIFIKASI
    # ════════════════════════════════════════════════

    def build_page_undangan_verif(self):
        self.undangan_verif = {}
        s = self.undangan_verif
        self._build_surat_page(s, "Undangan Verifikasi", self.TEMPLATE_UNDANGAN, "UND",
            fallback_fields=[
                ("nomor_surat", "Nomor Surat", "entry"),
                ("tanggal_surat", "Tanggal Surat", "date"),
                ("verifikasi", "Verifikasi", "option", ["Verifikasi I", "Verifikasi II", "Verifikasi III"]),
                ("nama_kapal", "Nama Kapal", "entry"),
                ("kepada", "Kepada", "option", ["Kasatlaikmatlamja II", "Pasharmat", "Kasubdiswas Koarmada II", "Surveyor KRI", "Pawas KRI", "Kadepsin KRI"]),
                ("nomor_spmk", "Nomor SPMK", "entry"),
                ("tanggal_spmk", "Tanggal SPMK", "date"),
                ("nama_pekerjaan", "Nama Pekerjaan", "entry"),
                ("hari_verifikasi", "Hari Verifikasi", "entry"),
                ("tanggal_verifikasi", "Tanggal Verifikasi", "date"),
                ("jam_verifikasi", "Jam Verifikasi", "entry"),
                ("waktu_indonesia", "Waktu Indonesia", "option", ["WIB", "WIT", "WITA"]),
                ("tempat_verifikasi", "Tempat Verifikasi", "entry"),
            ],
            generate_cmd=self.generate_undangan_verif,
            reset_cmd=self.reset_undangan_verif
        )

    def generate_undangan_verif(self):
        self._generate_surat(self.undangan_verif, self.TEMPLATE_UNDANGAN, "UND")

    def reset_undangan_verif(self):
        self._reset_surat(self.undangan_verif)

    # ════════════════════════════════════════════════
    #  GENERIC HELPERS
    # ════════════════════════════════════════════════

    def _build_surat_page(self, s, title, template_name, prefix, fallback_fields=None, generate_cmd=None, reset_cmd=None):
        hdr = ctk.CTkFrame(self.content, fg_color="#1B3A5C", height=70,
                            corner_radius=0)
        hdr.grid(row=0, column=0, sticky="ew")
        hdr.grid_propagate(False)

        container = ctk.CTkFrame(hdr, fg_color="transparent")
        container.pack(fill="both", expand=True, padx=30)

        title_frame = ctk.CTkFrame(container, fg_color="transparent")
        title_frame.pack(side="left", fill="y")

        ctk.CTkLabel(title_frame, text=title,
                      font=("Segoe UI", 20, "bold"),
                      text_color="#FFFFFF").pack(anchor="w", pady=(12, 0))

        now = datetime.now().strftime("%d %B %Y")
        ctk.CTkLabel(container, text=now,
                      font=("Segoe UI", 12),
                      text_color="#8DB4E2").pack(side="right")

        scroll = ctk.CTkScrollableFrame(self.content, fg_color="transparent",
                                         corner_radius=0)
        scroll.grid(row=1, column=0, sticky="nsew")
        scroll.grid_columnconfigure(0, weight=1)
        self.content.grid_rowconfigure(1, weight=1)

        form = ctk.CTkFrame(scroll, corner_radius=12)
        form.pack(fill="x", padx=20, pady=(15, 0))
        form.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(form, text="Data Surat",
                      font=("Segoe UI", 13, "bold"),
                      text_color="#1C2833").grid(row=0, column=0, columnspan=2,
                                                  padx=20, pady=(12, 10), sticky="w")

        style = ttk.Style()
        style.theme_use("clam")
        style.configure("DateEntry", fieldbackground="white",
                         background="#1B3A5C", foreground="white",
                         arrowcolor="#1B3A5C")

        # Detect placeholders from template, fall back to hardcoded fields
        tmpl_path = self.resolve_template_path_silent(template_name)
        placeholders = self.parse_placeholders(tmpl_path) if tmpl_path else []

        s["entries"] = {}
        date_keywords = ["tanggal", "tgl", "date", "tahun", "bulan"]

        if placeholders:
            for i, ph in enumerate(placeholders):
                label = ph.replace("_", " ").replace("-", " ").title()
                ctk.CTkLabel(form, text=label,
                              font=("Segoe UI", 12),
                              text_color="#1C2833").grid(
                    row=i + 1, column=0, padx=(20, 5), pady=5, sticky="w"
                )
                ph_lower = ph.lower()
                if any(kw in ph_lower for kw in date_keywords):
                    fr = ctk.CTkFrame(form, fg_color="white",
                                       corner_radius=6, border_width=1,
                                       border_color="#D0D5DD")
                    fr.grid(row=i + 1, column=1, padx=(0, 20), pady=5, sticky="ew")
                    de = DateEntry(fr, date_pattern="yyyy-mm-dd",
                                    font=("Segoe UI", 11),
                                    background="#1B3A5C", foreground="white",
                                    borderwidth=0, arrowcolor="#1B3A5C",
                                    selectbackground="#1B3A5C", selectforeground="white",
                                    normalbackground="white", normalforeground="black",
                                    weekendbackground="white", weekendforeground="#E74C3C",
                                    othermonthbackground="#F0F0F0", othermonthforeground="#999",
                                    headersbackground="#1B3A5C", headersforeground="white",
                                    state="readonly")
                    de.pack(fill="x", padx=2, pady=2)
                    de.set_date(datetime.now())
                    s["entries"][ph] = de
                else:
                    en = ctk.CTkEntry(form, font=("Segoe UI", 12), height=32)
                    en.grid(row=i + 1, column=1, padx=(0, 20), pady=5, sticky="ew")
                    s["entries"][ph] = en
        elif fallback_fields:
            for i, fb in enumerate(fallback_fields):
                key = fb[0]
                label = fb[1]
                ftype = fb[2]
                fvalues = fb[3] if len(fb) > 3 else None
                ctk.CTkLabel(form, text=label,
                              font=("Segoe UI", 12),
                              text_color="#1C2833").grid(
                    row=i + 1, column=0, padx=(20, 5), pady=5, sticky="w"
                )
                if ftype == "date":
                    fr = ctk.CTkFrame(form, fg_color="white",
                                       corner_radius=6, border_width=1,
                                       border_color="#D0D5DD")
                    fr.grid(row=i + 1, column=1, padx=(0, 20), pady=5, sticky="ew")
                    de = DateEntry(fr, date_pattern="yyyy-mm-dd",
                                    font=("Segoe UI", 11),
                                    background="#1B3A5C", foreground="white",
                                    borderwidth=0, arrowcolor="#1B3A5C",
                                    selectbackground="#1B3A5C", selectforeground="white",
                                    normalbackground="white", normalforeground="black",
                                    weekendbackground="white", weekendforeground="#E74C3C",
                                    othermonthbackground="#F0F0F0", othermonthforeground="#999",
                                    headersbackground="#1B3A5C", headersforeground="white",
                                    state="readonly")
                    de.pack(fill="x", padx=2, pady=2)
                    de.set_date(datetime.now())
                    s["entries"][key] = de
                elif ftype == "option" and fvalues:
                    om = ctk.CTkOptionMenu(
                        form, values=fvalues,
                        font=("Segoe UI", 12),
                        dropdown_font=("Segoe UI", 12),
                        fg_color="#E8F0FE", button_color="#1B3A5C",
                        button_hover_color="#2A5A8C",
                        text_color="#1C2833", dropdown_text_color="#1C2833",
                        dropdown_fg_color="#FFFFFF",
                        dynamic_resizing=False
                    )
                    om.grid(row=i + 1, column=1, padx=(0, 20), pady=5, sticky="ew")
                    s["entries"][key] = om
                else:
                    en = ctk.CTkEntry(form, font=("Segoe UI", 12), height=32)
                    en.grid(row=i + 1, column=1, padx=(0, 20), pady=5, sticky="ew")
                    s["entries"][key] = en

        # Output format & buttons
        out_frame = ctk.CTkFrame(scroll, corner_radius=12)
        out_frame.pack(fill="x", padx=20, pady=(10, 0))
        out_frame.grid_columnconfigure(1, weight=1)

        s["format_var"] = ctk.StringVar(value="docx")
        for i, (flabel, fval) in enumerate([("Word (.docx)", "docx")]):
            rb = ctk.CTkRadioButton(out_frame, text=flabel,
                                     variable=s["format_var"],
                                     value=fval,
                                     font=("Segoe UI", 12),
                                     fg_color="#1B3A5C",
                                     border_color="#B0BEC5",
                                     text_color="#1C2833")
            rb.grid(row=1, column=i, padx=20, pady=(0, 10), sticky="w")

        btn_frame = ctk.CTkFrame(scroll, fg_color="transparent")
        btn_frame.pack(fill="x", padx=20, pady=(12, 20))

        ctk.CTkButton(btn_frame, text="  Generate Dokumen",
                       font=("Segoe UI", 13, "bold"),
                       fg_color="#1B3A5C",
                       hover_color="#2A5A8C",
                       command=generate_cmd,
                       width=160).pack(side="left", padx=5)

        ctk.CTkButton(btn_frame, text="Reset",
                       font=("Segoe UI", 13, "bold"),
                       fg_color="#7F8C8D",
                       hover_color="#616A6B",
                       command=reset_cmd,
                       width=100).pack(side="left", padx=5)

    def _generate_surat(self, s, template_name, prefix):
        tmpl_path = self.resolve_template_path(template_name)
        if not tmpl_path:
            return
        context = {}
        for key, widget in s["entries"].items():
            if isinstance(widget, DateEntry):
                try:
                    context[key] = widget.get()
                except:
                    context[key] = datetime.now().strftime("%Y-%m-%d")
            elif isinstance(widget, ctk.CTkOptionMenu):
                context[key] = widget.get()
            else:
                context[key] = widget.get().strip()
        try:
            doc = DocxTemplate(tmpl_path)
            doc.render(context)
            doc.render(context)
            initial = f"{prefix}_{context.get('nomor_surat', 'draft')}"
            out_path = filedialog.asksaveasfilename(
                defaultextension=".docx",
                filetypes=[("Word Document", "*.docx")],
                title="Simpan dokumen",
                initialfile=initial
            )
            if not out_path:
                return
            doc.save(out_path)
            messagebox.showinfo("Sukses", f"Dokumen berhasil disimpan:\n{out_path}")
        except Exception as e:
            messagebox.showerror("Error", f"Gagal membuat dokumen:\n{e}")

    def _reset_surat(self, s):
        for key, widget in s["entries"].items():
            if isinstance(widget, DateEntry):
                widget.set_date(datetime.now())
            elif isinstance(widget, ctk.CTkOptionMenu):
                menu_vals = widget.cget("values")
                if menu_vals:
                    widget.set(menu_vals[0])
            else:
                widget.delete(0, "end")

    def pdf_belanja_print(self):
        data = self.get_belanja_current_data()
        if not data:
            messagebox.showinfo("Kosong", "Tidak ada data untuk dicetak!")
            return

        temp_file = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                  "_temp_laporan_belanja.pdf")
        if hasattr(sys, '_MEIPASS'):
            temp_file = os.path.join(os.environ.get('TEMP', ''),
                                      "_temp_laporan_belanja.pdf")

        try:
            generate_belanja_pdf(data, temp_file)
            subprocess.Popen([temp_file], shell=True)
            messagebox.showinfo("Cetak",
                                "File PDF telah dibuka.\nSilahkan cetak dari aplikasi PDF viewer.")
        except Exception as e:
            messagebox.showerror("Error", f"Gagal membuka PDF:\n{e}")

    # ── Database Export/Import UI ──

    def export_database(self):
        filepath = filedialog.asksaveasfilename(
            defaultextension=".db",
            filetypes=[("Database files", "*.db"), ("All files", "*.*")],
            initialfile=f"ptganesha_backup_{datetime.now().strftime('%Y%m%d_%H%M')}.db"
        )
        if not filepath:
            return
        try:
            self.db.export_db(filepath)
            messagebox.showinfo("Sukses", f"Database berhasil diexport!\n{filepath}")
        except Exception as e:
            messagebox.showerror("Error", f"Gagal export database:\n{e}")

    def import_database(self):
        if not messagebox.askyesno(
            "Peringatan",
            "Import database akan MENGGANTI seluruh data yang ada saat ini.\n\n"
            "Pastikan anda sudah melakukan export database sebelumnya jika tidak ingin kehilangan data.\n\n"
            "Lanjutkan?"
        ):
            return

        filepath = filedialog.askopenfilename(
            title="Pilih file database untuk diimport",
            filetypes=[("Database files", "*.db"), ("All files", "*.*")]
        )
        if not filepath:
            return
        try:
            self.db.import_db(filepath)
            messagebox.showinfo("Sukses", "Database berhasil diimport!\nHalaman akan dimuat ulang.")
            self.refresh_after_import()
        except Exception as e:
            messagebox.showerror("Error", f"Gagal import database:\n{e}")

    def refresh_after_import(self):
        for w in self.content.winfo_children():
            w.destroy()
        if self.current_page:
            self.show_page(self.current_page)

    def check_auto_backup(self):
        today = datetime.now().strftime("%Y-%m-%d")
        last_backup = self.db.get_setting("last_backup_date", "")
        if last_backup == today:
            return
        if last_backup:
            try:
                diff = (datetime.now() - datetime.strptime(last_backup, "%Y-%m-%d")).days
                if diff < 2:
                    return
            except:
                pass
        backup_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "Backup_data")
        if getattr(sys, 'frozen', False):
            backup_dir = os.path.join(os.path.dirname(sys.executable), "Backup_data")
        os.makedirs(backup_dir, exist_ok=True)
        backup_path = os.path.join(backup_dir, "ptganesha_backup.db")
        try:
            self.db.export_db(backup_path)
            self.db.set_setting("last_backup_date", today)
        except:
            pass

if __name__ == "__main__":
    import sys
    app = App()
    app.mainloop()
