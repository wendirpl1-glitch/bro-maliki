import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import mysql.connector
from datetime import datetime
import os

# Library Tambahan (Pastikan sudah di-install via pip)
import openpyxl
from openpyxl.styles import Font
from fpdf import FPDF
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg

# ==========================================
# KONFIGURASI DATABASE (Sesuaikan!)
# ==========================================
DB_CONFIG = {
    'host': 'localhost',
    'user': 'root',       # Ganti jika user MySQL Anda berbeda
    'password': '',       # Ganti dengan password MySQL Anda
    'database': 'db_kasir'
}

def get_db_connection():
    return mysql.connector.connect(**DB_CONFIG)

# ==========================================
# WINDOW LOGIN
# ==========================================
class LoginWindow:
    def __init__(self, root):
        self.root = root
        self.root.title("Login - Aplikasi Kasir")
        self.root.geometry("350x250")
        self.root.resizable(False, False)
        self.root.eval('tk::PlaceWindow . center')

        tk.Label(root, text="APLIKASI KASIR", font=("Arial", 16, "bold")).pack(pady=20)

        frame_form = tk.Frame(root)
        frame_form.pack(pady=10)

        tk.Label(frame_form, text="Username:").grid(row=0, column=0, sticky="w", pady=5)
        self.entry_user = tk.Entry(frame_form)
        self.entry_user.grid(row=0, column=1, pady=5)

        tk.Label(frame_form, text="Password:").grid(row=1, column=0, sticky="w", pady=5)
        self.entry_pass = tk.Entry(frame_form, show="*")
        self.entry_pass.grid(row=1, column=1, pady=5)

        tk.Button(root, text="LOGIN", bg="blue", fg="white", width=20, command=self.proses_login).pack(pady=15)

    def proses_login(self):
        username = self.entry_user.get()
        password = self.entry_pass.get()

        try:
            conn = get_db_connection()
            cursor = conn.cursor(dictionary=True)
            cursor.execute("SELECT * FROM users WHERE username=%s AND password=%s", (username, password))
            user = cursor.fetchone()
            conn.close()

            if user:
                messagebox.showinfo("Sukses", f"Selamat datang, {user['username']}!")
                self.root.destroy() 
                
                root_app = tk.Tk()
                AplikasiKasir(root_app, user) 
                root_app.mainloop()
            else:
                messagebox.showerror("Gagal", "Username atau Password salah!")
        except mysql.connector.Error as err:
            messagebox.showerror("Error Database", f"Koneksi gagal: {err}")

# ==========================================
# APLIKASI UTAMA KASIR
# ==========================================
class AplikasiKasir:
    def __init__(self, root, user):
        self.root = root
        self.user = user 
        
        self.root.title(f"Aplikasi Kasir - Login sebagai: {self.user['username']} ({self.user['role'].upper()})")
        self.root.geometry("1100x700")
        
        self.keranjang = []
        self.total_belanja = 0

        self.buat_ui()
        self.load_produk()

    def buat_ui(self):
        menubar = tk.Menu(self.root)
        self.root.config(menu=menubar)
        
        # Menu Khusus Admin
        if self.user['role'] == 'admin':
            menu_admin = tk.Menu(menubar, tearoff=0)
            menubar.add_cascade(label="Menu Admin", menu=menu_admin)
            menu_admin.add_command(label="Tambah Produk Baru", command=self.window_tambah_produk)
            
            menu_laporan = tk.Menu(menubar, tearoff=0)
            menubar.add_cascade(label="Laporan & Analitik", menu=menu_laporan)
            menu_laporan.add_command(label="Lihat Dashboard Grafik", command=self.window_dashboard)
            menu_laporan.add_command(label="Ekspor Data ke Excel", command=self.ekspor_excel)
            menu_laporan.add_command(label="Cetak Laporan PDF", command=self.cetak_pdf)

        menu_file = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="File", menu=menu_file)
        menu_file.add_command(label="Logout", command=self.logout)
        menu_file.add_command(label="Keluar", command=self.root.quit)

        # --- FRAME KIRI: Daftar Produk ---
        frame_kiri = tk.Frame(self.root, padx=10, pady=10)
        frame_kiri.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        tk.Label(frame_kiri, text="Daftar Produk", font=("Arial", 14, "bold")).pack(anchor="w")
        
        kolom = ("ID", "Nama Produk", "Harga", "Stok")
        self.tree_produk = ttk.Treeview(frame_kiri, columns=kolom, show="headings")
        for col in kolom:
            self.tree_produk.heading(col, text=col)
            self.tree_produk.column(col, width=100)
        self.tree_produk.pack(fill=tk.BOTH, expand=True, pady=5)
        self.tree_produk.bind("<Double-1>", self.tambah_ke_keranjang)

        frame_input = tk.Frame(frame_kiri)
        frame_input.pack(fill=tk.X, pady=5)
        tk.Label(frame_input, text="Jumlah Beli:").pack(side=tk.LEFT)
        self.entry_qty = tk.Entry(frame_input, width=10)
        self.entry_qty.pack(side=tk.LEFT, padx=5)
        self.entry_qty.insert(0, "1")
        tk.Button(frame_input, text="Tambah ke Keranjang", command=self.tambah_ke_keranjang, bg="blue", fg="white").pack(side=tk.LEFT, padx=5)

        # --- FRAME KANAN: Keranjang & Pembayaran ---
        frame_kanan = tk.Frame(self.root, padx=10, pady=10, bg="#f0f0f0")
        frame_kanan.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)

        tk.Label(frame_kanan, text="Keranjang Belanja", font=("Arial", 14, "bold"), bg="#f0f0f0").pack(anchor="w")
        
        kolom_keranjang = ("Nama", "Harga", "Qty", "Subtotal")
        self.tree_keranjang = ttk.Treeview(frame_kanan, columns=kolom_keranjang, show="headings")
        for col in kolom_keranjang:
            self.tree_keranjang.heading(col, text=col)
            self.tree_keranjang.column(col, width=80)
        self.tree_keranjang.pack(fill=tk.BOTH, expand=True, pady=5)

        self.lbl_total = tk.Label(frame_kanan, text="Total: Rp 0", font=("Arial", 16, "bold"), fg="red", bg="#f0f0f0")
        self.lbl_total.pack(anchor="e", pady=10)

        frame_bayar = tk.Frame(frame_kanan, bg="#f0f0f0")
        frame_bayar.pack(fill=tk.X, pady=5)
        tk.Label(frame_bayar, text="Uang Diterima:", bg="#f0f0f0").pack(side=tk.LEFT)
        self.entry_bayar = tk.Entry(frame_bayar, font=("Arial", 12))
        self.entry_bayar.pack(side=tk.LEFT, padx=10, fill=tk.X, expand=True)
        self.entry_bayar.bind("<KeyRelease>", self.hitung_kembalian)

        self.lbl_kembalian = tk.Label(frame_kanan, text="Kembalian: Rp 0", font=("Arial", 12), bg="#f0f0f0")
        self.lbl_kembalian.pack(anchor="e")

        btn_proses = tk.Button(frame_kanan, text="PROSES PEMBAYARAN & CETAK STRUK", bg="green", fg="white", font=("Arial", 12, "bold"), command=self.proses_pembayaran)
        btn_proses.pack(fill=tk.X, pady=10)
        
        btn_reset = tk.Button(frame_kanan, text="Bersihkan Keranjang", command=self.reset_keranjang)
        btn_reset.pack(fill=tk.X)

    def logout(self):
        if messagebox.askyesno("Logout", "Yakin ingin logout?"):
            self.root.destroy()
            root_login = tk.Tk()
            LoginWindow(root_login)
            root_login.mainloop()

    def load_produk(self):
        for item in self.tree_produk.get_children():
            self.tree_produk.delete(item)
        try:
            conn = get_db_connection()
            cursor = conn.cursor()
            cursor.execute("SELECT id_produk, nama_produk, harga, stok FROM produk WHERE stok > 0")
            for row in cursor.fetchall():
                self.tree_produk.insert("", "end", values=row)
            conn.close()
        except mysql.connector.Error as err:
            messagebox.showerror("Error", f"Gagal load produk: {err}")

    def tambah_ke_keranjang(self, event=None):
        selected = self.tree_produk.selection()
        if not selected: return
        item = self.tree_produk.item(selected[0])['values']
        id_produk, nama, harga, stok = item[0], item[1], int(item[2]), int(item[3])

        try:
            qty = int(self.entry_qty.get())
            if qty <= 0: raise ValueError
        except ValueError:
            messagebox.showerror("Error", "Jumlah harus angka > 0")
            return

        if qty > stok:
            messagebox.showerror("Error", f"Stok tidak cukup! Sisa: {stok}")
            return

        found = False
        for item_k in self.keranjang:
            if item_k['id'] == id_produk:
                if item_k['qty'] + qty > stok:
                    messagebox.showerror("Error", "Total qty melebihi stok!")
                    return
                item_k['qty'] += qty
                item_k['subtotal'] = item_k['qty'] * harga
                found = True
                break
        
        if not found:
            self.keranjang.append({'id': id_produk, 'nama': nama, 'harga': harga, 'qty': qty, 'subtotal': qty * harga})

        self.update_keranjang_ui()
        self.entry_qty.delete(0, tk.END)
        self.entry_qty.insert(0, "1")

    def update_keranjang_ui(self):
        for item in self.tree_keranjang.get_children():
            self.tree_keranjang.delete(item)
        
        self.total_belanja = 0
        for item in self.keranjang:
            self.tree_keranjang.insert("", "end", values=(item['nama'], f"Rp {item['harga']:,}", item['qty'], f"Rp {item['subtotal']:,}"))
            self.total_belanja += item['subtotal']
        
        self.lbl_total.config(text=f"Total: Rp {self.total_belanja:,}")

    def hitung_kembalian(self, event=None):
        try:
            teks_bayar = self.entry_bayar.get().replace(".", "").replace(" ", "")
            if not teks_bayar.isdigit():
                self.lbl_kembalian.config(text="Kembalian: Rp 0", fg="black")
                return

            bayar = int(teks_bayar)
            kembalian = bayar - self.total_belanja
            
            if kembalian < 0:
                self.lbl_kembalian.config(text="Uang Kurang!", fg="red")
            else:
                self.lbl_kembalian.config(text=f"Kembalian: Rp {kembalian:,}", fg="green")
        except Exception:
            self.lbl_kembalian.config(text="Kembalian: Rp 0", fg="black")

    def reset_keranjang(self):
        self.keranjang = []
        self.total_belanja = 0
        self.entry_bayar.delete(0, tk.END)
        self.update_keranjang_ui()
        self.lbl_kembalian.config(text="Kembalian: Rp 0", fg="black")

    def proses_pembayaran(self):
        if not self.keranjang:
            messagebox.showwarning("Peringatan", "Keranjang kosong!")
            return
            
        teks_bayar = self.entry_bayar.get().replace(".", "").replace(" ", "")
        if not teks_bayar.isdigit():
            messagebox.showerror("Error", "Masukkan nominal uang yang valid!\n(Hanya angka, contoh: 50000)")
            return

        uang_diterima = int(teks_bayar)
        if uang_diterima < self.total_belanja:
            messagebox.showerror("Error", "Uang yang diterima kurang dari total belanja!")
            return

        kembalian = uang_diterima - self.total_belanja
        tanggal = datetime.now().strftime('%Y-%m-%d %H:%M:%S')

        try:
            conn = get_db_connection()
            cursor = conn.cursor()

            cursor.execute("INSERT INTO transaksi (id_user, tanggal, total_bayar, uang_diterima, kembalian) VALUES (%s, %s, %s, %s, %s)", 
                           (self.user['id_user'], tanggal, self.total_belanja, uang_diterima, kembalian))
            id_transaksi = cursor.lastrowid

            for item in self.keranjang:
                cursor.execute("INSERT INTO detail_transaksi (id_transaksi, id_produk, jumlah, subtotal) VALUES (%s, %s, %s, %s)", 
                               (id_transaksi, item['id'], item['qty'], item['subtotal']))
                cursor.execute("UPDATE produk SET stok = stok - %s WHERE id_produk = %s", (item['qty'], item['id']))

            conn.commit()
            self.cetak_struk(id_transaksi, uang_diterima, kembalian)
            messagebox.showinfo("Sukses", f"Transaksi Berhasil!\nID: {id_transaksi}")
            self.reset_keranjang()
            self.load_produk()
            conn.close()
        except mysql.connector.Error as err:
            conn.rollback()
            messagebox.showerror("Database Error", f"Transaksi gagal: {err}")

    def cetak_struk(self, id_transaksi, uang_diterima, kembalian):
        nama_file = f"Struk_{id_transaksi}.txt"
        with open(nama_file, "w") as f:
            f.write("================================\n")
            f.write("      TOKO SERBA ADA KITA       \n")
            f.write("================================\n")
            f.write(f"No. Transaksi: {id_transaksi}\n")
            f.write(f"Kasir        : {self.user['username']}\n")
            f.write(f"Tanggal      : {datetime.now().strftime('%d-%m-%Y %H:%M')}\n")
            f.write("--------------------------------\n")
            for item in self.keranjang:
                f.write(f"{item['nama'][:15]:<15} {item['qty']:>2} x {item['harga']:>7} = {item['subtotal']:>8}\n")
            f.write("--------------------------------\n")
            f.write(f"Total        : Rp {self.total_belanja:>10,}\n")
            f.write(f"Bayar        : Rp {uang_diterima:>10,}\n")
            f.write(f"Kembali      : Rp {kembalian:>10,}\n")
            f.write("================================\n")
            f.write("     TERIMA KASIH ATAS KUNJUNGAN ANDA     \n")
        if os.name == 'nt': os.startfile(nama_file)

    def window_tambah_produk(self):
        win = tk.Toplevel(self.root)
        win.title("Tambah Produk Baru")
        win.geometry("300x250")

        tk.Label(win, text="Nama Produk:").pack(pady=5)
        ent_nama = tk.Entry(win)
        ent_nama.pack()

        tk.Label(win, text="Harga (Rp):").pack(pady=5)
        ent_harga = tk.Entry(win)
        ent_harga.pack()

        tk.Label(win, text="Stok:").pack(pady=5)
        ent_stok = tk.Entry(win)
        ent_stok.pack()

        tk.Label(win, text="ID Kategori (1=Makanan, 2=Minuman):").pack(pady=5)
        ent_kat = tk.Entry(win)
        ent_kat.pack()

        def simpan():
            try:
                conn = get_db_connection()
                cursor = conn.cursor()
                cursor.execute("INSERT INTO produk (id_kategori, nama_produk, harga, stok) VALUES (%s, %s, %s, %s)",
                               (ent_kat.get(), ent_nama.get(), ent_harga.get(), ent_stok.get()))
                conn.commit()
                conn.close()
                messagebox.showinfo("Sukses", "Produk ditambahkan!")
                self.load_produk()
                win.destroy()
            except mysql.connector.Error as err:
                messagebox.showerror("Error", f"Gagal: {err}")

        tk.Button(win, text="Simpan", bg="green", fg="white", command=simpan).pack(pady=15)

    # ==========================================
    # FITUR BARU: EKSPOR EXCEL
    # ==========================================
    def ekspor_excel(self):
        try:
            conn = get_db_connection()
            cursor = conn.cursor()
            cursor.execute("""
                SELECT t.id_transaksi, t.tanggal, u.username, t.total_bayar, t.uang_diterima, t.kembalian 
                FROM transaksi t JOIN users u ON t.id_user = u.id_user
                ORDER BY t.tanggal DESC
            """)
            data = cursor.fetchall()
            conn.close()

            if not data:
                messagebox.showinfo("Info", "Belum ada data transaksi untuk diekspor.")
                return

            file_path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")], title="Simpan Laporan Excel")
            if not file_path:
                return

            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Laporan Penjualan"

            headers = ["ID Transaksi", "Tanggal", "Kasir", "Total Bayar", "Uang Diterima", "Kembalian"]
            ws.append(headers)
            for cell in ws[1]:
                cell.font = Font(bold=True)

            for row in data:
                ws.append(row)

            wb.save(file_path)
            messagebox.showinfo("Sukses", f"Data berhasil diekspor ke:\n{file_path}")
            os.startfile(file_path)
        except Exception as e:
            messagebox.showerror("Error", f"Gagal ekspor Excel: {e}")

    # ==========================================
    # FITUR BARU: LAPORAN PDF
    # ==========================================
    def cetak_pdf(self):
        try:
            conn = get_db_connection()
            cursor = conn.cursor()
            cursor.execute("""
                SELECT t.id_transaksi, t.tanggal, u.username, t.total_bayar 
                FROM transaksi t JOIN users u ON t.id_user = u.id_user
                ORDER BY t.tanggal DESC
            """)
            data = cursor.fetchall()
            conn.close()

            if not data:
                messagebox.showinfo("Info", "Belum ada data transaksi untuk dicetak.")
                return

            file_path = filedialog.asksaveasfilename(defaultextension=".pdf", filetypes=[("PDF files", "*.pdf")], title="Simpan Laporan PDF")
            if not file_path:
                return

            pdf = FPDF()
            pdf.add_page()
            pdf.set_font("Arial", 'B', 16)
            pdf.cell(200, 10, txt="Laporan Penjualan Toko", ln=True, align='C')
            pdf.set_font("Arial", size=10)
            pdf.cell(200, 10, txt=f"Dicetak pada: {datetime.now().strftime('%d-%m-%Y %H:%M')}", ln=True, align='C')
            pdf.ln(10)

            pdf.set_font("Arial", 'B', 10)
            pdf.cell(20, 10, "ID", border=1, align='C')
            pdf.cell(50, 10, "Tanggal", border=1, align='C')
            pdf.cell(40, 10, "Kasir", border=1, align='C')
            pdf.cell(40, 10, "Total (Rp)", border=1, align='C')
            pdf.ln()

            pdf.set_font("Arial", size=10)
            total_pendapatan = 0
            for row in data:
                id_trx, tgl, kasir, total = row
                total_pendapatan += total
                pdf.cell(20, 10, str(id_trx), border=1, align='C')
                pdf.cell(50, 10, str(tgl), border=1)
                pdf.cell(40, 10, str(kasir), border=1)
                pdf.cell(40, 10, f"{total:,}", border=1, align='R')
                pdf.ln()

            pdf.set_font("Arial", 'B', 10)
            pdf.cell(110, 10, "TOTAL PENDAPATAN KESELURUHAN", border=1, align='R')
            pdf.cell(40, 10, f"Rp {total_pendapatan:,}", border=1, align='R')

            pdf.output(file_path)
            messagebox.showinfo("Sukses", f"Laporan PDF berhasil disimpan ke:\n{file_path}")
            os.startfile(file_path)
        except Exception as e:
            messagebox.showerror("Error", f"Gagal cetak PDF: {e}")

    # ==========================================
    # FITUR BARU: DASHBOARD GRAFIK
    # ==========================================
    # ==========================================
    # FITUR BARU: DASHBOARD GRAFIK & STATISTIK
    # ==========================================
    def window_dashboard(self):
        win = tk.Toplevel(self.root)
        win.title("Dashboard Penjualan & Statistik")
        win.geometry("900x700")
        win.configure(bg="#f0f0f0")

        try:
            conn = get_db_connection()
            cursor = conn.cursor()

            # 1. Ambil Data Statistik Umum (Total Pendapatan & Jumlah Transaksi)
            cursor.execute("SELECT SUM(total_bayar), COUNT(id_transaksi) FROM transaksi")
            stat_umum = cursor.fetchone()
            total_pendapatan = stat_umum[0] if stat_umum[0] else 0
            total_transaksi = stat_umum[1] if stat_umum[1] else 0

            # 2. Ambil Data Produk Terlaris
            cursor.execute("""
                SELECT p.nama_produk, SUM(dt.jumlah) as terjual
                FROM detail_transaksi dt
                JOIN produk p ON dt.id_produk = p.id_produk
                GROUP BY dt.id_produk
                ORDER BY terjual DESC LIMIT 1
            """)
            produk_terlaris = cursor.fetchone()
            nama_terlaris = produk_terlaris[0] if produk_terlaris else "Belum ada"
            qty_terlaris = produk_terlaris[1] if produk_terlaris else 0

            # 3. Ambil Total Sisa Stok
            cursor.execute("SELECT SUM(stok) FROM produk")
            total_stok = cursor.fetchone()[0]
            total_stok = total_stok if total_stok else 0

            # 4. Ambil Data Grafik (7 Hari Terakhir)
            cursor.execute("""
                SELECT DATE(tanggal) as tgl, SUM(total_bayar) as pendapatan 
                FROM transaksi 
                GROUP BY DATE(tanggal) 
                ORDER BY tgl DESC LIMIT 7
            """)
            data_grafik = cursor.fetchall()
            conn.close()

            # --- BAGIAN ATAS: KARTU STATISTIK ---
            frame_stat = tk.Frame(win, bg="#f0f0f0")
            frame_stat.pack(fill=tk.X, padx=20, pady=20)

            # Fungsi bantuan untuk membuat kartu
            def buat_kartu(parent, judul, nilai, warna_bg, warna_teks, kolom):
                card = tk.Frame(parent, bg=warna_bg, bd=2, relief=tk.RAISED)
                card.grid(row=0, column=kolom, padx=10, pady=10, sticky="nsew")
                tk.Label(card, text=judul, font=("Arial", 10), bg=warna_bg, fg="white").pack(pady=(10, 0))
                tk.Label(card, text=nilai, font=("Arial", 16, "bold"), bg=warna_bg, fg=warna_teks).pack(pady=(0, 10))

            # Konfigurasi grid agar responsif
            frame_stat.columnconfigure(0, weight=1)
            frame_stat.columnconfigure(1, weight=1)
            frame_stat.columnconfigure(2, weight=1)
            frame_stat.columnconfigure(3, weight=1)

            buat_kartu(frame_stat, "Total Pendapatan", f"Rp {total_pendapatan:,}", "#2E86C1", "white", 0)
            buat_kartu(frame_stat, "Total Transaksi", str(total_transaksi), "#28B463", "white", 1)
            buat_kartu(frame_stat, "Produk Terlaris", f"{nama_terlaris} ({qty_terlaris} pcs)", "#E67E22", "white", 2)
            buat_kartu(frame_stat, "Sisa Stok Gudang", f"{total_stok} pcs", "#8E44AD", "white", 3)

            # --- BAGIAN BAWAH: GRAFIK ---
            frame_grafik = tk.Frame(win, bg="white", bd=2, relief=tk.SUNKEN)
            frame_grafik.pack(fill=tk.BOTH, expand=True, padx=20, pady=(0, 20))

            if not data_grafik:
                tk.Label(frame_grafik, text="Belum ada data transaksi untuk menampilkan grafik.", font=("Arial", 12), bg="white").pack(pady=100)
                return

            # Siapkan data untuk grafik
            data_grafik.reverse()
            tanggal = [str(row[0].strftime('%d-%m')) for row in data_grafik]
            pendapatan = [row[1] for row in data_grafik]

            # Gambar Grafik
            fig, ax = plt.subplots(figsize=(7, 4))
            bars = ax.bar(tanggal, pendapatan, color='#3498DB')

            ax.set_title("Grafik Pendapatan Harian (7 Hari Terakhir)", pad=15)
            ax.set_ylabel("Pendapatan (Rp)")
            ax.set_xlabel("Tanggal")
            ax.spines['top'].set_visible(False)
            ax.spines['right'].set_visible(False)

            # Menambahkan label angka di atas batang grafik
            for bar in bars:
                yval = bar.get_height()
                ax.text(bar.get_x() + bar.get_width()/2, yval, f'Rp {int(yval):,}', ha='center', va='bottom', fontsize=8)

            # Embed Matplotlib ke Tkinter
            canvas = FigureCanvasTkAgg(fig, master=frame_grafik)
            canvas.draw()
            canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        except Exception as e:
            messagebox.showerror("Error", f"Gagal memuat dashboard: {e}")


# ==========================================
# ENTRY POINT
# ==========================================
if __name__ == "__main__":
    root_login = tk.Tk()
    app_login = LoginWindow(root_login)
    root_login.mainloop()