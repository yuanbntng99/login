import customtkinter as ctk
from tkinter import messagebox, filedialog
import sqlite3
from datetime import datetime
import openpyxl
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas

# ======= Database =======
conn = sqlite3.connect("penjualan_pro.db")
cur = conn.cursor()

# Users
cur.execute("""
CREATE TABLE IF NOT EXISTS users (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    username TEXT UNIQUE,
    password TEXT,
    role TEXT
)
""")
# Kategori
cur.execute("""
CREATE TABLE IF NOT EXISTS kategori (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    nama_kategori TEXT UNIQUE
)
""")
# Produk
cur.execute("""
CREATE TABLE IF NOT EXISTS produk (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    nama_produk TEXT,
    harga REAL,
    stok INTEGER,
    kategori_id INTEGER,
    FOREIGN KEY(kategori_id) REFERENCES kategori(id)
)
""")
# Transaksi
cur.execute("""
CREATE TABLE IF NOT EXISTS transaksi (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    produk_id INTEGER,
    jumlah INTEGER,
    total REAL,
    tanggal TEXT,
    FOREIGN KEY(produk_id) REFERENCES produk(id)
)
""")
conn.commit()

# Default user/admin
cur.execute("SELECT * FROM users WHERE username='admin'")
if not cur.fetchone():
    cur.execute("INSERT INTO users (username,password,role) VALUES (?,?,?)", ("admin","admin123","admin"))
    cur.execute("INSERT INTO users (username,password,role) VALUES (?,?,?)", ("user","user123","user"))
    conn.commit()

# ======= GUI Login =======
def login():
    username = username_entry.get()
    password = password_entry.get()
    cur.execute("SELECT role FROM users WHERE username=? AND password=?", (username,password))
    result = cur.fetchone()
    if result:
        role = result[0]
        login_win.destroy()
        if role == "admin":
            admin_page()
        else:
            user_page(username)
    else:
        messagebox.showerror("Gagal Login","Username atau password salah!")

login_win = ctk.CTk()
login_win.title("Login Aplikasi Penjualan Profesional")
login_win.geometry("400x300")

ctk.CTkLabel(login_win,text="Login",font=("Arial",24,"bold")).pack(pady=20)
username_entry = ctk.CTkEntry(login_win,placeholder_text="Username")
username_entry.pack(pady=10)
password_entry = ctk.CTkEntry(login_win,placeholder_text="Password",show="*")
password_entry.pack(pady=10)
ctk.CTkButton(login_win,text="Login",command=login).pack(pady=20)

# ======= Admin Page =======
def admin_page():
    win = ctk.CTk()
    win.title("Admin Dashboard Profesional")
    win.geometry("850x600")

    ctk.CTkLabel(win,text="Dashboard Admin",font=("Arial",24,"bold")).pack(pady=10)

    # Entries produk
    id_entry = ctk.CTkEntry(win,placeholder_text="ID (edit/hapus)")
    id_entry.pack(pady=5)
    nama_entry = ctk.CTkEntry(win,placeholder_text="Nama Produk")
    nama_entry.pack(pady=5)
    harga_entry = ctk.CTkEntry(win,placeholder_text="Harga")
    harga_entry.pack(pady=5)
    stok_entry = ctk.CTkEntry(win,placeholder_text="Stok")
    stok_entry.pack(pady=5)
    kategori_entry = ctk.CTkEntry(win,placeholder_text="Kategori")
    kategori_entry.pack(pady=5)

    produk_box = ctk.CTkTextbox(win,width=800,height=200)
    produk_box.pack(pady=10)
    transaksi_box = ctk.CTkTextbox(win,width=800,height=150)
    transaksi_box.pack(pady=10)

    # ======= Fungsi =======
    def tampilkan_produk():
        produk_box.delete("1.0","end")
        cur.execute("""
            SELECT p.id,p.nama_produk,p.harga,p.stok,k.nama_kategori
            FROM produk p LEFT JOIN kategori k ON p.kategori_id=k.id
        """)
        for p in cur.fetchall():
            produk_box.insert("end",f"ID:{p[0]} | {p[1]} | Harga: Rp {p[2]:,.2f} | Stok: {p[3]} | Kategori: {p[4]}\n")

    def tampilkan_transaksi():
        transaksi_box.delete("1.0","end")
        cur.execute("""
            SELECT t.id,p.nama_produk,t.jumlah,t.total,t.tanggal
            FROM transaksi t JOIN produk p ON t.produk_id=p.id
            ORDER BY t.id DESC
        """)
        for t in cur.fetchall():
            transaksi_box.insert("end",f"ID:{t[0]} | Produk:{t[1]} | Jumlah:{t[2]} | Total: Rp {t[3]:,.2f} | Tanggal:{t[4]}\n")

    def tambah_produk():
        nama = nama_entry.get()
        kategori = kategori_entry.get()
        try:
            harga = float(harga_entry.get())
            stok = int(stok_entry.get())
        except:
            messagebox.showerror("Error","Harga harus angka, stok integer")
            return
        # kategori
        cur.execute("SELECT id FROM kategori WHERE nama_kategori=?", (kategori,))
        kat = cur.fetchone()
        if not kat:
            cur.execute("INSERT INTO kategori (nama_kategori) VALUES (?)",(kategori,))
            conn.commit()
            cur.execute("SELECT id FROM kategori WHERE nama_kategori=?", (kategori,))
            kat = cur.fetchone()
        kategori_id = kat[0]
        cur.execute("INSERT INTO produk (nama_produk,harga,stok,kategori_id) VALUES (?,?,?,?)",(nama,harga,stok,kategori_id))
        conn.commit()
        tampilkan_produk()

    def edit_produk():
        try:
            idp = int(id_entry.get())
            harga = float(harga_entry.get())
            stok = int(stok_entry.get())
        except:
            messagebox.showerror("Error","ID,harga,stok harus angka")
            return
        cur.execute("UPDATE produk SET harga=?,stok=? WHERE id=?",(harga,stok,idp))
        conn.commit()
        tampilkan_produk()

    def hapus_produk():
        try:
            idp=int(id_entry.get())
        except:
            messagebox.showerror("Error","ID harus angka")
            return
        cur.execute("DELETE FROM produk WHERE id=?",(idp,))
        conn.commit()
        tampilkan_produk()

    def export_excel():
        filename = filedialog.asksaveasfilename(defaultextension=".xlsx")
        if not filename:
            return
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title="Transaksi"
        ws.append(["ID","Produk","Jumlah","Total","Tanggal"])
        cur.execute("""
            SELECT t.id,p.nama_produk,t.jumlah,t.total,t.tanggal
            FROM transaksi t JOIN produk p ON t.produk_id=p.id
        """)
        for t in cur.fetchall():
            ws.append(list(t))
        wb.save(filename)
        messagebox.showinfo("Sukses","Laporan berhasil di export ke Excel")

    def export_pdf():
        filename = filedialog.asksaveasfilename(defaultextension=".pdf")
        if not filename:
            return
        c = canvas.Canvas(filename,pagesize=letter)
        c.setFont("Helvetica",12)
        y=750
        cur.execute("""
            SELECT t.id,p.nama_produk,t.jumlah,t.total,t.tanggal
            FROM transaksi t JOIN produk p ON t.produk_id=p.id
        """)
        for t in cur.fetchall():
            text=f"ID:{t[0]} | Produk:{t[1]} | Jumlah:{t[2]} | Total: Rp {t[3]:,.2f} | Tanggal:{t[4]}"
            c.drawString(30,y,text)
            y-=20
            if y<50:
                c.showPage()
                y=750
        c.save()
        messagebox.showinfo("Sukses","Laporan berhasil di export ke PDF")

    # Buttons
    ctk.CTkButton(win,text="Tambah Produk",command=tambah_produk).pack(pady=5)
    ctk.CTkButton(win,text="Edit Produk",command=edit_produk).pack(pady=5)
    ctk.CTkButton(win,text="Hapus Produk",command=hapus_produk).pack(pady=5)
    ctk.CTkButton(win,text="Refresh Produk",command=tampilkan_produk).pack(pady=5)
    ctk.CTkButton(win,text="Lihat Transaksi",command=tampilkan_transaksi).pack(pady=5)
    ctk.CTkButton(win,text="Export Laporan Excel",command=export_excel).pack(pady=5)
    ctk.CTkButton(win,text="Export Laporan PDF",command=export_pdf).pack(pady=5)

    tampilkan_produk()
    tampilkan_transaksi()
    win.mainloop()

# ======= User Page =======
def user_page(username):
    win = ctk.CTk()
    win.title(f"User Dashboard Profesional - {username}")
    win.geometry("750x600")

    ctk.CTkLabel(win,text=f"Selamat Datang, {username}",font=("Arial",20,"bold")).pack(pady=10)

    listbox = ctk.CTkTextbox(win,width=700,height=300)
    listbox.pack(pady=10)
    produk_entry = ctk.CTkEntry(win,placeholder_text="Nama Produk")
    produk_entry.pack(pady=5)
    jumlah_entry = ctk.CTkEntry(win,placeholder_text="Jumlah beli")
    jumlah_entry.pack(pady=5)
    total_label = ctk.CTkLabel(win,text="Total: Rp 0")
    total_label.pack(pady=5)

    transaksi_box = ctk.CTkTextbox(win,width=700,height=150)
    transaksi_box.pack(pady=10)

    def tampilkan_produk():
        listbox.delete("1.0","end")
        cur.execute("""
            SELECT p.nama_produk,p.harga,p.stok,k.nama_kategori
            FROM produk p JOIN kategori k ON p.kategori_id=k.id
        """)
        for p in cur.fetchall():
            listbox.insert("end",f"{p[0]} | Harga: Rp {p[1]:,.2f} | Stok: {p[2]} | Kategori:{p[3]}\n")

    def beli_produk():
        nama = produk_entry.get()
        try:
            jumlah = int(jumlah_entry.get())
        except:
            messagebox.showerror("Error","Jumlah harus angka")
            return
        cur.execute("SELECT id,harga,stok FROM produk WHERE nama_produk=?",(nama,))
        produk = cur.fetchone()
        if not produk:
            messagebox.showerror("Error","Produk tidak ditemukan")
            return
        pid,harga,stok=produk
        if jumlah>stok:
            messagebox.showerror("Error","Stok tidak cukup")
            return
        total = harga*jumlah
        tanggal=datetime.now().strftime("%Y-%m-%d")
        cur.execute("UPDATE produk SET stok=? WHERE id=?",(stok-jumlah,pid))
        cur.execute("INSERT INTO transaksi (produk_id,jumlah,total,tanggal) VALUES (?,?,?,?)",(pid,jumlah,total,tanggal))
        conn.commit()
        total_label.configure(text=f"Total: Rp {total:,.2f}")
        tampilkan_produk()
        tampilkan_transaksi_user()
        messagebox.showinfo("Sukses","Transaksi berhasil")

    def tampilkan_transaksi_user():
        transaksi_box.delete("1.0","end")
        cur.execute("""
            SELECT t.id,p.nama_produk,t.jumlah,t.total,t.tanggal
            FROM transaksi t JOIN produk p ON t.produk_id=p.id
            ORDER BY t.id DESC LIMIT 10
        """)
        for t in cur.fetchall():
            transaksi_box.insert("end",f"ID:{t[0]} | Produk:{t[1]} | Jumlah:{t[2]} | Total: Rp {t[3]:,.2f} | Tanggal:{t[4]}\n")

    ctk.CTkButton(win,text="Beli Produk",command=beli_produk).pack(pady=5)
    ctk.CTkButton(win,text="Refresh Produk",command=tampilkan_produk).pack(pady=5)

    tampilkan_produk()
    tampilkan_transaksi_user()
    win.mainloop()

login_win.mainloop()
