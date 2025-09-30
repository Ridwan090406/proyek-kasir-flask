import sqlite3

# Membuat atau menghubungkan ke file database
conn = sqlite3.connect('kasir.db')
cursor = conn.cursor()

# 1. Membuat tabel untuk produk (jika belum ada)
cursor.execute('''
    CREATE TABLE IF NOT EXISTS produk (
        kode TEXT PRIMARY KEY,
        nama TEXT NOT NULL,
        harga INTEGER NOT NULL,
        stok INTEGER NOT NULL
    )
''')

# 2. Membuat tabel untuk transaksi (jika belum ada)
cursor.execute('''
    CREATE TABLE IF NOT EXISTS transaksi (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        waktu TEXT NOT NULL,
        items TEXT NOT NULL,
        total INTEGER NOT NULL
    )
''')

# 3. Membuat tabel untuk pengguna (jika belum ada)
cursor.execute('''
    CREATE TABLE IF NOT EXISTS users (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        username TEXT UNIQUE NOT NULL,
        password_hash TEXT NOT NULL,
        role TEXT NOT NULL
    )
''')

# 4. Menambahkan kolom-kolom baru ke tabel yang sudah ada (aman untuk dijalankan berulang kali)
try:
    cursor.execute('ALTER TABLE produk ADD COLUMN kategori TEXT NOT NULL DEFAULT "Primer"')
    print("Kolom 'kategori' berhasil ditambahkan.")
except sqlite3.OperationalError:
    print("Kolom 'kategori' sudah ada.")

try:
    cursor.execute('ALTER TABLE produk ADD COLUMN harga_beli INTEGER NOT NULL DEFAULT 0')
    print("Kolom 'harga_beli' berhasil ditambahkan.")
except sqlite3.OperationalError:
    print("Kolom 'harga_beli' sudah ada.")

try:
    cursor.execute('ALTER TABLE transaksi ADD COLUMN tipe_transaksi TEXT NOT NULL DEFAULT "Penjualan"')
    print("Kolom 'tipe_transaksi' berhasil ditambahkan.")
except sqlite3.OperationalError:
    print("Kolom 'tipe_transaksi' sudah ada.")

try:
    cursor.execute('ALTER TABLE transaksi ADD COLUMN detail_pelanggan TEXT')
    print("Kolom 'detail_pelanggan' berhasil ditambahkan.")
except sqlite3.OperationalError:
    print("Kolom 'detail_pelanggan' sudah ada.")


print("Database dan semua tabel berhasil disiapkan.")

# Menyimpan perubahan dan menutup koneksi
conn.commit()
conn.close()

