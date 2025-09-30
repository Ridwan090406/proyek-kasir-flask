from flask import Flask, render_template, request, redirect, url_for, flash, session, Response, jsonify
from functools import wraps
from kasir_logic import KasirLogic
import calendar
from datetime import datetime
import pandas as pd
import io
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

app = Flask(__name__)
app.secret_key = 'ini_adalah_kunci_rahasia_saya_123'
kasir = KasirLogic()

# --- DECORATORS ---
def login_required(f):
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if 'username' not in session: return redirect(url_for('login', next=request.url))
        return f(*args, **kwargs)
    return decorated_function

def admin_required(f):
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if session.get('role') != 'admin':
            flash("Anda tidak memiliki akses ke halaman ini.", "error"); return redirect(url_for('index'))
        return f(*args, **kwargs)
    return decorated_function

# --- RUTE AUTENTIKASI ---
@app.route('/login', methods=['GET', 'POST'])
def login():
    if 'username' in session: return redirect(url_for('dashboard'))
    if request.method == 'POST':
        user = kasir.check_user(request.form['username'], request.form['password'])
        if user:
            session['username'] = user['username']; session['role'] = user['role']
            flash('Login berhasil!', 'success'); return redirect(url_for('dashboard'))
        else: flash('Username atau password salah.', "error")
    return render_template('login.html')

@app.route('/register', methods=['GET', 'POST'])
def register():
    if request.method == 'POST':
        hasil = kasir.register_user(request.form['username'], request.form['password'], role='admin')
        if "Sukses" in hasil: flash(hasil, "success"); return redirect(url_for('login'))
        else: flash(hasil, "error")
    return render_template('register.html')

@app.route('/logout')
@login_required
def logout():
    session.clear(); flash('Anda telah logout.', 'info'); return redirect(url_for('login'))

# --- RUTE HALAMAN UTAMA ---
@app.route('/dashboard')
@login_required
@admin_required
def dashboard():
    return render_template('dashboard.html')

@app.route('/')
@login_required
def index():
    search_term = request.args.get('q', '')
    produk_list = kasir.cari_produk(search_term) if search_term else kasir.get_semua_produk()
    produk_berkategori = {}
    for kode, detail in produk_list.items():
        kategori = detail.get('kategori', 'Lainnya')
        if kategori not in produk_berkategori: produk_berkategori[kategori] = {}
        produk_berkategori[kategori][kode] = detail
    keranjang = kasir.get_isi_keranjang(); total = kasir.hitung_total_dan_diskon()
    return render_template('index.html', produk_berkategori=produk_berkategori, keranjang_list=keranjang, total_info=total, search_term=search_term)

@app.route('/sembako')
@login_required
def sembako_page():
    search_term = request.args.get('q', '')
    produk_list = kasir.cari_produk(search_term) if search_term else kasir.get_semua_produk()
    produk_berkategori = {}
    for kode, detail in produk_list.items():
        kategori = detail.get('kategori', 'Lainnya')
        if kategori not in produk_berkategori: produk_berkategori[kategori] = {}
        produk_berkategori[kategori][kode] = detail
    keranjang = kasir.get_isi_keranjang(); total = kasir.hitung_total_dan_diskon()
    return render_template('sembako.html', produk_berkategori=produk_berkategori, keranjang_list=keranjang, total_info=total, search_term=search_term)

# --- RUTE AKSI (POST) ---
@app.route('/keranjang/tambah', methods=['POST'])
@login_required
def tambah_ke_keranjang_act():
    try:
        kuantitas = int(request.form['kuantitas'])
        if kuantitas > 0:
            hasil = kasir.tambah_ke_keranjang(request.form['kode_produk'], kuantitas)
            if "Error" in hasil: flash(hasil, "error")
        else: flash("Jumlah harus lebih dari 0.", "error")
    except (ValueError, KeyError): flash("Input tidak valid.", "error")
    return redirect(request.referrer or url_for('index'))

@app.route('/keranjang/hapus/<kode>') # Menggunakan GET dan parameter URL
@login_required
def hapus_item_keranjang_act(kode):
    kasir.hapus_item_keranjang(kode)
    flash("Satu item berhasil dihapus dari keranjang.", "info")
    # Redirect kembali ke halaman sebelumnya (bisa kasir atau sembako)
    return redirect(request.referrer or url_for('index'))

@app.route('/transaksi/bayar', methods=['POST'])
@login_required
def bayar_act():
    if kasir.get_isi_keranjang():
        id_transaksi = kasir.checkout(tipe="Penjualan")
        if id_transaksi: return redirect(url_for('struk', id_transaksi=id_transaksi))
    flash("Keranjang kosong, tidak ada yang bisa dibayar.", "error")
    return redirect(url_for('index'))

@app.route('/transaksi/proses-sembako', methods=['POST'])
@login_required
def sembako_act():
    if kasir.get_isi_keranjang():
        detail_pelanggan = {"nama": request.form.get('nama_pengambil'), "pangkat": request.form.get('pangkat'), "asal": request.form.get('asal')}
        try: jumlah_bulan = int(request.form.get('jumlah_bulan', 1))
        except (ValueError, TypeError): jumlah_bulan = 1
        total_belanja = kasir.hitung_total_dan_diskon()['total_akhir']
        total_jatah = 100000 * jumlah_bulan
        if total_belanja > total_jatah and 'izinkan_kelebihan' not in request.form:
            flash(f"Total belanja (Rp {total_belanja:,}) melebihi jatah (Rp {total_jatah:,}). Centang 'Izinkan Kelebihan' untuk melanjutkan.", "error")
            return redirect(url_for('sembako_page'))
        id_transaksi = kasir.checkout_sembako(detail_pelanggan, jumlah_bulan)
        if id_transaksi: return redirect(url_for('nota', id_transaksi=id_transaksi))
    flash("Keranjang kosong, tidak ada barang yang bisa diambil.", "error")
    return redirect(url_for('sembako_page'))

@app.route('/transaksi/batal', methods=['POST'])
@login_required
def batal_act():
    kasir.batal_transaksi(); flash("Transaksi dibatalkan.", "info"); return redirect(request.referrer or url_for('index'))

# --- RUTE MANAJEMEN ---
@app.route('/manage', methods=['GET', 'POST'])
@login_required
@admin_required
def manage_produk():
    if request.method == 'POST':
        if 'tambah_produk_baru' in request.form:
            hasil = kasir.tambah_produk_baru(request.form['nama'], request.form['harga_beli'], request.form['harga'], request.form['stok'], request.form['kategori'])
            if "Error" in hasil: flash(hasil, "error")
            else: flash(hasil, "success")
        elif 'tambah_banyak_produk' in request.form:
            data_mentah = request.form['data_produk']; baris_produk = data_mentah.strip().splitlines()
            sukses_tambah = 0; gagal_tambah = 0
            for baris in baris_produk:
                if not baris.strip(): continue
                try:
                    nama, harga_beli, harga, stok, kategori = baris.split(',')
                    hasil = kasir.tambah_produk_baru(nama.strip(), harga_beli.strip(), harga.strip(), stok.strip(), kategori.strip().capitalize())
                    if "Sukses" in hasil: sukses_tambah += 1
                    else: gagal_tambah += 1
                except ValueError: gagal_tambah += 1
            flash(f"Proses selesai: {sukses_tambah} produk berhasil ditambahkan, {gagal_tambah} produk gagal.", "info")
        elif 'hapus_produk' in request.form:
            flash(kasir.hapus_produk(request.form['kode']), "info")
        return redirect(url_for('manage_produk'))
    produk = kasir.get_semua_produk()
    return render_template('manage.html', produk_list=produk)

@app.route('/edit/<kode>', methods=['GET', 'POST'])
@login_required
@admin_required
def edit_produk(kode):
    if request.method == 'POST':
        hasil = kasir.edit_produk(kode, request.form['nama'], request.form['harga_beli'], request.form['harga'], request.form['stok'], request.form['kategori'])
        flash(hasil, "success"); return redirect(url_for('manage_produk'))
    produk = kasir.get_produk(kode)
    if not produk: flash("Produk tidak ditemukan!", "error"); return redirect(url_for('manage_produk'))
    return render_template('edit.html', produk=produk, kode=kode)

# --- RUTE LAPORAN & EXPORT ---
@app.route('/laporan', methods=['GET', 'POST'])
@login_required
@admin_required
def laporan():
    if request.method == 'POST':
        try:
            bulan = int(request.form['bulan']); tahun = int(request.form['tahun'])
            return export_laporan_bulanan(tahun, bulan)
        except (ValueError, KeyError): flash("Input bulan dan tahun tidak valid.", "error"); return redirect(url_for('laporan'))
    sekarang = datetime.now()
    months = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus", "September", "Oktober", "November", "Desember"]
    return render_template('laporan.html', bulan_sekarang=sekarang.month, tahun_sekarang=sekarang.year, months=months)

def export_laporan_bulanan(tahun, bulan):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        nama_bulan = calendar.month_name[bulan]
        header_font = Font(bold=True, color="FFFFFF"); header_fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid"); center_align = Alignment(horizontal='center', vertical='center'); wrap_align = Alignment(wrap_text=True, vertical='top', horizontal='center'); thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin')); currency_format = "Rp #,##0"
        
        # Sheet 1: Laporan Stok
        laporan_stok_data = kasir.get_laporan_inventaris_bulanan(tahun, bulan); df_stok = pd.DataFrame(laporan_stok_data)
        df_stok.to_excel(writer, sheet_name='Laporan Stok Bulanan', index=False, startrow=2); ws_stok = writer.sheets['Laporan Stok Bulanan']
        ws_stok.merge_cells('A1:G1'); ws_stok['A1'] = f"Laporan Stok Bulanan - {nama_bulan} {tahun}"; ws_stok['A1'].font = Font(bold=True, size=16); ws_stok['A1'].alignment = center_align
        for cell in ws_stok['A3:G3'][0]: cell.font = header_font; cell.fill = header_fill; cell.alignment = center_align
        for row in ws_stok.iter_rows(min_row=4, max_row=len(df_stok)+3):
            for cell in row: cell.border = thin_border
            ws_stok[f'C{row[0].row}'].number_format = currency_format
            ws_stok[f'D{row[0].row}'].number_format = currency_format
            for col_letter in ['E', 'F', 'G']: ws_stok[f'{col_letter}{row[0].row}'].alignment = center_align
        for col_idx, column in enumerate(df_stok.columns, 1):
            column_letter = get_column_letter(col_idx); max_length = len(str(column))
            for cell in ws_stok[column_letter]:
                try:
                    if len(str(cell.value)) > max_length: max_length = len(str(cell.value))
                except: pass
            adjusted_width = max_length + 5 if "Harga" in str(column) else max_length + 2
            ws_stok.column_dimensions[column_letter].width = adjusted_width
        
        # Sheet 2: Kalender Penjualan
        penjualan_harian = kasir.get_laporan_kalender_bulanan(tahun, bulan); cal_matrix = calendar.monthcalendar(tahun, bulan); nama_hari = ["Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu", "Minggu"]; df_kalender = pd.DataFrame(cal_matrix, columns=nama_hari); df_kalender.index = [f"Minggu {i+1}" for i in range(len(df_kalender))]
        
        # --- PERBAIKAN DI SINI ---
        df_kalender_formatted = df_kalender.map(lambda day: f"Tgl: {day}\nTerjual: {penjualan_harian.get(day, 0)}" if day != 0 else '')
        
        df_kalender_formatted.to_excel(writer, sheet_name=f'Kalender {nama_bulan}', index=True, startrow=2); ws_kal = writer.sheets[f'Kalender {nama_bulan}']
        ws_kal.merge_cells('A1:H1'); ws_kal['A1'] = f"Kalender Penjualan - {nama_bulan} {tahun}"; ws_kal['A1'].font = Font(bold=True, size=16); ws_kal['A1'].alignment = center_align
        for cell in ws_kal['A3:H3'][0]: cell.font = header_font; cell.fill = header_fill; cell.alignment = center_align
        for row_idx in range(len(df_kalender)):
            ws_kal.row_dimensions[row_idx+4].height = 45
            for col_idx in range(len(nama_hari)+1):
                cell = ws_kal.cell(row=row_idx+4, column=col_idx+1); cell.alignment = wrap_align; cell.border = thin_border
        for col_idx in range(len(nama_hari)+1): ws_kal.column_dimensions[get_column_letter(col_idx+1)].width = 15
        
        # Sheet 2: Ringkasan Penjualan
        df_ringkasan = df_stok[df_stok['Total Terjual Bulan Ini'] > 0][['Nama Barang', 'Kategori', 'Total Terjual Bulan Ini']].sort_values(by='Total Terjual Bulan Ini', ascending=False)
        start_col = 10; df_ringkasan.to_excel(writer, sheet_name=f'Kalender {nama_bulan}', index=False, startrow=2, startcol=start_col-1)
        ws_kal.merge_cells(start_row=1, start_column=start_col, end_row=1, end_column=start_col+2); ws_kal.cell(row=1, column=start_col).value = "Ringkasan Barang Terjual"; ws_kal.cell(row=1, column=start_col).font = Font(bold=True, size=16); ws_kal.cell(row=1, column=start_col).alignment = center_align
        for col_idx, col_name in enumerate(df_ringkasan.columns, start_col):
            cell = ws_kal.cell(row=3, column=col_idx); cell.value = col_name; cell.font = header_font; cell.fill = header_fill; cell.alignment = center_align
        for row_idx, row_data in enumerate(df_ringkasan.itertuples(index=False), 4):
            for col_idx, cell_value in enumerate(row_data, start_col):
                cell = ws_kal.cell(row=row_idx, column=col_idx); cell.value = cell_value; cell.border = thin_border
                if col_idx == start_col + 2: cell.alignment = center_align
        for col_idx, column in enumerate(df_ringkasan.columns, start_col):
            column_letter = get_column_letter(col_idx); max_length = 0
            for cell in ws_kal[column_letter]:
                try:
                    if len(str(cell.value)) > max_length: max_length = len(str(cell.value))
                except: pass
            ws_kal.column_dimensions[column_letter].width = max_length + 2
    output.seek(0)
    nama_file = f'laporan_{tahun}_{bulan:02d}.xlsx'
    return Response(output, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', headers={"Content-Disposition": f"attachment;filename={nama_file}"})

@app.route('/laporan/kalender')
@login_required
@admin_required
def laporan_kalender():
    sekarang = datetime.now(); tahun, bulan = sekarang.year, sekarang.month
    cal = calendar.monthcalendar(tahun, bulan); nama_bulan_en = calendar.month_name[bulan]
    data_penjualan = kasir.get_laporan_harian()
    return render_template('laporan_kalender.html', kalender=cal, tahun=tahun, nama_bulan=nama_bulan_en, data_penjualan=data_penjualan, bulan=bulan)

@app.route('/laporan/harian/<tanggal>')
@login_required
@admin_required
def laporan_harian(tanggal):
    data_penjualan = kasir.get_laporan_harian()
    detail_hari_ini = data_penjualan.get(tanggal)
    if not detail_hari_ini: flash("Tidak ada data penjualan untuk tanggal tersebut.", "error"); return redirect(url_for('laporan_kalender'))
    return render_template('laporan_harian.html', detail=detail_hari_ini, tanggal=tanggal)

@app.route('/struk/<int:id_transaksi>')
@login_required
def struk(id_transaksi):
    transaksi = kasir.get_transaksi_by_id(id_transaksi)
    if not transaksi or transaksi.get('tipe_transaksi') != 'Penjualan': flash("Struk tidak ditemukan!", "error"); return redirect(url_for('index'))
    return render_template('struk.html', trx=transaksi)

@app.route('/nota/<int:id_transaksi>')
@login_required
def nota(id_transaksi):
    transaksi = kasir.get_transaksi_by_id(id_transaksi)
    if not transaksi or transaksi.get('tipe_transaksi') != 'Sembako': flash("Nota tidak ditemukan!", "error"); return redirect(url_for('index'))
    return render_template('nota.html', trx=transaksi)

# --- API ENDPOINT ---
@app.route('/api/dashboard-data')
@login_required
@admin_required
def dashboard_data():
    sekarang = datetime.now(); data = kasir.get_dashboard_data(sekarang.year, sekarang.month)
    return jsonify(data)

@app.route('/api/search-produk')
@login_required
def api_search_produk():
    query = request.args.get('q', '')
    produk_list = kasir.cari_produk(query)
    produk_berkategori = {}
    for kode, detail in produk_list.items():
        kategori = detail.get('kategori', 'Lainnya')
        if kategori not in produk_berkategori: produk_berkategori[kategori] = {}
        produk_berkategori[kategori][kode] = detail
    return jsonify(produk_berkategori)

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5000, debug=True)

