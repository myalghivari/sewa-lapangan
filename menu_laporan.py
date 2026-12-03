import openpyxl
import os
from datetime import datetime, date

FILE_NAME = 'data_lapangan.xlsx'


# ---------------------------------------------------------------
# Fungsi bantu
# ---------------------------------------------------------------
def ke_tanggal(nilai):
    """Mengubah nilai sel (string/datetime/date) menjadi objek date. Gagal -> None."""
    if isinstance(nilai, datetime):
        return nilai.date()
    if isinstance(nilai, date):
        return nilai
    try:
        return datetime.strptime(str(nilai).strip()[:10], "%Y-%m-%d").date()
    except ValueError:
        return None


def ke_int(nilai):
    """Mengubah nilai sel menjadi integer, nilai kosong/rusak dianggap 0."""
    try:
        return int(float(nilai))
    except (TypeError, ValueError):
        return 0


def rupiah(angka):
    return f"Rp{angka:,}"


def muat_data():
    """
    Membaca seluruh data yang dibutuhkan laporan dari data_lapangan.xlsx.
    Mengembalikan dictionary berisi: pembayaran, booking_lapangan, nama_lapangan, penyewaan.
    Mengembalikan None jika data belum tersedia.
    """
    if not os.path.exists(FILE_NAME):
        print("File data lapangan tidak ditemukan.")
        return None

    workbook = openpyxl.load_workbook(FILE_NAME, data_only=True)

    if 'Pembayaran' not in workbook.sheetnames:
        print("Belum ada data pembayaran, laporan pendapatan belum dapat dibuat.")
        workbook.close()
        return None

    # Sheet Pembayaran: ID, Booking, Tanggal, Biaya Lapangan, Biaya Alat, Total, Diterima, Kembalian, Metode
    pembayaran = []
    for row in workbook['Pembayaran'].iter_rows(min_row=2, values_only=True):
        if row[0] is None:
            continue
        pembayaran.append({
            'id': str(row[0]),
            'booking': str(row[1]),
            'tanggal': ke_tanggal(row[2]),
            'lapangan': ke_int(row[3]),
            'alat': ke_int(row[4]),
            'total': ke_int(row[5]),
            'metode': str(row[8]),
        })

    # Sheet Lapangan: ID -> Nama
    nama_lapangan = {}
    if 'Lapangan' in workbook.sheetnames:
        for row in workbook['Lapangan'].iter_rows(min_row=2, values_only=True):
            if row[0] is not None:
                nama_lapangan[str(row[0])] = str(row[1])

    # Sheet Pemesanan: Kode Booking -> Kode Lapangan
    booking_lapangan = {}
    if 'Pemesanan' in workbook.sheetnames:
        for row in workbook['Pemesanan'].iter_rows(min_row=2, values_only=True):
            if row[0] is not None:
                booking_lapangan[str(row[0])] = str(row[3])

    # Sheet Penyewaan: ID, Booking, Nama Alat, Jumlah, Harga Satuan, Total
    penyewaan = []
    if 'Penyewaan' in workbook.sheetnames:
        for row in workbook['Penyewaan'].iter_rows(min_row=2, values_only=True):
            if row[0] is None:
                continue
            penyewaan.append({
                'booking': str(row[1]),
                'alat': str(row[2]),
                'jumlah': ke_int(row[3]),
                'total': ke_int(row[5]),
            })

    workbook.close()
    return {
        'pembayaran': pembayaran,
        'booking_lapangan': booking_lapangan,
        'nama_lapangan': nama_lapangan,
        'penyewaan': penyewaan,
    }


def input_tanggal(pesan, default=None):
    """Meminta input tanggal YYYY-MM-DD. Kosong = default. Tidak valid -> None."""
    teks = input(pesan).strip()
    if not teks and default is not None:
        return default
    try:
        return datetime.strptime(teks, "%Y-%m-%d").date()
    except ValueError:
        print("Format tanggal tidak valid. Gunakan format YYYY-MM-DD.")
        return None


# ---------------------------------------------------------------
# Inti laporan
# ---------------------------------------------------------------
def tampilkan_laporan(judul, data, transaksi):
    """Mencetak detail transaksi dan ringkasan pendapatan dari daftar transaksi terpilih."""
    print(f"\n===== {judul} =====")

    if not transaksi:
        print("Tidak ada transaksi pembayaran pada periode ini.")
        return

    transaksi = sorted(transaksi, key=lambda t: (t['tanggal'] or date.min, t['id']))

    # --- Detail transaksi ---
    print("-" * 82)
    print(f"{'ID':<6} | {'Tanggal':<10} | {'Booking':<8} | {'Lapangan':<11} | {'Alat':<10} | {'Total':<12} | Metode")
    print("-" * 82)
    for t in transaksi:
        tgl = t['tanggal'].strftime('%Y-%m-%d') if t['tanggal'] else '-'
        print(f"{t['id']:<6} | {tgl:<10} | {t['booking']:<8} | {rupiah(t['lapangan']):<11} | "
              f"{rupiah(t['alat']):<10} | {rupiah(t['total']):<12} | {t['metode']}")
    print("-" * 82)

    # --- Ringkasan umum ---
    total_lapangan = sum(t['lapangan'] for t in transaksi)
    total_alat = sum(t['alat'] for t in transaksi)
    total_semua = sum(t['total'] for t in transaksi)

    print("\nRINGKASAN PENDAPATAN")
    print(f"Jumlah transaksi         : {len(transaksi)}")
    print(f"Pendapatan sewa lapangan : {rupiah(total_lapangan)}")
    print(f"Pendapatan sewa alat     : {rupiah(total_alat)}")
    print(f"TOTAL PENDAPATAN         : {rupiah(total_semua)}")
    print(f"Rata-rata per transaksi  : {rupiah(total_semua // len(transaksi))}")

    # --- Per metode pembayaran ---
    per_metode = {}
    for t in transaksi:
        jumlah, total = per_metode.get(t['metode'], (0, 0))
        per_metode[t['metode']] = (jumlah + 1, total + t['total'])

    print("\nPENDAPATAN PER METODE PEMBAYARAN")
    for metode, (jumlah, total) in sorted(per_metode.items(), key=lambda x: x[1][1], reverse=True):
        print(f"- {metode:<14}: {rupiah(total):<13} ({jumlah} transaksi)")

    # --- Per lapangan (Pembayaran -> Pemesanan -> Lapangan), hanya biaya sewa lapangan ---
    per_lapangan = {}
    for t in transaksi:
        kode = data['booking_lapangan'].get(t['booking'])
        if kode is None:
            nama = "(Data pemesanan sudah dihapus)"
        else:
            nama = f"{kode} - {data['nama_lapangan'].get(kode, 'Lapangan sudah dihapus')}"
        jumlah, total = per_lapangan.get(nama, (0, 0))
        per_lapangan[nama] = (jumlah + 1, total + t['lapangan'])

    print("\nPENDAPATAN SEWA PER LAPANGAN")
    for nama, (jumlah, total) in sorted(per_lapangan.items(), key=lambda x: x[1][1], reverse=True):
        print(f"- {nama:<34}: {rupiah(total):<13} ({jumlah} transaksi)")

    # --- Per alat (hanya untuk booking yang pembayarannya masuk periode ini) ---
    booking_terpilih = {t['booking'] for t in transaksi}
    per_alat = {}
    for p in data['penyewaan']:
        if p['booking'] in booking_terpilih:
            unit, total = per_alat.get(p['alat'], (0, 0))
            per_alat[p['alat']] = (unit + p['jumlah'], total + p['total'])

    if per_alat:
        print("\nPENDAPATAN SEWA PER ALAT")
        for alat, (unit, total) in sorted(per_alat.items(), key=lambda x: x[1][1], reverse=True):
            print(f"- {alat:<24}: {rupiah(total):<13} ({unit} unit)")


# ---------------------------------------------------------------
# Pilihan laporan
# ---------------------------------------------------------------
def laporan_harian():
    tanggal = input_tanggal("Masukkan tanggal (YYYY-MM-DD, kosongkan = hari ini): ", date.today())
    if tanggal is None:
        return

    data = muat_data()
    if data is None:
        return

    transaksi = [t for t in data['pembayaran'] if t['tanggal'] == tanggal]
    tampilkan_laporan(f"LAPORAN PENDAPATAN HARIAN - {tanggal.strftime('%d-%m-%Y')}", data, transaksi)


def laporan_bulanan():
    bulan_ini = date.today().strftime('%Y-%m')
    teks = input(f"Masukkan bulan (YYYY-MM, kosongkan = {bulan_ini}): ").strip() or bulan_ini

    try:
        bulan = datetime.strptime(teks, "%Y-%m")
    except ValueError:
        print("Format bulan tidak valid. Gunakan format YYYY-MM, contoh: 2026-11.")
        return

    data = muat_data()
    if data is None:
        return

    transaksi = [
        t for t in data['pembayaran']
        if t['tanggal'] and t['tanggal'].year == bulan.year and t['tanggal'].month == bulan.month
    ]
    tampilkan_laporan(f"LAPORAN PENDAPATAN BULANAN - {bulan.strftime('%m-%Y')}", data, transaksi)


def laporan_periode():
    awal = input_tanggal("Masukkan tanggal awal  (YYYY-MM-DD): ")
    if awal is None:
        return
    akhir = input_tanggal("Masukkan tanggal akhir (YYYY-MM-DD): ")
    if akhir is None:
        return

    if awal > akhir:
        print("Tanggal awal tidak boleh lebih besar dari tanggal akhir.")
        return

    data = muat_data()
    if data is None:
        return

    transaksi = [t for t in data['pembayaran'] if t['tanggal'] and awal <= t['tanggal'] <= akhir]
    tampilkan_laporan(
        f"LAPORAN PENDAPATAN {awal.strftime('%d-%m-%Y')} s/d {akhir.strftime('%d-%m-%Y')}",
        data, transaksi
    )


def laporan_keseluruhan():
    data = muat_data()
    if data is None:
        return
    tampilkan_laporan("LAPORAN PENDAPATAN KESELURUHAN", data, data['pembayaran'])


def laporan_tagihan_belum_lunas():
    """Daftar pemesanan yang belum dibayar (potensi pendapatan yang belum masuk)."""
    if not os.path.exists(FILE_NAME):
        print("File data lapangan tidak ditemukan.")
        return

    workbook = openpyxl.load_workbook(FILE_NAME, data_only=True)
    if 'Pemesanan' not in workbook.sheetnames:
        print("Sheet Pemesanan belum ada.")
        workbook.close()
        return

    biaya_alat = {}
    if 'Penyewaan' in workbook.sheetnames:
        for row in workbook['Penyewaan'].iter_rows(min_row=2, values_only=True):
            if row[0] is not None:
                biaya_alat[str(row[1])] = biaya_alat.get(str(row[1]), 0) + ke_int(row[5])

    belum_lunas = []
    for row in workbook['Pemesanan'].iter_rows(min_row=2, values_only=True):
        if row[0] is None or str(row[8]) == "Lunas":
            continue
        kode = str(row[0])
        tagihan = ke_int(row[7]) + biaya_alat.get(kode, 0)
        tgl = ke_tanggal(row[4])
        belum_lunas.append((kode, str(row[1]), tgl.strftime('%Y-%m-%d') if tgl else str(row[4]), tagihan))
    workbook.close()

    print("\n===== PEMESANAN BELUM LUNAS =====")
    if not belum_lunas:
        print("Semua pemesanan sudah lunas.")
        return

    print("-" * 56)
    print(f"{'Booking':<8} | {'Penyewa':<16} | {'Tanggal':<10} | Tagihan")
    print("-" * 56)
    for kode, nama, tgl, tagihan in belum_lunas:
        print(f"{kode:<8} | {nama:<16} | {tgl:<10} | {rupiah(tagihan)}")
    print("-" * 56)
    print(f"Jumlah pemesanan belum lunas : {len(belum_lunas)}")
    print(f"Total tagihan belum masuk    : {rupiah(sum(b[3] for b in belum_lunas))}")


# ---------------------------------------------------------------
# Menu Laporan
# ---------------------------------------------------------------
def menu_laporan():
    while True:
        print("\n--- Menu Laporan Pendapatan ---")
        print("1. Laporan Harian")
        print("2. Laporan Bulanan")
        print("3. Laporan Per Periode")
        print("4. Laporan Keseluruhan")
        print("5. Pemesanan Belum Lunas")
        print("6. Kembali ke Menu Utama")
        sub_pilihan = input("Pilih menu: ").strip()

        if sub_pilihan == '1':
            laporan_harian()
        elif sub_pilihan == '2':
            laporan_bulanan()
        elif sub_pilihan == '3':
            laporan_periode()
        elif sub_pilihan == '4':
            laporan_keseluruhan()
        elif sub_pilihan == '5':
            laporan_tagihan_belum_lunas()
        elif sub_pilihan == '6':
            break
        else:
            print("Pilihan tidak valid, silakan masukkan angka 1-6.")