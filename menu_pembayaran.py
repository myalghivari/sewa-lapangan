import openpyxl
import os
from datetime import datetime

FILE_NAME = 'data_lapangan.xlsx'

HEADER_PEMBAYARAN = [
    'ID Bayar', 'Kode Booking', 'Tanggal Bayar', 'Biaya Lapangan',
    'Biaya Alat', 'Total Bayar', 'Uang Diterima', 'Kembalian', 'Metode'
]

METODE_BAYAR = {
    '1': 'Tunai',
    '2': 'Transfer Bank',
    '3': 'E-Wallet',
}


def create_sheet_if_not_exists(workbook, sheet_name, header=None):
    """Buat sheet baru jika belum ada dan tambahkan header jika diperlukan."""
    if sheet_name not in workbook.sheetnames:
        sheet = workbook.create_sheet(sheet_name)
        if header:
            sheet.append(header)
    return workbook[sheet_name]


def buat_id_bayar(sheet):
    """Membuat ID pembayaran otomatis, contoh: PY001, PY002, dst."""
    nomor_terbesar = 0
    for row in sheet.iter_rows(min_row=2, values_only=True):
        if row[0] is not None:
            try:
                nomor_terbesar = max(nomor_terbesar, int(str(row[0])[2:]))
            except ValueError:
                pass
    return f"PY{nomor_terbesar + 1:03d}"


def hitung_biaya_alat(workbook, kode_booking):
    """Menjumlahkan seluruh biaya penyewaan alat milik satu kode booking."""
    if 'Penyewaan' not in workbook.sheetnames:
        return 0

    total = 0
    for row in workbook['Penyewaan'].iter_rows(min_row=2, values_only=True):
        if row[0] is not None and str(row[1]) == kode_booking:
            total += int(row[5])
    return total


# 1. Fungsi Proses Pembayaran
def proses_pembayaran():
    if not os.path.exists(FILE_NAME):
        print("File data lapangan belum ada. Tambahkan data lapangan dan pemesanan terlebih dahulu.")
        return

    workbook = openpyxl.load_workbook(FILE_NAME)
    if 'Pemesanan' not in workbook.sheetnames:
        print("Belum ada data pemesanan. Buat pemesanan lapangan terlebih dahulu.")
        workbook.close()
        return

    pemesanan_sheet = workbook['Pemesanan']
    kode_booking = input("Masukkan kode booking yang akan dibayar: ").strip().upper()

    # Cari data pemesanan (indeks 7 = biaya lapangan, indeks 8 = status bayar)
    baris_pemesanan = None
    for row in pemesanan_sheet.iter_rows(min_row=2):
        if row[0].value is not None and str(row[0].value) == kode_booking:
            baris_pemesanan = row
            break

    if baris_pemesanan is None:
        print("Kode booking tidak ditemukan.")
        workbook.close()
        return

    if str(baris_pemesanan[8].value) == "Lunas":
        print("Pemesanan ini sudah lunas.")
        workbook.close()
        return

    nama_penyewa = baris_pemesanan[1].value
    biaya_lapangan = int(baris_pemesanan[7].value)
    biaya_alat = hitung_biaya_alat(workbook, kode_booking)
    total_bayar = biaya_lapangan + biaya_alat

    # Tampilkan rincian tagihan
    print("\n===== RINCIAN TAGIHAN =====")
    print(f"Kode Booking   : {kode_booking}")
    print(f"Nama Penyewa   : {nama_penyewa}")
    print(f"Biaya Lapangan : Rp{biaya_lapangan:,}")
    print(f"Biaya Alat     : Rp{biaya_alat:,}")
    print("---------------------------")
    print(f"TOTAL BAYAR    : Rp{total_bayar:,}")

    # Pilih metode pembayaran
    print("\nMetode Pembayaran:")
    for nomor, nama in METODE_BAYAR.items():
        print(f"{nomor}. {nama}")
    pilihan_metode = input("Pilih metode pembayaran: ").strip()

    if pilihan_metode not in METODE_BAYAR:
        print("Metode pembayaran tidak valid.")
        workbook.close()
        return

    metode = METODE_BAYAR[pilihan_metode]

    # Tunai: input uang diterima & hitung kembalian. Non-tunai: dianggap pas.
    if metode == "Tunai":
        try:
            uang_diterima = int(input("Masukkan jumlah uang yang diterima: Rp").strip())
        except ValueError:
            print("Jumlah uang harus berupa angka.")
            workbook.close()
            return

        if uang_diterima < total_bayar:
            print(f"Uang kurang! Kekurangan: Rp{total_bayar - uang_diterima:,}. Pembayaran dibatalkan.")
            workbook.close()
            return
    else:
        uang_diterima = total_bayar

    kembalian = uang_diterima - total_bayar

    # Simpan ke sheet Pembayaran
    pembayaran_sheet = create_sheet_if_not_exists(workbook, 'Pembayaran', HEADER_PEMBAYARAN)
    id_bayar = buat_id_bayar(pembayaran_sheet)
    tanggal_bayar = datetime.today().strftime('%Y-%m-%d')

    pembayaran_sheet.append([
        id_bayar, kode_booking, tanggal_bayar, biaya_lapangan,
        biaya_alat, total_bayar, uang_diterima, kembalian, metode
    ])

    # Ubah status pemesanan menjadi Lunas
    baris_pemesanan[8].value = "Lunas"

    workbook.save(FILE_NAME)
    workbook.close()

    print(f"\nPembayaran berhasil (ID: {id_bayar}).")
    print(f"Kembalian: Rp{kembalian:,}")


# 2. Fungsi Tampil Pembayaran
def tampil_pembayaran():
    if not os.path.exists(FILE_NAME):
        print("File data lapangan tidak ditemukan.")
        return

    workbook = openpyxl.load_workbook(FILE_NAME)
    if 'Pembayaran' not in workbook.sheetnames:
        print("Sheet Pembayaran belum ada.")
        workbook.close()
        return

    sheet = workbook['Pembayaran']
    if sheet.max_row <= 1:
        print("Belum ada data pembayaran.")
        workbook.close()
        return

    print("\nRiwayat Pembayaran:")
    print("-" * 100)
    print(f"{'ID':<6} | {'Booking':<8} | {'Tanggal':<10} | {'Lapangan':<10} | {'Alat':<9} | {'Total':<11} | {'Metode'}")
    print("-" * 100)

    total_pendapatan = 0
    for row in sheet.iter_rows(min_row=2, values_only=True):
        if row[0] is None:
            continue
        tgl = row[2].strftime('%Y-%m-%d') if isinstance(row[2], datetime) else str(row[2])
        print(f"{str(row[0]):<6} | {str(row[1]):<8} | {tgl:<10} | Rp{int(row[3]):<8,} | "
              f"Rp{int(row[4]):<7,} | Rp{int(row[5]):<9,} | {row[8]}")
        total_pendapatan += int(row[5])

    print("-" * 100)
    print(f"Total pembayaran masuk: Rp{total_pendapatan:,}")
    workbook.close()


# Menu Pembayaran
def menu_pembayaran():
    while True:
        print("\n--- Menu Pembayaran ---")
        print("1. Proses Pembayaran")
        print("2. Tampil Pembayaran")
        print("3. Kembali ke Menu Utama")
        sub_pilihan = input("Pilih menu: ").strip()

        if sub_pilihan == '1':
            proses_pembayaran()
        elif sub_pilihan == '2':
            tampil_pembayaran()
        elif sub_pilihan == '3':
            break
        else:
            print("Pilihan tidak valid, silakan masukkan angka 1-3.")