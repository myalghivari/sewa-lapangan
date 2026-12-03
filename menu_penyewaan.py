import openpyxl
import os

FILE_NAME = 'data_lapangan.xlsx'

HEADER_PENYEWAAN = [
    'ID Sewa', 'Kode Booking', 'Nama Alat', 'Jumlah',
    'Harga Satuan', 'Total Biaya Alat'
]

# Daftar alat yang bisa disewa beserta harga sewa per unit (silakan ubah sesuai kebutuhan)
DAFTAR_ALAT = {
    '1': ('Bola Futsal', 10000),
    '2': ('Bola Basket', 10000),
    '3': ('Raket Badminton', 15000),
    '4': ('Shuttlecock (1 tabung)', 20000),
    '5': ('Rompi Tim', 5000),
    '6': ('Sepatu Futsal', 20000),
}


def create_sheet_if_not_exists(workbook, sheet_name, header=None):
    """Buat sheet baru jika belum ada dan tambahkan header jika diperlukan."""
    if sheet_name not in workbook.sheetnames:
        sheet = workbook.create_sheet(sheet_name)
        if header:
            sheet.append(header)
    return workbook[sheet_name]


def buat_id_sewa(sheet):
    """Membuat ID sewa otomatis, contoh: SW001, SW002, dst."""
    nomor_terbesar = 0
    for row in sheet.iter_rows(min_row=2, values_only=True):
        if row[0] is not None:
            try:
                nomor_terbesar = max(nomor_terbesar, int(str(row[0])[2:]))
            except ValueError:
                pass
    return f"SW{nomor_terbesar + 1:03d}"


# 1. Fungsi Tambah Penyewaan Alat
def tambah_penyewaan():
    if not os.path.exists(FILE_NAME):
        print("File data lapangan belum ada. Tambahkan data lapangan dan pemesanan terlebih dahulu.")
        return

    workbook = openpyxl.load_workbook(FILE_NAME)
    if 'Pemesanan' not in workbook.sheetnames:
        print("Belum ada data pemesanan. Buat pemesanan lapangan terlebih dahulu.")
        workbook.close()
        return

    pemesanan_sheet = workbook['Pemesanan']
    penyewaan_sheet = create_sheet_if_not_exists(workbook, 'Penyewaan', HEADER_PENYEWAAN)

    kode_booking = input("Masukkan kode booking: ").strip().upper()

    # Validasi kode booking (indeks 0 = kode booking, indeks 8 = status bayar)
    booking_ditemukan = False
    for row in pemesanan_sheet.iter_rows(min_row=2):
        if row[0].value is not None and str(row[0].value) == kode_booking:
            booking_ditemukan = True
            if str(row[8].value) == "Lunas":
                print("Pemesanan ini sudah lunas, penyewaan alat tidak dapat ditambahkan lagi.")
                workbook.close()
                return
            break

    if not booking_ditemukan:
        print("Kode booking tidak ditemukan.")
        workbook.close()
        return

    # Tampilkan daftar alat
    print("\nDaftar Alat yang Dapat Disewa:")
    for nomor, (nama, harga) in DAFTAR_ALAT.items():
        print(f"{nomor}. {nama:<24} Rp{harga:,}")

    pilihan_alat = input("Pilih alat (nomor): ").strip()
    if pilihan_alat not in DAFTAR_ALAT:
        print("Pilihan alat tidak valid.")
        workbook.close()
        return

    nama_alat, harga_satuan = DAFTAR_ALAT[pilihan_alat]

    try:
        jumlah = int(input("Masukkan jumlah alat: ").strip())
        if jumlah <= 0:
            raise ValueError
    except ValueError:
        print("Jumlah harus berupa angka bulat lebih dari 0.")
        workbook.close()
        return

    id_sewa = buat_id_sewa(penyewaan_sheet)
    total_biaya = harga_satuan * jumlah

    penyewaan_sheet.append([
        id_sewa, kode_booking, nama_alat, jumlah, harga_satuan, total_biaya
    ])

    workbook.save(FILE_NAME)
    workbook.close()
    print(f"Penyewaan alat berhasil ditambahkan (ID: {id_sewa}). Total biaya alat: Rp{total_biaya:,}")


# 2. Fungsi Tampil Penyewaan Alat
def tampil_penyewaan():
    if not os.path.exists(FILE_NAME):
        print("File data lapangan tidak ditemukan.")
        return

    workbook = openpyxl.load_workbook(FILE_NAME)
    if 'Penyewaan' not in workbook.sheetnames:
        print("Sheet Penyewaan belum ada.")
        workbook.close()
        return

    sheet = workbook['Penyewaan']
    if sheet.max_row <= 1:
        print("Belum ada data penyewaan alat.")
        workbook.close()
        return

    print("\nDaftar Penyewaan Alat:")
    print("-" * 82)
    print(f"{'ID':<7} | {'Booking':<8} | {'Nama Alat':<24} | {'Jumlah':<6} | {'Harga':<9} | {'Total'}")
    print("-" * 82)

    total_semua = 0
    for row in sheet.iter_rows(min_row=2, values_only=True):
        if row[0] is None:
            continue
        print(f"{str(row[0]):<7} | {str(row[1]):<8} | {str(row[2]):<24} | {str(row[3]):<6} | "
              f"Rp{int(row[4]):<7,} | Rp{int(row[5]):,}")
        total_semua += int(row[5])

    print("-" * 82)
    print(f"Total seluruh biaya penyewaan alat: Rp{total_semua:,}")
    workbook.close()


# Menu Penyewaan Alat
# Catatan: nama fungsi dibuat menu_penyewaan agar sesuai dengan pemanggilan di main.py
def menu_penyewaan():
    while True:
        print("\n--- Menu Penyewaan Alat ---")
        print("1. Tambah Penyewaan")
        print("2. Tampil Penyewaan")
        print("3. Kembali ke Menu Utama")
        sub_pilihan = input("Pilih menu: ").strip()

        if sub_pilihan == '1':
            tambah_penyewaan()
        elif sub_pilihan == '2':
            tampil_penyewaan()
        elif sub_pilihan == '3':
            break
        else:
            print("Pilihan tidak valid, silakan masukkan angka 1-3.")