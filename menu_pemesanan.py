import openpyxl
import os
from datetime import datetime, timedelta

FILE_NAME = 'data_lapangan.xlsx'

HEADER_PEMESANAN = [
    'Kode Booking', 'Nama Penyewa', 'No HP', 'Kode Lapangan',
    'Tanggal Main', 'Jam Mulai', 'Durasi (Jam)', 'Biaya Lapangan', 'Status Bayar'
]

def create_sheet_if_not_exists(workbook, sheet_name, header=None):
    """Buat sheet baru jika belum ada dan tambahkan header jika diperlukan."""
    if sheet_name not in workbook.sheetnames:
        sheet = workbook.create_sheet(sheet_name)
        if header:
            sheet.append(header)
    return workbook[sheet_name]

def cek_bentrok_jadwal(pemesanan_sheet, kode_lapangan, tanggal_main, jam_mulai, durasi, exclude_kode_booking=None):
    """Mengecek apakah jadwal yang dipilih bertabrakan dengan pemesanan lain pada lapangan yang sama."""
    mulai_baru = datetime.strptime(f"{tanggal_main} {jam_mulai}", "%Y-%m-%d %H:%M")
    selesai_baru = mulai_baru + timedelta(hours=durasi)

    for row in pemesanan_sheet.iter_rows(min_row=2):
        if row[0].value is None:
            continue
        if exclude_kode_booking and str(row[0].value) == exclude_kode_booking:
            continue

        if str(row[3].value) == kode_lapangan:
            row_tgl = row[4].value.strftime('%Y-%m-%d') if isinstance(row[4].value, datetime) else str(row[4].value)
            row_jam = row[5].value.strftime('%H:%M') if hasattr(row[5].value, 'strftime') else str(row[5].value)[:5]
            row_durasi = int(row[6].value)

            mulai_lama = datetime.strptime(f"{row_tgl} {row_jam}", "%Y-%m-%d %H:%M")
            selesai_lama = mulai_lama + timedelta(hours=row_durasi)

            # Cek irisan waktu
            if mulai_baru < selesai_lama and selesai_baru > mulai_lama:
                return True
    return False

# 1. Fungsi Tambah Pemesanan
def tambah_pemesanan():
    if not os.path.exists(FILE_NAME):
        print("File data lapangan belum ada. Tambahkan data lapangan terlebih dahulu.")
        return

    workbook = openpyxl.load_workbook(FILE_NAME)
    if 'Lapangan' not in workbook.sheetnames:
        print("Sheet Lapangan belum ada. Tambahkan data lapangan terlebih dahulu.")
        workbook.close()
        return

    lapangan_sheet = workbook['Lapangan']
    pemesanan_sheet = create_sheet_if_not_exists(workbook, 'Pemesanan', HEADER_PEMESANAN)

    kode_booking = input("Masukkan kode booking (contoh: BK001): ").strip().upper()
    if not kode_booking:
        print("Kode booking tidak boleh kosong.")
        workbook.close()
        return

    # Cek duplikasi kode booking
    for row in pemesanan_sheet.iter_rows(min_row=2):
        if row[0].value is not None and str(row[0].value) == kode_booking:
            print("Kode booking sudah terdaftar. Gunakan kode lain.")
            workbook.close()
            return

    nama_penyewa = input("Masukkan nama penyewa: ").strip()
    no_hp = input("Masukkan nomor HP penyewa: ").strip()
    kode_lapangan = input("Masukkan kode lapangan (contoh: F01001): ").strip().upper()

    # Validasi kode lapangan & ambil tarif/jam (indeks 3) serta status (indeks 4)
    tarif_per_jam = None
    for row in lapangan_sheet.iter_rows(min_row=2):
        if row[0].value is not None and str(row[0].value) == kode_lapangan:
            if str(row[4].value) != "Tersedia":
                print("Lapangan sedang tidak tersedia untuk dipesan.")
                workbook.close()
                return
            tarif_per_jam = int(float(row[3].value))
            break

    if tarif_per_jam is None:
        print("Kode lapangan tidak ditemukan.")
        workbook.close()
        return

    tanggal_main = input("Masukkan tanggal main (YYYY-MM-DD, contoh: 2026-11-30): ").strip()
    jam_mulai = input("Masukkan jam mulai (HH:MM, contoh: 19:00): ").strip()
    durasi_input = input("Masukkan durasi sewa (jam): ").strip()

    try:
        datetime.strptime(tanggal_main, "%Y-%m-%d")
        datetime.strptime(jam_mulai, "%H:%M")
        durasi = int(durasi_input)
        if durasi <= 0:
            raise ValueError
    except ValueError:
        print("Format tanggal, jam, atau durasi tidak valid.")
        workbook.close()
        return

    if cek_bentrok_jadwal(pemesanan_sheet, kode_lapangan, tanggal_main, jam_mulai, durasi):
        print("Jadwal bentrok! Lapangan sudah dipesan pada tanggal dan jam tersebut.")
        workbook.close()
        return

    biaya_lapangan = tarif_per_jam * durasi
    pemesanan_sheet.append([
        kode_booking, nama_penyewa, no_hp, kode_lapangan,
        tanggal_main, jam_mulai, durasi, biaya_lapangan, 'Belum Lunas'
    ])

    workbook.save(FILE_NAME)
    print(f"Pemesanan berhasil ditambahkan. Total biaya lapangan: Rp{biaya_lapangan:,}")

# 2. Fungsi Tampil Pemesanan
def tampil_pemesanan():
    if not os.path.exists(FILE_NAME):
        print("File data lapangan tidak ditemukan.")
        return

    workbook = openpyxl.load_workbook(FILE_NAME)
    if 'Pemesanan' not in workbook.sheetnames:
        print("Sheet Pemesanan belum ada.")
        workbook.close()
        return

    sheet = workbook['Pemesanan']
    if sheet.max_row <= 1:
        print("Belum ada data pemesanan.")
        workbook.close()
        return

    print("\nDaftar Jadwal Pemesanan Lapangan:")
    print("-" * 95)
    print(f"{'Kode':<8} | {'Penyewa':<16} | {'Lapangan':<9} | {'Tanggal':<11} | {'Jam':<6} | {'Durasi':<7} | {'Biaya':<11} | {'Status'}")
    print("-" * 95)
    for row in sheet.iter_rows(min_row=2, values_only=True):
        if row[0] is None:
            continue
        tgl = row[4].strftime('%Y-%m-%d') if isinstance(row[4], datetime) else str(row[4])
        jam = row[5].strftime('%H:%M') if hasattr(row[5], 'strftime') else str(row[5])[:5]
        print(f"{str(row[0]):<8} | {str(row[1]):<16} | {str(row[3]):<9} | {tgl:<11} | {jam:<6} | {str(row[6]) + ' jam':<7} | Rp{int(row[7]):<9,} | {row[8]}")
    print("-" * 95)
    workbook.close()

# 3. Fungsi Edit Pemesanan
def edit_pemesanan():
    if not os.path.exists(FILE_NAME):
        print("File data lapangan tidak ditemukan.")
        return

    kode_booking = input("Masukkan kode booking yang ingin diedit: ").strip().upper()
    workbook = openpyxl.load_workbook(FILE_NAME)

    if 'Pemesanan' not in workbook.sheetnames or 'Lapangan' not in workbook.sheetnames:
        print("Data pemesanan atau lapangan belum tersedia.")
        workbook.close()
        return

    pemesanan_sheet = workbook['Pemesanan']
    lapangan_sheet = workbook['Lapangan']

    for row in pemesanan_sheet.iter_rows(min_row=2):
        if row[0].value is not None and str(row[0].value) == kode_booking:
            if str(row[8].value) == "Lunas":
                print("Pemesanan sudah lunas dan tidak dapat diubah.")
                workbook.close()
                return

            kode_lapangan = str(row[3].value)
            tarif_per_jam = 0
            for lap_row in lapangan_sheet.iter_rows(min_row=2):
                if lap_row[0].value is not None and str(lap_row[0].value) == kode_lapangan:
                    tarif_per_jam = int(float(lap_row[3].value))
                    break

            tanggal_baru = input("Masukkan tanggal main baru (YYYY-MM-DD): ").strip()
            jam_baru = input("Masukkan jam mulai baru (HH:MM): ").strip()
            durasi_input = input("Masukkan durasi sewa baru (jam): ").strip()

            try:
                datetime.strptime(tanggal_baru, "%Y-%m-%d")
                datetime.strptime(jam_baru, "%H:%M")
                durasi_baru = int(durasi_input)
                if durasi_baru <= 0:
                    raise ValueError
            except ValueError:
                print("Format tanggal, jam, atau durasi baru tidak valid.")
                workbook.close()
                return

            if cek_bentrok_jadwal(pemesanan_sheet, kode_lapangan, tanggal_baru, jam_baru, durasi_baru, exclude_kode_booking=kode_booking):
                print("Jadwal baru bentrok dengan pemesanan lain.")
                workbook.close()
                return

            row[4].value = tanggal_baru
            row[5].value = jam_baru
            row[6].value = durasi_baru
            row[7].value = tarif_per_jam * durasi_baru

            workbook.save(FILE_NAME)
            print(f"Pemesanan berhasil diperbarui. Biaya baru: Rp{row[7].value:,}")
            return

    print("Kode booking tidak ditemukan.")
    workbook.close()

# 4. Fungsi Hapus Pemesanan
def hapus_pemesanan():
    if not os.path.exists(FILE_NAME):
        print("File data lapangan tidak ditemukan.")
        return

    kode_booking = input("Masukkan kode booking yang ingin dihapus: ").strip().upper()
    workbook = openpyxl.load_workbook(FILE_NAME)

    if 'Pemesanan' not in workbook.sheetnames:
        print("Sheet Pemesanan belum ada.")
        workbook.close()
        return

    sheet = workbook['Pemesanan']
    rows_to_delete = []

    for row_index, row in enumerate(sheet.iter_rows(min_row=2), start=2):
        if row[0].value is not None and str(row[0].value) == kode_booking:
            rows_to_delete.append(row_index)

    if rows_to_delete:
        for row_index in sorted(rows_to_delete, reverse=True):
            sheet.delete_rows(row_index)
        workbook.save(FILE_NAME)
        print("Data pemesanan berhasil dihapus.")
    else:
        print("Kode booking tidak ditemukan.")
        workbook.close()

# Menu Utama Pemesanan
def menu_pemesanan():
    while True:
        print("\n--- Menu Jadwal Pemesanan Lapangan ---")
        print("1. Tambah Pemesanan")
        print("2. Tampil Pemesanan")
        print("3. Edit Pemesanan")
        print("4. Hapus Pemesanan")
        print("5. Kembali ke Menu Utama")
        sub_pilihan = input("Pilih menu: ").strip()

        if sub_pilihan == '1':
            tambah_pemesanan()
        elif sub_pilihan == '2':
            tampil_pemesanan()
        elif sub_pilihan == '3':
            edit_pemesanan()
        elif sub_pilihan == '4':
            hapus_pemesanan()
        elif sub_pilihan == '5':
            break
        else:
            print("Pilihan tidak valid, silakan masukkan angka 1-5.")