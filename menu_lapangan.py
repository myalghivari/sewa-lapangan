import openpyxl
import os

FILE_NAME = "data_lapangan.xlsx"

#bagja gemoy
# Fungsi untuk membuat sheet jika belum ada
def create_sheet_if_not_exists(workbook, sheet_name, header=None):
    if sheet_name not in workbook.sheetnames:
        sheet = workbook.create_sheet(sheet_name)
        if header:
            sheet.append(header)
    return workbook[sheet_name]


# Fungsi untuk menambah lapangan
def tambah_lapangan():
    id_lapangan = input("Masukkan ID lapangan: ")
    nama_lapangan = input("Masukkan nama lapangan: ")
    jenis_olahraga = input("Masukkan jenis olahraga: ")
    harga = input("Masukkan harga per jam: ")

    try:
        harga = float(harga)
    except ValueError:
        print("Harga harus berupa angka.")
        return

    if not os.path.exists(FILE_NAME):
        workbook = openpyxl.Workbook()
        workbook.remove(workbook.active)
    else:
        workbook = openpyxl.load_workbook(FILE_NAME)

    sheet = create_sheet_if_not_exists(
        workbook,
        "Lapangan",
        ["ID Lapangan", "Nama Lapangan", "Jenis Olahraga", "Harga Per Jam", "Status"]
    )

    # Memeriksa ID lapangan agar tidak duplikat
    for row in sheet.iter_rows(min_row=2):
        if row[0].value == id_lapangan:
            workbook.close()
            print("ID lapangan sudah digunakan.")
            return

    sheet.append([
        id_lapangan,
        nama_lapangan,
        jenis_olahraga,
        harga,
        "Tersedia"
    ])

    workbook.save(FILE_NAME)
    workbook.close()

    print("Lapangan berhasil ditambahkan.")


# Fungsi untuk menampilkan lapangan
def tampil_lapangan():
    if not os.path.exists(FILE_NAME):
        print("File data lapangan tidak ditemukan.")
        return

    workbook = openpyxl.load_workbook(FILE_NAME)

    if "Lapangan" not in workbook.sheetnames:
        print("Sheet Lapangan belum ada.")
        workbook.close()
        return

    sheet = workbook["Lapangan"]

    if sheet.max_row == 1:
        print("Belum ada data lapangan.")
        workbook.close()
        return

    print("\nDAFTAR LAPANGAN")
    for row in sheet.iter_rows(min_row=2, values_only=True):
        print(row)

    workbook.close()


# Fungsi untuk mengedit lapangan
def edit_lapangan():
    id_lapangan = input("Masukkan ID lapangan yang ingin diedit: ")

    if not os.path.exists(FILE_NAME):
        print("File data lapangan tidak ditemukan.")
        return

    workbook = openpyxl.load_workbook(FILE_NAME)

    if "Lapangan" not in workbook.sheetnames:
        print("Sheet Lapangan belum ada.")
        workbook.close()
        return

    sheet = workbook["Lapangan"]

    for row in sheet.iter_rows(min_row=2):
        if row[0].value == id_lapangan:
            print("Kosongkan input jika tidak ingin mengubah data.")

            nama = input("Nama lapangan baru: ")
            jenis = input("Jenis olahraga baru: ")
            harga = input("Harga per jam baru: ")
            status = input("Status baru (Tersedia/Tidak Tersedia): ")

            if nama:
                row[1].value = nama

            if jenis:
                row[2].value = jenis

            if harga:
                try:
                    row[3].value = float(harga)
                except ValueError:
                    print("Harga tidak valid, data lama dipertahankan.")

            if status:
                row[4].value = status

            workbook.save(FILE_NAME)
            workbook.close()

            print("Data lapangan berhasil diedit.")
            return

    workbook.close()
    print("Lapangan tidak ditemukan.")


# Fungsi untuk menghapus lapangan
def hapus_lapangan():
    id_lapangan = input("Masukkan ID lapangan yang ingin dihapus: ")

    if not os.path.exists(FILE_NAME):
        print("File data lapangan tidak ditemukan.")
        return

    workbook = openpyxl.load_workbook(FILE_NAME)

    if "Lapangan" not in workbook.sheetnames:
        print("Sheet Lapangan belum ada.")
        workbook.close()
        return

    sheet = workbook["Lapangan"]

    for row in sheet.iter_rows(min_row=2):
        if row[0].value == id_lapangan:
            sheet.delete_rows(row[0].row)
            workbook.save(FILE_NAME)
            workbook.close()

            print("Lapangan berhasil dihapus.")
            return

    workbook.close()
    print("Lapangan tidak ditemukan.")


# Fungsi menu lapangan
def menu_lapangan():
    while True:
        print("\n===== MENU LAPANGAN =====")
        print("1. Tambah Data Lapangan")
        print("2. Tampil Data Lapangan")
        print("3. Edit Data Lapangan")
        print("4. Hapus Data Lapangan")
        print("5. Kembali ke Menu Utama")

        pilihan = input("Pilih menu: ")

        if pilihan == "1":
            tambah_lapangan()
        elif pilihan == "2":
            tampil_lapangan()
        elif pilihan == "3":
            edit_lapangan()
        elif pilihan == "4":
            hapus_lapangan()
        elif pilihan == "5":
            break
        else:
            print("Pilihan tidak valid.")
