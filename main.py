from menu_lapangan import menu_lapangan
from menu_pemesanan import menu_pemesanan
from menu_pembayaran import menu_pembayaran
from menu_penyewaan import menu_penyewaan
from menu_laporan import menu_laporan

def menu_utama():
    while True:
        print("\n================================")
        print(" SISTEM PENGELOLAAN LAPANGAN")
        print("================================")
        print("1. Lapangan")
        print("2. Jadwal Pemesanan Lapangan")
        print("3. Pembayaran")
        print("4. Penyewaan Alat")
        print("5. Laporan Pendapatan")
        print("6. Keluar")

        pilihan = input("Pilih menu: ")

        if pilihan == "1":
            menu_lapangan()
        elif pilihan == "2":
            menu_pemesanan()
        elif pilihan == "3":
            menu_pembayaran()
        elif pilihan == "4":
            menu_penyewaan()
        elif pilihan == "5":
            menu_laporan()
        elif pilihan == "6":
            print("Terima kasih.")
            break
        else:
            print("Pilihan tidak valid.")


if __name__ == "__main__":
    menu_utama()

#fiqri sayang bagja