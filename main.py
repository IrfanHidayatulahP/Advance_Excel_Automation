from utils import clear_screen
from crud import create_data, baca_data, update_data, delete_data


def menu():
    """Menampilkan menu utama dalam loop sampai user memilih keluar."""
    while True:
        clear_screen()
        print("=" * 45)
        print("   APLIKASI NILAI MAHASISWA (CRUD)")
        print("=" * 45)
        print("  1. Tambah Data (Create)")
        print("  2. Lihat Data  (Read)")
        print("  3. Ubah Data   (Update)")
        print("  4. Hapus Data  (Delete)")
        print("  5. Keluar")
        print("=" * 45)

        pilihan = input("Pilih menu [1-5]: ").strip()

        if pilihan == "1":
            clear_screen()
            create_data()
            input("Tekan ENTER untuk kembali ke menu...")
        elif pilihan == "2":
            clear_screen()
            baca_data()
            input("Tekan ENTER untuk kembali ke menu...")
        elif pilihan == "3":
            clear_screen()
            update_data()
            input("Tekan ENTER untuk kembali ke menu...")
        elif pilihan == "4":
            clear_screen()
            delete_data()
            input("Tekan ENTER untuk kembali ke menu...")
        elif pilihan == "5":
            print("\n[i] Terima kasih. Program selesai.\n")
            break
        else:
            print("\n[!] Pilihan tidak valid. Silakan coba lagi.\n")
            input("Tekan ENTER untuk kembali ke menu...")


if __name__ == "__main__":
    menu()