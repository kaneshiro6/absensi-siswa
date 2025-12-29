from openpyxl import Workbook, load_workbook  
import os

def input_absensi():
    print("\n=== INPUT ABSENSI ===")
    tanggal = input("Masukkan tanggal absensi (DD/MM/YYYY): ")
    jumlah_siswa = int(input("Masukkan jumlah siswa: "))

    rekap = []

    for i in range(1, jumlah_siswa + 1):
        nama = input(f"\nMasukkan nama siswa ke-{i}: ")
        jam_masuk = int(input("Masukkan jam masuk (0–23): "))

        if jam_masuk <= 8:
            status = "Hadir Tepat Waktu"
        elif 8 < jam_masuk <= 12:
            status = "Terlambat"
        else:
            status = "Alpa"

        rekap.append([nama, jam_masuk, status])

    return tanggal, rekap


def tampilkan_rekap(tanggal, rekap):
    print(f"\n=== REKAP ABSENSI TANGGAL {tanggal} ===")
    for data in rekap:
        print(f"Nama: {data[0]}, Jam Masuk: {data[1]}, Status: {data[2]}")

    print("\n--- Statistik Kehadiran ---")
    tepat = sum(1 for d in rekap if d[2] == "Hadir Tepat Waktu")
    terlambat = sum(1 for d in rekap if d[2] == "Terlambat")
    alpa = sum(1 for d in rekap if d[2] == "Alpa")

    print(f"Tepat Waktu : {tepat} orang")
    print(f"Terlambat   : {terlambat} orang")
    print(f"Alpa        : {alpa} orang")


def cari_siswa(rekap):
    print("\n=== PENCARIAN DATA SISWA ===")
    nama_cari = input("Masukkan nama siswa yang ingin dicari: ")

    ditemukan = False
    for data in rekap:
        if data[0].lower() == nama_cari.lower():
            print(f"\nData ditemukan:")
            print(f"Nama: {data[0]}, Jam Masuk: {data[1]}, Status: {data[2]}")
            ditemukan = True
    
    if not ditemukan:
        print("Data siswa tidak ditemukan.")


def export_excel(tanggal, rekap):
    file = "absensi.xlsx"

    # Jika file belum ada, buat workbook baru
    if not os.path.exists(file):
        wb = Workbook()
        ws = wb.active
        ws.title = "Absensi"

        # Header Excel
        ws.append(["Tanggal", "Nama", "Jam Masuk", "Status"])
        wb.save(file)

    # Load file jika sudah ada
    wb = load_workbook(file)
    ws = wb.active

    # Masukkan data
    for data in rekap:
        ws.append([tanggal, data[0], data[1], data[2]])

    wb.save(file)
    print("\nData berhasil diexport ke file absensi.xlsx!")


# ===================== PROGRAM UTAMA =====================

tanggal = ""
rekap = []

while True:
    print("\n=== MENU SISTEM ABSENSI ===")
    print("1. Input absensi")
    print("2. Tampilkan rekap absensi")
    print("3. Cari siswa")
    print("4. Export ke Excel")
    print("5. Keluar")

    pilihan = input("Pilih menu (1/2/3/4/5): ")

    if pilihan == "1":
        tanggal, rekap = input_absensi()

    elif pilihan == "2":
        if rekap:
            tampilkan_rekap(tanggal, rekap)
        else:
            print("Data absensi belum ada!")

    elif pilihan == "3":
        if rekap:
            cari_siswa(rekap)
        else:
            print("Tidak ada data untuk dicari!")

    elif pilihan == "4":
        if rekap:
            export_excel(tanggal, rekap)
        else:
            print("Tidak ada data untuk diexport!")

    elif pilihan == "5":
        print("Program selesai.")
        break

    else:
        print("Pilihan tidak valid, coba lagi!")