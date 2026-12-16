import openpyxl
from pathlib import Path
from copy import copy

from utils import (FILE_PATH, buat_header, baris_data_terakhir,
                   pastikan_status_column, hapus_ringkasan, tulis_ringkasan)


# ============================================================
# CREATE
# ============================================================
def create_data():
    file_existed = Path(FILE_PATH).exists()
    if file_existed:
        wb = openpyxl.load_workbook(FILE_PATH)
        sheet = wb.active
        pastikan_status_column(sheet)
        hapus_ringkasan(sheet)
    else:
        wb = openpyxl.Workbook()
        sheet = wb.active
        sheet.title = "Nilai Mahasiswa"
        buat_header(sheet)

    print("\n=== INPUT DATA MAHASISWA ===")
    print("Ketik 'selesai' pada Nama untuk berhenti.\n")
    count = 0

    while True:
        nama = input("Nama mahasiswa: ").strip()
        if nama.lower() == "selesai":
            break
        if nama == "":
            print("[!] Nama tidak boleh kosong.\n")
            continue

        try:
            tugas = float(input("  Nilai Tugas (0-100): "))
            uts   = float(input("  Nilai UTS   (0-100): "))
            uas   = float(input("  Nilai UAS   (0-100): "))
        except ValueError:
            print("[!] Input harus berupa angka.\n")
            continue

        if not (0 <= tugas <= 100 and 0 <= uts <= 100 and 0 <= uas <= 100):
            print("[!] Nilai harus di antara 0-100.\n")
            continue

        nilai_akhir = (tugas * 0.3) + (uts * 0.3) + (uas * 0.4)
        status = "LULUS" if nilai_akhir >= 75 else "REMIDI"

        next_row = baris_data_terakhir(sheet) + 1
        no = next_row - 1
        sheet.cell(row=next_row, column=1, value=no)
        sheet.cell(row=next_row, column=2, value=nama)
        sheet.cell(row=next_row, column=3, value=tugas)
        sheet.cell(row=next_row, column=4, value=uts)
        sheet.cell(row=next_row, column=5, value=uas)
        sheet.cell(row=next_row, column=6, value=nilai_akhir).number_format = '0.00'
        sheet.cell(row=next_row, column=7, value=status)

        count += 1
        print(f"  -> {nama} ditambahkan (Akhir: {nilai_akhir:.2f}, Status: {status}).\n")

    if not file_existed or count > 0:
        tulis_ringkasan(sheet)
        wb.save(FILE_PATH)
        if count > 0:
            print(f"[OK] {count} data disimpan ke '{FILE_PATH}'.\n")
        else:
            print("[OK] File dibuat (belum ada data).\n")
    else:
        print("[i] Tidak ada data baru. File tidak berubah.\n")


# ============================================================
# READ
# ============================================================
def baca_data():
    if not Path(FILE_PATH).exists():
        print("[!] File belum ada.\n")
        return

    wb = openpyxl.load_workbook(FILE_PATH, data_only=True)
    sheet = wb.active

    last = baris_data_terakhir(sheet)
    if last < 2:
        print("[i] Belum ada data mahasiswa.\n")
        return

    # Header dari file (7 kolom, termasuk Status)
    headers = [sheet.cell(row=1, column=c).value
               for c in range(1, sheet.max_column + 1)]

    # Kumpulkan baris data (hanya sampai baris data terakhir)
    rows = []
    for row_idx in range(2, last + 1):
        row = []
        for col_idx in range(1, sheet.max_column + 1):
            val = sheet.cell(row=row_idx, column=col_idx).value
            if val is None:
                row.append("-")
            elif isinstance(val, float):
                row.append(f"{val:.2f}")
            else:
                row.append(str(val))
        rows.append(row)

    # Hitung lebar kolom
    col_widths = []
    for i, h in enumerate(headers):
        max_len = len(str(h))
        for row in rows:
            max_len = max(max_len, len(row[i]))
        col_widths.append(max_len + 2)

    separator = "+" + "+".join("-" * w for w in col_widths) + "+"

    print("\n" + separator)
    print("|" + "|".join(str(h).center(w)
                        for h, w in zip(headers, col_widths)) + "|")
    print(separator)
    for row in rows:
        print("|" + "|".join(v.center(w)
                            for v, w in zip(row, col_widths)) + "|")
    print(separator)

    # Ringkasan di terminal (dihitung ulang oleh Python — selalu segar)
    nilai_list = [float(r[5]) for r in rows if r[5] != "-"]
    if nilai_list:
        rata = sum(nilai_list) / len(nilai_list)
        lulus = sum(1 for n in nilai_list if n >= 75)
        remidi = len(nilai_list) - lulus
        print(f"\nTotal Mahasiswa  : {len(rows)}")
        print(f"Rata-rata Akhir  : {rata:.2f}")
        print(f"Tertinggi        : {max(nilai_list):.2f}")
        print(f"Terendah         : {min(nilai_list):.2f}")
        print(f"LULUS  (>=75)    : {lulus}")
        print(f"REMIDI (<75)     : {remidi}")
        print("\n[i] Ringkasan lengkap juga tersimpan di file Excel bagian bawah.\n")


# ============================================================
# UPDATE
# ============================================================
def update_data():
    if not Path(FILE_PATH).exists():
        print("[!] File belum ada.\n")
        return

    wb = openpyxl.load_workbook(FILE_PATH)
    sheet = wb.active
    pastikan_status_column(sheet)
    hapus_ringkasan(sheet)

    last = baris_data_terakhir(sheet)
    if last < 2:
        print("[i] Belum ada data untuk diubah.\n")
        return

    print("\n=== DAFTAR MAHASISWA ===")
    for row_idx in range(2, last + 1):
        no = sheet.cell(row=row_idx, column=1).value
        nama = sheet.cell(row=row_idx, column=2).value
        print(f"  {no}. {nama}")

    try:
        target_no = int(input("\nMasukkan No. mahasiswa yang ingin diubah (0 = batal): "))
    except ValueError:
        print("[!] Input harus angka.\n")
        return

    if target_no == 0:
        print("[i] Update dibatalkan.\n")
        return

    target_row = None
    for row_idx in range(2, last + 1):
        if sheet.cell(row=row_idx, column=1).value == target_no:
            target_row = row_idx
            break

    if target_row is None:
        print(f"[!] Mahasiswa dengan No. {target_no} tidak ditemukan.\n")
        return

    nama_lama = sheet.cell(row=target_row, column=2).value
    tugas_lama = sheet.cell(row=target_row, column=3).value
    uts_lama = sheet.cell(row=target_row, column=4).value
    uas_lama = sheet.cell(row=target_row, column=5).value
    akhir_lama = sheet.cell(row=target_row, column=6).value

    print(f"\nData saat ini:")
    print(f"  Nama          : {nama_lama}")
    print(f"  Tugas/UTS/UAS : {tugas_lama} / {uts_lama} / {uas_lama}")
    print(f"  Nilai Akhir   : {akhir_lama:.2f}")
    print("\nTekan ENTER saja jika tidak ingin mengubah field tersebut.\n")

    try:
        new_tugas = input(f"  Nilai Tugas baru [{tugas_lama}]: ").strip()
        new_tugas = float(new_tugas) if new_tugas else tugas_lama

        new_uts = input(f"  Nilai UTS baru   [{uts_lama}]: ").strip()
        new_uts = float(new_uts) if new_uts else uts_lama

        new_uas = input(f"  Nilai UAS baru   [{uas_lama}]: ").strip()
        new_uas = float(new_uas) if new_uas else uas_lama
    except ValueError:
        print("[!] Input harus angka. Update dibatalkan.\n")
        return

    for label, val in [("Tugas", new_tugas), ("UTS", new_uts), ("UAS", new_uas)]:
        if not (0 <= val <= 100):
            print(f"[!] Nilai {label} harus 0-100. Update dibatalkan.\n")
            return

    new_akhir = (new_tugas * 0.3) + (new_uts * 0.3) + (new_uas * 0.4)
    new_status = "LULUS" if new_akhir >= 75 else "REMIDI"

    print(f"\nRingkasan perubahan untuk '{nama_lama}':")
    print(f"  Tugas  : {tugas_lama} -> {new_tugas}")
    print(f"  UTS    : {uts_lama} -> {new_uts}")
    print(f"  UAS    : {uas_lama} -> {new_uas}")
    print(f"  Akhir  : {akhir_lama:.2f} -> {new_akhir:.2f}")
    print(f"  Status : {new_status}")

    konfirmasi = input("\nSimpan perubahan? (y/n): ").strip().lower()
    if konfirmasi != "y":
        print("[i] Perubahan tidak disimpan.\n")
        return

    sheet.cell(row=target_row, column=3, value=new_tugas)
    sheet.cell(row=target_row, column=4, value=new_uts)
    sheet.cell(row=target_row, column=5, value=new_uas)
    sheet.cell(row=target_row, column=6, value=new_akhir).number_format = '0.00'
    sheet.cell(row=target_row, column=7, value=new_status)

    tulis_ringkasan(sheet)
    wb.save(FILE_PATH)
    print(f"[OK] Data '{nama_lama}' berhasil diperbarui.\n")


# ============================================================
# DELETE
# ============================================================
def delete_data():
    if not Path(FILE_PATH).exists():
        print("[!] File belum ada.\n")
        return

    wb = openpyxl.load_workbook(FILE_PATH)
    sheet = wb.active
    pastikan_status_column(sheet)
    hapus_ringkasan(sheet)

    last = baris_data_terakhir(sheet)
    if last < 2:
        print("[i] Belum ada data untuk dihapus.\n")
        return

    print("\n=== DAFTAR MAHASISWA ===")
    for row_idx in range(2, last + 1):
        no = sheet.cell(row=row_idx, column=1).value
        nama = sheet.cell(row=row_idx, column=2).value
        print(f"  {no}. {nama}")

    try:
        target_no = int(input("\nMasukkan No. yang ingin dihapus (0 = batal): "))
    except ValueError:
        print("[!] Input harus angka.\n")
        return

    if target_no == 0:
        print("[i] Dibatalkan.\n")
        return

    target_row = None
    for row_idx in range(2, last + 1):
        if sheet.cell(row=row_idx, column=1).value == target_no:
            target_row = row_idx
            break

    if target_row is None:
        print(f"[!] No. {target_no} tidak ditemukan.\n")
        return

    nama = sheet.cell(row=target_row, column=2).value
    konfirmasi = input(f"Yakin hapus '{nama}'? (y/n): ").strip().lower()
    if konfirmasi != "y":
        print("[i] Dibatalkan.\n")
        return

    # Geser baris di bawah target ke atas (hanya di area data)
    for r in range(target_row, last):
        for c in range(1, sheet.max_column + 1):
            source = sheet.cell(row=r + 1, column=c)
            target = sheet.cell(row=r, column=c)
            target.value = source.value
            target.font = copy(source.font)
            target.fill = copy(source.fill)
            target.border = copy(source.border)
            target.alignment = copy(source.alignment)
            target.number_format = source.number_format

    # Hapus baris terakhir di area data
    sheet.delete_rows(last)

    # Renumber kolom A
    for idx, r in enumerate(range(2, last), start=1):
        sheet.cell(row=r, column=1, value=idx)

    tulis_ringkasan(sheet)
    wb.save(FILE_PATH)
    print(f"[OK] '{nama}' berhasil dihapus.\n")