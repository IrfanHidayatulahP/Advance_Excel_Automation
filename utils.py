import os
from copy import copy
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

FILE_PATH = "nilai_mahasiswa.xlsx"


def clear_screen():
    os.system('cls' if os.name == 'nt' else 'clear')


# ============================================================
# HEADER & MIGRASI
# ============================================================
def buat_header(sheet):
    headers = ["No", "Nama", "Tugas", "UTS", "UAS", "Nilai Akhir", "Status"]
    for col_idx, text in enumerate(headers, start=1):
        sheet.cell(row=1, column=col_idx, value=text)

    header_font = Font(name='Times New Roman', size=12, bold=True, color='0000FF')
    header_fill = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')
    align_center = Alignment(horizontal='center', vertical='center')
    thin = Side(style='thin', color='000000')
    border_thin = Border(left=thin, right=thin, top=thin, bottom=thin)

    for cell in sheet[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = align_center
        cell.border = border_thin

    sheet.column_dimensions['A'].width = 5
    sheet.column_dimensions['B'].width = 20
    sheet.column_dimensions['G'].width = 10  # Status
    sheet.row_dimensions[1].height = 25


def pastikan_status_column(sheet):
    if sheet.cell(row=1, column=7).value == "Status":
        return

    # Tambah header Status dengan style yang sama seperti header lain
    header = sheet.cell(row=1, column=7, value="Status")
    ref = sheet.cell(row=1, column=6)  # referensi: header Nilai Akhir
    header.font = copy(ref.font)
    header.fill = copy(ref.fill)
    header.alignment = copy(ref.alignment)
    header.border = copy(ref.border)

    # Isi Status untuk data lama
    last = baris_data_terakhir(sheet)
    for row_idx in range(2, last + 1):
        nilai = sheet.cell(row=row_idx, column=6).value
        if isinstance(nilai, (int, float)):
            sheet.cell(row=row_idx, column=7,
                       value="LULUS" if nilai >= 75 else "REMIDI")


# ============================================================
# DETEKSI BATAS DATA & RINGKASAN
# ============================================================
def baris_data_terakhir(sheet):
    last = 1
    for row_idx in range(2, sheet.max_row + 1):
        val = sheet.cell(row=row_idx, column=1).value
        if isinstance(val, (int, float)):
            last = row_idx
        else:
            break
    return last


def hapus_ringkasan(sheet):
    """Menghapus baris ringkasan jika ada (semua baris setelah 1 baris kosong setelah data)."""
    last = baris_data_terakhir(sheet)
    if sheet.max_row > last + 1:
        amount = sheet.max_row - last - 1
        sheet.delete_rows(last + 2, amount)


def tulis_ringkasan(sheet):
    """Menulis ringkasan statistik di bawah data (mulai 1 baris kosong setelah data)."""
    last = baris_data_terakhir(sheet)
    if last < 2:
        return

    # Kumpulkan semua Nilai Akhir
    nilai_list = []
    for r in range(2, last + 1):
        val = sheet.cell(row=r, column=6).value
        if isinstance(val, (int, float)):
            nilai_list.append(val)
    if not nilai_list:
        return

    rata = sum(nilai_list) / len(nilai_list)
    tertinggi = max(nilai_list)
    lulus = sum(1 for n in nilai_list if n >= 75)

    start = last + 2
    items = [
        ("Rata-rata Nilai Akhir", rata, '0.00'),
        ("Nilai Tertinggi", tertinggi, '0.00'),
        ("Jumlah Mahasiswa Lulus", lulus, '0'),
    ]
    for i, (label, val, fmt) in enumerate(items):
        row_idx = start + i
        lbl = sheet.cell(row=row_idx, column=2, value=label)
        lbl.font = Font(bold=True)
        val_cell = sheet.cell(row=row_idx, column=6, value=val)
        val_cell.number_format = fmt