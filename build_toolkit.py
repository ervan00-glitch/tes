"""
Generator Template Excel — Residential Property Appraisal Toolkit
Patuh Standar Penilaian Indonesia (SPI) — MAPPI

Output: Residential_Appraisal_Toolkit.xlsx
"""

from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, NamedStyle
)
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.comments import Comment

# ============================================================
# STYLE DEFINITIONS
# ============================================================
COLOR_HEADER = "1F4E78"      # biru tua
COLOR_SUBHDR = "2E75B6"      # biru sedang
COLOR_INPUT  = "FFF2CC"      # kuning muda (input user)
COLOR_FORMULA= "DDEBF7"      # biru muda (sel formula)
COLOR_RESULT = "C6E0B4"      # hijau (hasil utama)
COLOR_WARN   = "F8CBAD"      # oranye (peringatan)
COLOR_LOOKUP = "E7E6E6"      # abu-abu (master data)

thin = Side(border_style="thin", color="999999")
medium = Side(border_style="medium", color="1F4E78")
border_thin = Border(left=thin, right=thin, top=thin, bottom=thin)
border_box = Border(left=medium, right=medium, top=medium, bottom=medium)

font_title = Font(name="Calibri", size=16, bold=True, color="FFFFFF")
font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
font_subhdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
font_label = Font(name="Calibri", size=10, bold=True)
font_normal = Font(name="Calibri", size=10)
font_result = Font(name="Calibri", size=11, bold=True, color="1F4E78")
font_small = Font(name="Calibri", size=9, italic=True, color="595959")

fill_header = PatternFill("solid", fgColor=COLOR_HEADER)
fill_subhdr = PatternFill("solid", fgColor=COLOR_SUBHDR)
fill_input  = PatternFill("solid", fgColor=COLOR_INPUT)
fill_formula= PatternFill("solid", fgColor=COLOR_FORMULA)
fill_result = PatternFill("solid", fgColor=COLOR_RESULT)
fill_warn   = PatternFill("solid", fgColor=COLOR_WARN)
fill_lookup = PatternFill("solid", fgColor=COLOR_LOOKUP)

align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
align_left = Alignment(horizontal="left", vertical="center", wrap_text=True)
align_right = Alignment(horizontal="right", vertical="center")

FMT_RP = '_-"Rp"* #,##0_-;-"Rp"* #,##0_-;_-"Rp"* "-"_-;_-@_-'
FMT_PCT = '0.00%;-0.00%;"-"'
FMT_NUM = '#,##0.00'
FMT_INT = '#,##0'
FMT_DATE = 'dd/mm/yyyy'


def set_title(ws, row, col_start, col_end, text, height=28):
    ws.merge_cells(start_row=row, start_column=col_start,
                   end_row=row, end_column=col_end)
    c = ws.cell(row=row, column=col_start, value=text)
    c.font = font_title
    c.fill = fill_header
    c.alignment = align_center
    ws.row_dimensions[row].height = height


def set_section(ws, row, col_start, col_end, text):
    ws.merge_cells(start_row=row, start_column=col_start,
                   end_row=row, end_column=col_end)
    c = ws.cell(row=row, column=col_start, value=text)
    c.font = font_header
    c.fill = fill_subhdr
    c.alignment = align_center
    ws.row_dimensions[row].height = 22


def label(ws, row, col, text, *, bold=True):
    c = ws.cell(row=row, column=col, value=text)
    c.font = font_label if bold else font_normal
    c.alignment = align_left
    c.border = border_thin
    return c


def input_cell(ws, row, col, value=None, *, fmt=None, comment=None):
    c = ws.cell(row=row, column=col, value=value)
    c.font = font_normal
    c.fill = fill_input
    c.alignment = align_left
    c.border = border_thin
    if fmt:
        c.number_format = fmt
    if comment:
        c.comment = Comment(comment, "Kiro")
    return c


def formula_cell(ws, row, col, formula, *, fmt=None, bold=False):
    c = ws.cell(row=row, column=col, value=formula)
    c.font = Font(name="Calibri", size=10, bold=bold, color="1F4E78")
    c.fill = fill_formula
    c.alignment = align_left
    c.border = border_thin
    if fmt:
        c.number_format = fmt
    return c


def result_cell(ws, row, col, formula, *, fmt=None):
    c = ws.cell(row=row, column=col, value=formula)
    c.font = font_result
    c.fill = fill_result
    c.alignment = align_right
    c.border = border_box
    if fmt:
        c.number_format = fmt
    return c


def lookup_cell(ws, row, col, value, *, fmt=None, header=False):
    c = ws.cell(row=row, column=col, value=value)
    c.fill = fill_subhdr if header else fill_lookup
    c.font = font_subhdr if header else font_normal
    c.alignment = align_center if header else align_left
    c.border = border_thin
    if fmt:
        c.number_format = fmt
    return c


def add_dv(ws, formula, cell_range):
    dv = DataValidation(type="list", formula1=formula, allow_blank=True)
    dv.add(cell_range)
    ws.add_data_validation(dv)


# ============================================================
# WORKBOOK
# ============================================================
wb = Workbook()
wb.remove(wb.active)


# ============================================================
# SHEET 1 — COVER
# ============================================================
ws = wb.create_sheet("01_COVER")
ws.sheet_view.showGridLines = False
for col, w in zip("ABCDEF", [3, 28, 35, 22, 22, 22]):
    ws.column_dimensions[col].width = w

set_title(ws, 2, 2, 5,
          "RESIDENTIAL PROPERTY APPRAISAL TOOLKIT", height=36)
ws.merge_cells("B3:E3")
c = ws["B3"]
c.value = "Patuh Standar Penilaian Indonesia (SPI) — KPUP & SPI 100-Series"
c.font = Font(name="Calibri", size=11, italic=True, color="FFFFFF")
c.fill = fill_subhdr
c.alignment = align_center
ws.row_dimensions[3].height = 20

set_section(ws, 5, 2, 5, "IDENTITAS PENUGASAN PENILAIAN")
fields_cover = [
    ("Nomor Laporan",            "LAP/KJPP/2026/001"),
    ("Tanggal Laporan",          "13/05/2026"),
    ("Tanggal Penilaian (Cut-off)", "13/05/2026"),
    ("Tanggal Inspeksi",         "10/05/2026"),
    ("Nama Pemberi Tugas (Klien)", "PT. Contoh Sejahtera"),
    ("Tujuan Penilaian",         "Penjaminan Utang (Agunan Bank)"),
    ("Jenis Objek",              "Rumah Tinggal"),
    ("Mata Uang Pelaporan",      "Rupiah (IDR)"),
    ("Penilai (MAPPI / PB)",     "Ir. Budi Santoso, MAPPI (Cert)"),
    ("Reviewer Internal",        "Sdri. Diana Pratiwi, MAPPI (T)"),
    ("KJPP",                     "KJPP Anda & Rekan"),
]
for i, (lab, val) in enumerate(fields_cover):
    r = 6 + i
    label(ws, r, 2, lab)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=5)
    c = input_cell(ws, r, 3, val)
    c.alignment = align_left

set_section(ws, 18, 2, 5, "DASAR NILAI YANG DIGUNAKAN (LIHAT SHEET 09_JENIS_NILAI)")
label(ws, 19, 2, "Basis Nilai Utama")
ws.merge_cells("C19:E19")
c = input_cell(ws, 19, 3, "Nilai Pasar (Market Value)")
add_dv(ws,
       "='09_JENIS_NILAI'!$B$5:$B$11",
       "C19:E19")

label(ws, 20, 2, "Premise of Value")
ws.merge_cells("C20:E20")
c = input_cell(ws, 20, 3, "Highest & Best Use")
add_dv(ws,
       '"Highest & Best Use,Going Concern,Liquidation,Forced Sale"',
       "C20:E20")

set_section(ws, 22, 2, 5, "RINGKASAN NILAI (TERHUBUNG OTOMATIS)")
ringkasan = [
    ("Indikasi Nilai — Pendekatan Pasar (Rp)",
        "='07_REKONSILIASI'!$D$5"),
    ("Indikasi Nilai — Pendekatan Biaya (Rp)",
        "='07_REKONSILIASI'!$D$6"),
    ("NILAI PASAR (Market Value) — Rp",
        "='09_JENIS_NILAI'!$D$5"),
    ("NILAI WAJAR (Fair Value) — Rp",
        "='09_JENIS_NILAI'!$D$6"),
    ("NILAI PENJUALAN PAKSA / LIKUIDASI (Rp)",
        "='09_JENIS_NILAI'!$D$8"),
    ("NILAI ASURANSI (Insurable Value) — Rp",
        "='09_JENIS_NILAI'!$D$10"),
]
for i, (lab, fml) in enumerate(ringkasan):
    r = 23 + i
    label(ws, r, 2, lab)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=5)
    if i in (2, 3, 4, 5):
        result_cell(ws, r, 3, fml, fmt=FMT_RP)
    else:
        formula_cell(ws, r, 3, fml, fmt=FMT_RP)

ws.cell(row=31, column=2,
        value=("Catatan: Seluruh angka pada lembar ini dihitung otomatis dari "
               "sheet teknis. JANGAN mengetik manual di sel hijau/biru muda.")
        ).font = font_small
ws.merge_cells("B31:E31")


# ============================================================
# SHEET 2 — LOOKUP (master tables)
# ============================================================
wsL = wb.create_sheet("08_LOOKUP")
wsL.sheet_view.showGridLines = False
for col, w in zip("ABCDEFG", [3, 28, 16, 16, 16, 28, 22]):
    wsL.column_dimensions[col].width = w

set_title(wsL, 2, 2, 6, "MASTER LOOKUP — TABEL REFERENSI", height=28)

# B3 — tren apresiasi pasar
label(wsL, 3, 2, "Tren Apresiasi Pasar Tahunan")
input_cell(wsL, 3, 3, 0.04, fmt=FMT_PCT,
           comment="Kalibrasi tahunan oleh KJPP berdasarkan survey pasar lokal.")

# Faktor Status Hak — A10:B14
set_section(wsL, 9, 2, 3, "FAKTOR STATUS HAK")
status_hak = [
    ("SHM", 1.00),
    ("HGB", 0.97),
    ("HPL", 0.95),
    ("AJB", 0.90),
    ("Girik", 0.80),
]
for i, (k, v) in enumerate(status_hak):
    lookup_cell(wsL, 10 + i, 2, k)
    lookup_cell(wsL, 10 + i, 3, v, fmt=FMT_NUM)

# Faktor Kondisi Bangunan — A20:B24
set_section(wsL, 19, 2, 3, "FAKTOR KONDISI BANGUNAN")
kondisi = [
    ("Sangat Baik", 1.05),
    ("Baik", 1.00),
    ("Cukup", 0.92),
    ("Kurang", 0.80),
    ("Rusak Berat", 0.60),
]
for i, (k, v) in enumerate(kondisi):
    lookup_cell(wsL, 20 + i, 2, k)
    lookup_cell(wsL, 20 + i, 3, v, fmt=FMT_NUM)

# Tabel RCN — A30:E33
set_section(wsL, 29, 2, 6, "TABEL RCN PER M² BANGUNAN (Rupiah)")
lookup_cell(wsL, 30, 2, "Kelas", header=True)
lookup_cell(wsL, 30, 3, "Rendah", header=True)
lookup_cell(wsL, 30, 4, "Tengah", header=True)
lookup_cell(wsL, 30, 5, "Atas", header=True)
lookup_cell(wsL, 30, 6, "Catatan", header=True)
rcn_data = [
    ("Ekonomis", 3_200_000, 4_000_000, 4_800_000, "Rumah subsidi/sederhana, 1 lantai"),
    ("Standar",  5_500_000, 6_800_000, 8_000_000, "Rumah menengah, 1-2 lantai"),
    ("Mewah",    9_500_000, 12_000_000, 16_500_000, "Rumah premium, finishing impor"),
]
for i, row in enumerate(rcn_data):
    for j, v in enumerate(row):
        c = lookup_cell(wsL, 31 + i, 2 + j, v,
                        fmt=FMT_RP if 1 <= j <= 3 else None)

# Tabel Komponen Depresiasi — A40:C43
set_section(wsL, 39, 2, 4, "BOBOT & UMUR EKONOMIS KOMPONEN")
lookup_cell(wsL, 40, 2, "Komponen", header=True)
lookup_cell(wsL, 40, 3, "Bobot RCN", header=True)
lookup_cell(wsL, 40, 4, "UE (tahun)", header=True)
komponen = [
    ("Struktur", 0.40, 50),
    ("Arsitektur", 0.35, 25),
    ("Utilitas", 0.20, 15),
    ("Sitework", 0.05, 20),
]
for i, (k, b, u) in enumerate(komponen):
    lookup_cell(wsL, 41 + i, 2, k)
    lookup_cell(wsL, 41 + i, 3, b, fmt=FMT_PCT)
    lookup_cell(wsL, 41 + i, 4, u, fmt=FMT_INT)

# Faktor ROW — A50:B53
set_section(wsL, 49, 2, 3, "FAKTOR ADJUSTMENT ROW JALAN")
row_factors = [
    ("ROW < 4 m", -0.08),
    ("ROW 4-6 m", 0.00),
    ("ROW > 6 m", 0.06),
]
for i, (k, v) in enumerate(row_factors):
    lookup_cell(wsL, 50 + i, 2, k)
    lookup_cell(wsL, 50 + i, 3, v, fmt=FMT_PCT)

# Diskon Penawaran — A56:B58
set_section(wsL, 55, 2, 3, "DISKON SUMBER DATA")
diskon = [
    ("Iklan", -0.07),
    ("Broker", -0.03),
    ("Transaksi", 0.00),
]
for i, (k, v) in enumerate(diskon):
    lookup_cell(wsL, 56 + i, 2, k)
    lookup_cell(wsL, 56 + i, 3, v, fmt=FMT_PCT)


# ============================================================
# SHEET 3 — DATA OBJEK
# ============================================================
wsD = wb.create_sheet("02_DATA_OBJEK")
wsD.sheet_view.showGridLines = False
for col, w in zip("ABCDE", [3, 32, 28, 22, 30]):
    wsD.column_dimensions[col].width = w

set_title(wsD, 2, 2, 4, "FORM DATA OBJEK PENILAIAN", height=28)

set_section(wsD, 4, 2, 4, "A. IDENTITAS FISIK OBJEK")
fisik = [
    (5,  "Alamat Objek",            "Jl. Melati No. 12, Bekasi", None),
    (6,  "Titik Koordinat",         "-6.2456, 106.9921", None),
    (7,  "Luas Tanah (m²)",         120, FMT_INT),
    (8,  "Luas Bangunan (m²)",       95, FMT_INT),
    (9,  "Jumlah Lantai",             2, FMT_INT),
    (10, "Tahun Dibangun",         2012, FMT_INT),
    (11, "Tahun Renovasi Terakhir", 2020, FMT_INT),
    (12, "Tanggal Penilaian",      "2026-05-13", FMT_DATE),
]
for r, lab, val, fmt in fisik:
    label(wsD, r, 2, lab)
    input_cell(wsD, r, 3, val, fmt=fmt)

set_section(wsD, 14, 2, 4, "B. LEGALITAS")
legal = [
    (15, "Status Hak",            "SHM"),
    (16, "Nomor Sertifikat",      "12345/Kel. Mawar"),
    (17, "Tanggal Terbit",        "2010-08-15"),
    (18, "Tanggal Berakhir Hak",  ""),
    (20, "Status IMB / PBG",      "Ada & Sesuai"),
    (21, "Luas IMB / PBG (m²)",   90),
]
for r, lab, val in legal:
    label(wsD, r, 2, lab)
    fmt = FMT_DATE if "Tanggal" in lab else (FMT_INT if "Luas" in lab else None)
    input_cell(wsD, r, 3, val, fmt=fmt)

# Data validation untuk Status Hak & IMB
add_dv(wsD, '"SHM,HGB,HPL,Girik,AJB"', "C15")
add_dv(wsD, '"Ada & Sesuai,Ada Tidak Sesuai,Tidak Ada"', "C20")

# Formula sisa umur hak
label(wsD, 19, 2, "Sisa Umur Hak (tahun)")
formula_cell(wsD, 19, 3,
    '=IF(OR(C15="SHM",C15="Girik"),"Tidak Terbatas",'
    'IF(C18="","-",MAX(0,DATEDIF(C12,C18,"Y"))))')

# Formula kesesuaian fisik vs IMB
label(wsD, 22, 2, "Flag Kesesuaian Fisik vs IMB")
formula_cell(wsD, 22, 3,
    '=IF(C20="Tidak Ada","Perlu Pemutihan / Penyesuaian Nilai",'
    'IF(C21=0,"-",'
    'IF(ABS(C8-C21)/C21>0.1,'
    '"TIDAK SESUAI - Selisih "&TEXT((C8-C21)/C21,"0.0%"),'
    '"SESUAI")))', bold=True)

set_section(wsD, 24, 2, 4, "C. FAKTOR MIKRO RESIDENSIAL")
mikro = [
    (25, "Lebar Jalan Akses / ROW (m)",  5,    FMT_NUM, None),
    (26, "Tipe Akses",                    "Jalan Lingkungan", None,
        '"Jalan Utama,Jalan Lingkungan,Gang,Buntu"'),
    (27, "Bebas Banjir",                  "Ya", None,
        '"Ya,Pernah 1x,Rutin"'),
    (28, "Posisi Tusuk Sate",             "Tidak", None, '"Ya,Tidak"'),
    (29, "Jarak ke SUTET (m)",            500,  FMT_INT, None),
    (30, "Jarak ke Kuburan (m)",          800,  FMT_INT, None),
    (31, "Kontur Tanah",                  "Rata", None,
        '"Rata,Miring <10°,Miring >10°"'),
    (32, "Elevasi vs Jalan",              "Sejajar", None,
        '"Sejajar,Lebih Tinggi,Lebih Rendah"'),
    (33, "Hunian Sekitar",                "Homogen Setara", None,
        '"Homogen Setara,Campur,Kumuh"'),
]
for r, lab, val, fmt, dv in mikro:
    label(wsD, r, 2, lab)
    input_cell(wsD, r, 3, val, fmt=fmt)
    if dv:
        add_dv(wsD, dv, f"C{r}")

# helper ROW class
label(wsD, 25, 4, "Klasifikasi ROW:")
formula_cell(wsD, 25, 5,
    '=IF(C25<4,"Sempit (ROW<4m)",IF(C25<=6,"Sedang (4-6m)","Lebar (>6m)"))')

# LAI
label(wsD, 34, 2, "LOCATIONAL ADJUSTMENT INDEX (LAI)")
result_cell(wsD, 34, 3,
    '=0.80'
    '+IF(C26="Jalan Utama",0.08,IF(C26="Jalan Lingkungan",0.05,IF(C26="Gang",0.02,0)))'
    '+IF(C27="Ya",0.06,IF(C27="Pernah 1x",0.03,0))'
    '+IF(C28="Tidak",0.03,0)'
    '+IF(C29>100,0.03,IF(C29>50,0.015,0))'
    '+IF(C30>100,0.03,IF(C30>50,0.015,0))'
    '+IF(C31="Rata",0.03,IF(C31="Miring <10°",0.015,0))'
    '+IF(C32="Sejajar",0.02,IF(C32="Lebih Tinggi",0.015,0))'
    '+IF(C33="Homogen Setara",0.04,IF(C33="Campur",0.02,0))',
    fmt=FMT_NUM)


# ============================================================
# SHEET 4 — CHECKLIST BANGUNAN
# ============================================================
wsC = wb.create_sheet("03_CHECKLIST_BGN")
wsC.sheet_view.showGridLines = False
for col, w in zip("ABCDE", [3, 32, 24, 30, 24]):
    wsC.column_dimensions[col].width = w

set_title(wsC, 2, 2, 4, "CHECKLIST SPESIFIKASI BANGUNAN", height=28)

set_section(wsC, 4, 2, 4, "A. KLASTER STRUKTUR (Bobot ±40%)")
struktur = [
    (5, "Pondasi",         "Beton bertulang"),
    (6, "Kolom & Balok",   "Beton K-225"),
    (7, "Plat Lantai",     "Plat konvensional"),
]
for r, lab, val in struktur:
    label(wsC, r, 2, lab)
    input_cell(wsC, r, 3, val)
    label(wsC, r, 4, "Kelas (E/S/M):")
    input_cell(wsC, r, 5, "Standar")
    add_dv(wsC, '"Ekonomis,Standar,Mewah"', f"E{r}")

set_section(wsC, 9, 2, 4, "B. KLASTER ARSITEKTUR / FINISHING (Bobot ±35%)")
arsi = [
    (10, "Lantai",        "Granit tile 60x60"),
    (11, "Dinding",       "Plester aci + cat acrylic"),
    (12, "Plafon",        "Gypsum + list"),
    (13, "Atap Penutup",  "Genteng keramik"),
    (14, "Kusen",         "Aluminium powder coating"),
    (15, "Pintu/Jendela", "Engineered wood + kaca"),
]
for r, lab, val in arsi:
    label(wsC, r, 2, lab)
    input_cell(wsC, r, 3, val)
    label(wsC, r, 4, "Kelas (E/S/M):")
    input_cell(wsC, r, 5, "Standar")
    add_dv(wsC, '"Ekonomis,Standar,Mewah"', f"E{r}")

set_section(wsC, 17, 2, 4, "C. KLASTER UTILITAS & SANITASI (Bobot ±20%)")
util = [
    (18, "Saniter",       "Closet merek nasional"),
    (19, "Air Bersih",    "PDAM + tandon 500L"),
    (20, "Listrik (VA)",  "2200"),
    (21, "AC",            "2-3 unit split"),
]
for r, lab, val in util:
    label(wsC, r, 2, lab)
    input_cell(wsC, r, 3, val)
    label(wsC, r, 4, "Kelas (E/S/M):")
    input_cell(wsC, r, 5, "Standar")
    add_dv(wsC, '"Ekonomis,Standar,Mewah"', f"E{r}")

set_section(wsC, 23, 2, 4, "D. KLASTER EKSTERIOR & SITEWORK (Bobot ±5%)")
ekst = [
    (24, "Pagar",       "Besi hollow + tembok"),
    (25, "Carport",     "Keramik anti slip"),
    (26, "Taman",       "Rumput + paving"),
]
for r, lab, val in ekst:
    label(wsC, r, 2, lab)
    input_cell(wsC, r, 3, val)
    label(wsC, r, 4, "Kelas (E/S/M):")
    input_cell(wsC, r, 5, "Standar")
    add_dv(wsC, '"Ekonomis,Standar,Mewah"', f"E{r}")

set_section(wsC, 28, 2, 4, "RINGKASAN KLASIFIKASI")
label(wsC, 29, 2, "Jumlah Komponen 'Mewah'")
formula_cell(wsC, 29, 3,
    '=COUNTIF(E5:E26,"Mewah")', fmt=FMT_INT)
label(wsC, 30, 2, "Jumlah Komponen 'Standar'")
formula_cell(wsC, 30, 3,
    '=COUNTIF(E5:E26,"Standar")', fmt=FMT_INT)
label(wsC, 31, 2, "Jumlah Komponen 'Ekonomis'")
formula_cell(wsC, 31, 3,
    '=COUNTIF(E5:E26,"Ekonomis")', fmt=FMT_INT)

label(wsC, 33, 2, "KELAS BANGUNAN OTOMATIS")
result_cell(wsC, 33, 3,
    '=IF(C29>=COUNTA(E5:E26)/2,"Mewah",'
    'IF(C31>=COUNTA(E5:E26)/2,"Ekonomis","Standar"))')


# ============================================================
# SHEET 5 — PASAR (Adjustment Engine)
# ============================================================
wsP = wb.create_sheet("04_PASAR_ADJ")
wsP.sheet_view.showGridLines = False
for col, w in zip("ABCDEF", [3, 36, 22, 22, 22, 22]):
    wsP.column_dimensions[col].width = w

set_title(wsP, 2, 2, 6, "PENDEKATAN DATA PASAR — ADJUSTMENT ENGINE", height=28)

# Header pembanding
ws_p_hdr = ["", "Parameter", "SUBJEK", "PEMBANDING 1",
            "PEMBANDING 2", "PEMBANDING 3"]
for j, h in enumerate(ws_p_hdr):
    c = wsP.cell(row=4, column=j + 1, value=h)
    c.fill = fill_subhdr
    c.font = font_subhdr
    c.alignment = align_center
    c.border = border_thin

# Data Karakteristik
data_rows = [
    (5,  "Alamat",                       "(lihat 02_DATA_OBJEK)",
        "Jl. Mawar 5, Bekasi", "Jl. Anggrek 8, Bekasi", "Jl. Kenanga 3, Bekasi"),
    (6,  "Sumber Data",                  "-",
        "Iklan", "Broker", "Transaksi"),
    (7,  "Tanggal Data",                 "-",
        "2025-11-01", "2026-01-15", "2026-03-10"),
    (8,  "Luas Tanah (m²)",              "='02_DATA_OBJEK'!C7",
        130, 110, 125),
    (9,  "Luas Bangunan (m²)",           "='02_DATA_OBJEK'!C8",
        100, 90, 98),
    (10, "Status Hak",                   "='02_DATA_OBJEK'!C15",
        "HGB", "SHM", "Girik"),
    (11, "Lebar ROW (m)",                "='02_DATA_OBJEK'!C25",
        4, 6, 3),
    (12, "Kondisi Bangunan",             "Baik",
        "Baik", "Sangat Baik", "Cukup"),
    (13, "Tusuk Sate",                   "='02_DATA_OBJEK'!C28",
        "Tidak", "Ya", "Tidak"),
    (14, "Harga Penawaran/Transaksi (Rp)", "-",
        1_800_000_000, 1_950_000_000, 1_650_000_000),
]
for r, lab, sub, p1, p2, p3 in data_rows:
    label(wsP, r, 2, lab)
    if isinstance(sub, str) and sub.startswith("="):
        formula_cell(wsP, r, 3, sub)
    else:
        input_cell(wsP, r, 3, sub,
                   fmt=FMT_DATE if "Tanggal" in lab else None)
    for j, val in enumerate((p1, p2, p3)):
        fmt = None
        if "Harga" in lab:
            fmt = FMT_RP
        elif "Tanggal" in lab:
            fmt = FMT_DATE
        elif "Luas" in lab or "ROW" in lab:
            fmt = FMT_NUM if "ROW" in lab else FMT_INT
        input_cell(wsP, r, 4 + j, val, fmt=fmt)

add_dv(wsP, '"Iklan,Broker,Transaksi"', "D6:F6")
add_dv(wsP, '"SHM,HGB,HPL,Girik,AJB"', "D10:F10")
add_dv(wsP, '"Sangat Baik,Baik,Cukup,Kurang,Rusak Berat"', "D12:F12")
add_dv(wsP, '"Ya,Tidak"', "D13:F13")

# Indikasi harga per m² tanah (asumsi semua bangunan ikut dijual)
label(wsP, 15, 2, "Harga per m² Tanah (Rp)")
for col_letter in "DEF":
    formula_cell(wsP, 15,
                 ord(col_letter) - 64,
                 f'=IFERROR({col_letter}14/{col_letter}8,0)', fmt=FMT_RP)

set_section(wsP, 17, 2, 6,
            "BLOK PENYESUAIAN — % terhadap harga per m² pembanding")

adj_rows = [
    (18, "Diskon Penawaran",        "diskon iklan/broker"),
    (19, "Penyesuaian Waktu",       "ke tanggal penilaian"),
    (20, "Status Surat",            "subjek vs pembanding"),
    (21, "Lokasi & ROW",            "akses jalan + LAI"),
    (22, "Luas Tanah",              "elastisitas size -0.15"),
    (23, "Kondisi Bangunan",        "rasio kondisi"),
    (24, "Tusuk Sate",              "+/- 5%"),
]
for r, lab, note in adj_rows:
    label(wsP, r, 2, f"{lab}")
    c = wsP.cell(row=r, column=2)
    c.comment = Comment(note, "Kiro")

# Formula penyesuaian (kolom D, E, F)
for col_letter, col_num in [("D", 4), ("E", 5), ("F", 6)]:
    # 18 — Diskon penawaran
    formula_cell(wsP, 18, col_num,
        f'=IF({col_letter}6="Iklan",-7%,'
        f'IF({col_letter}6="Broker",-3%,0%))',
        fmt=FMT_PCT)

    # 19 — Waktu transaksi
    formula_cell(wsP, 19, col_num,
        f'=IFERROR(\'08_LOOKUP\'!$C$3/12*'
        f'DATEDIF({col_letter}7,\'02_DATA_OBJEK\'!$C$12,"M"),0)',
        fmt=FMT_PCT)

    # 20 — Status surat (rasio)
    formula_cell(wsP, 20, col_num,
        f'=IFERROR(VLOOKUP($C$10,\'08_LOOKUP\'!$B$10:$C$14,2,FALSE)/'
        f'VLOOKUP({col_letter}10,\'08_LOOKUP\'!$B$10:$C$14,2,FALSE)-1,0)',
        fmt=FMT_PCT)

    # 21 — Lokasi & ROW
    formula_cell(wsP, 21, col_num,
        f'=IF($C$11<4,-8%,IF($C$11<=6,0%,6%))'
        f'-IF({col_letter}11<4,-8%,IF({col_letter}11<=6,0%,6%))'
        f"+(\'02_DATA_OBJEK\'!$C$34-1)*0.5",
        fmt=FMT_PCT)

    # 22 — Luas tanah (elastisitas)
    formula_cell(wsP, 22, col_num,
        f'=IFERROR(({col_letter}8/$C$8)^-0.15-1,0)', fmt=FMT_PCT)

    # 23 — Kondisi bangunan
    formula_cell(wsP, 23, col_num,
        f'=IFERROR(VLOOKUP($C$12,\'08_LOOKUP\'!$B$20:$C$24,2,FALSE)/'
        f'VLOOKUP({col_letter}12,\'08_LOOKUP\'!$B$20:$C$24,2,FALSE)-1,0)',
        fmt=FMT_PCT)

    # 24 — Tusuk sate
    formula_cell(wsP, 24, col_num,
        f'=IF($C$13={col_letter}13,0%,'
        f'IF({col_letter}13="Ya",5%,-5%))',
        fmt=FMT_PCT)

# Total adjustment
label(wsP, 25, 2, "TOTAL ADJUSTMENT (%)")
for col_letter, col_num in [("D", 4), ("E", 5), ("F", 6)]:
    formula_cell(wsP, 25, col_num,
        f'=SUM({col_letter}18:{col_letter}24)',
        fmt=FMT_PCT, bold=True)

# Validasi gross/net adj
label(wsP, 26, 2, "Gross Adjustment")
for col_letter, col_num in [("D", 4), ("E", 5), ("F", 6)]:
    formula_cell(wsP, 26, col_num,
        f'=SUMPRODUCT(ABS({col_letter}18:{col_letter}24))',
        fmt=FMT_PCT)

label(wsP, 27, 2, "Validasi (Gross ≤25%)")
for col_letter, col_num in [("D", 4), ("E", 5), ("F", 6)]:
    formula_cell(wsP, 27, col_num,
        f'=IF({col_letter}26>0.25,"CEK ULANG","OK")')

# Harga terindikasi
label(wsP, 28, 2, "HARGA TERINDIKASI per m² (Rp)")
for col_letter, col_num in [("D", 4), ("E", 5), ("F", 6)]:
    formula_cell(wsP, 28, col_num,
        f'={col_letter}15*(1+{col_letter}25)',
        fmt=FMT_RP, bold=True)

# Bobot
label(wsP, 29, 2, "Bobot Kepercayaan")
for col_num, w in [(4, 0.40), (5, 0.35), (6, 0.25)]:
    input_cell(wsP, 29, col_num, w, fmt=FMT_PCT)

set_section(wsP, 31, 2, 6, "INDIKASI NILAI PENDEKATAN PASAR")
label(wsP, 32, 2, "Nilai Tertimbang per m² Tanah (Rp)")
result_cell(wsP, 32, 3,
    '=SUMPRODUCT(D28:F28,D29:F29)/SUM(D29:F29)',
    fmt=FMT_RP)

label(wsP, 33, 2, "Luas Tanah Subjek (m²)")
formula_cell(wsP, 33, 3, "='02_DATA_OBJEK'!C7", fmt=FMT_INT)

label(wsP, 34, 2, "INDIKASI NILAI PASAR (Rp)")
result_cell(wsP, 34, 3, '=C32*C33', fmt=FMT_RP)


# ============================================================
# SHEET 6 — BIAYA / RCN
# ============================================================
wsB = wb.create_sheet("05_BIAYA_RCN")
wsB.sheet_view.showGridLines = False
for col, w in zip("ABCDE", [3, 38, 24, 24, 24]):
    wsB.column_dimensions[col].width = w

set_title(wsB, 2, 2, 4, "PENDEKATAN BIAYA — RCN & DEPRESIASI", height=28)

set_section(wsB, 4, 2, 4, "A. INPUT TERHUBUNG")
inputs_rcn = [
    (5,  "Luas Bangunan (m²)",    "='02_DATA_OBJEK'!C8",            FMT_INT),
    (6,  "Kelas Bangunan",        "='03_CHECKLIST_BGN'!C33",         None),
    (7,  "Tahun Dibangun",        "='02_DATA_OBJEK'!C10",            FMT_INT),
    (8,  "Tahun Renovasi Mayor",  "='02_DATA_OBJEK'!C11",            FMT_INT),
    (9,  "Tanggal Penilaian",     "='02_DATA_OBJEK'!C12",            FMT_DATE),
]
for r, lab, fml, fmt in inputs_rcn:
    label(wsB, r, 2, lab)
    formula_cell(wsB, r, 3, fml, fmt=fmt)

label(wsB, 10, 2, "Umur Efektif (tahun)")
formula_cell(wsB, 10, 3,
    '=IF(C8="",DATEDIF(DATE(C7,1,1),C9,"Y"),'
    'DATEDIF(DATE(C7,1,1),C9,"Y")'
    '-0.5*DATEDIF(DATE(C7,1,1),DATE(C8,1,1),"Y"))',
    fmt=FMT_NUM, bold=True)

set_section(wsB, 12, 2, 4, "B. RCN BANGUNAN")
label(wsB, 13, 2, "RCN per m² (Tengah, Rp)")
formula_cell(wsB, 13, 3,
    '=VLOOKUP(C6,\'08_LOOKUP\'!$B$31:$E$33,3,FALSE)',
    fmt=FMT_RP)

label(wsB, 14, 2, "TOTAL RCN BANGUNAN (Rp)")
result_cell(wsB, 14, 3, '=C5*C13', fmt=FMT_RP)

set_section(wsB, 16, 2, 4,
            "C. DEPRESIASI FISIK — METODE GARIS LURUS BERKOMPONEN")

# Header tabel komponen
hdr = ["", "Komponen", "Bobot", "UE (thn)", "Depresiasi"]
for j, h in enumerate(hdr):
    if h == "":
        continue
    c = wsB.cell(row=18, column=j + 1, value=h)
    c.fill = fill_subhdr
    c.font = font_subhdr
    c.alignment = align_center
    c.border = border_thin

komponen_list = [("Struktur", 19), ("Arsitektur", 20),
                 ("Utilitas", 21), ("Sitework", 22)]
for nama, r in komponen_list:
    label(wsB, r, 2, nama)
    formula_cell(wsB, r, 3,
        f'=VLOOKUP("{nama}",\'08_LOOKUP\'!$B$41:$D$44,2,FALSE)',
        fmt=FMT_PCT)
    formula_cell(wsB, r, 4,
        f'=VLOOKUP("{nama}",\'08_LOOKUP\'!$B$41:$D$44,3,FALSE)',
        fmt=FMT_INT)
    formula_cell(wsB, r, 5,
        f'=MIN(1,$C$10/D{r})', fmt=FMT_PCT)

label(wsB, 23, 2, "Depresiasi Fisik Tertimbang")
result_cell(wsB, 23, 3,
    '=SUMPRODUCT(C19:C22,E19:E22)', fmt=FMT_PCT)

set_section(wsB, 25, 2, 4, "D. PERHITUNGAN NILAI BANGUNAN")
nilai_rows = [
    (26, "Depresiasi Fisik (Rp)",       '=C14*C23',       FMT_RP, "formula"),
    (27, "Depresiasi Fungsional (%)",   0.05,             FMT_PCT, "input"),
    (28, "Depresiasi Fungsional (Rp)",  '=C14*C27',       FMT_RP, "formula"),
    (29, "Depresiasi Ekonomis (%)",     0.00,             FMT_PCT, "input"),
    (30, "Depresiasi Ekonomis (Rp)",    '=(C14-C26-C28)*C29', FMT_RP, "formula"),
]
for r, lab, val, fmt, kind in nilai_rows:
    label(wsB, r, 2, lab)
    if kind == "input":
        input_cell(wsB, r, 3, val, fmt=fmt)
    else:
        formula_cell(wsB, r, 3, val, fmt=fmt)

label(wsB, 31, 2, "NILAI BANGUNAN (Rp)")
result_cell(wsB, 31, 3, '=C14-C26-C28-C30', fmt=FMT_RP)

set_section(wsB, 33, 2, 4, "E. INDIKASI NILAI COST APPROACH")
label(wsB, 34, 2, "Luas Tanah (m²)")
formula_cell(wsB, 34, 3, "='02_DATA_OBJEK'!C7", fmt=FMT_INT)

label(wsB, 35, 2, "Harga Tanah per m² (Rp) — dari Pendekatan Pasar")
formula_cell(wsB, 35, 3, "='04_PASAR_ADJ'!C32", fmt=FMT_RP)

label(wsB, 36, 2, "Nilai Tanah (Rp)")
formula_cell(wsB, 36, 3, '=C34*C35', fmt=FMT_RP, bold=True)

label(wsB, 37, 2, "INDIKASI NILAI COST APPROACH (Rp)")
result_cell(wsB, 37, 3, '=C31+C36', fmt=FMT_RP)


# ============================================================
# SHEET 7 — NILAI TANAH (placeholder ringkas)
# ============================================================
wsT = wb.create_sheet("06_NILAI_TANAH")
wsT.sheet_view.showGridLines = False
for col, w in zip("ABCDE", [3, 32, 22, 22, 22]):
    wsT.column_dimensions[col].width = w

set_title(wsT, 2, 2, 4,
          "INDIKASI NILAI TANAH (KAVLING KOSONG) — REFERENSI", height=28)

ws_t_hdr = ["", "Pembanding Kavling", "Lokasi",
            "Luas (m²)", "Harga/m² (Rp)"]
for j, h in enumerate(ws_t_hdr):
    if not h:
        continue
    c = wsT.cell(row=4, column=j + 1, value=h)
    c.fill = fill_subhdr
    c.font = font_subhdr
    c.alignment = align_center
    c.border = border_thin

samples = [
    ("Kavling 1", "Jl. Mawar No.10", 150, 8_500_000),
    ("Kavling 2", "Jl. Anggrek No.5", 200, 9_200_000),
    ("Kavling 3", "Jl. Melati No.7", 120, 8_800_000),
]
for i, row in enumerate(samples):
    for j, v in enumerate(row):
        fmt = None
        if j == 2:
            fmt = FMT_INT
        elif j == 3:
            fmt = FMT_RP
        input_cell(wsT, 5 + i, 2 + j, v, fmt=fmt)

label(wsT, 9, 2, "Rata-Rata Tertimbang per m²")
formula_cell(wsT, 9, 3,
    '=SUMPRODUCT(D5:D7,E5:E7)/SUM(D5:D7)', fmt=FMT_RP, bold=True)

label(wsT, 10, 2, "Median per m²")
formula_cell(wsT, 10, 3, '=MEDIAN(E5:E7)', fmt=FMT_RP)

label(wsT, 12, 2, "Nilai per m² yang Dipakai (Rp)")
input_cell(wsT, 12, 3, '=C9', fmt=FMT_RP,
           comment="Boleh override manual berdasarkan judgment penilai.")

# Cross-link untuk BIAYA_RCN (alias di C20)
label(wsT, 19, 2, "Reference Cell untuk BIAYA_RCN")
label(wsT, 20, 2, "Harga Tanah/m² (link)")
formula_cell(wsT, 20, 3, '=C12', fmt=FMT_RP)


# ============================================================
# SHEET 8 — REKONSILIASI
# ============================================================
wsR = wb.create_sheet("07_REKONSILIASI")
wsR.sheet_view.showGridLines = False
for col, w in zip("ABCDE", [3, 32, 22, 22, 22]):
    wsR.column_dimensions[col].width = w

set_title(wsR, 2, 2, 4, "REKONSILIASI NILAI", height=28)

hdr = ["", "Pendekatan", "Indikasi Nilai (Rp)", "Bobot",
       "Nilai Tertimbang (Rp)"]
for j, h in enumerate(hdr):
    if not h:
        continue
    c = wsR.cell(row=4, column=j + 1, value=h)
    c.fill = fill_subhdr
    c.font = font_subhdr
    c.alignment = align_center
    c.border = border_thin

label(wsR, 5, 2, "Pendekatan Data Pasar")
formula_cell(wsR, 5, 3, "='04_PASAR_ADJ'!C34", fmt=FMT_RP)
input_cell(wsR, 5, 4, 0.70, fmt=FMT_PCT)
formula_cell(wsR, 5, 5, '=C5*D5', fmt=FMT_RP)

label(wsR, 6, 2, "Pendekatan Biaya")
formula_cell(wsR, 6, 3, "='05_BIAYA_RCN'!C37", fmt=FMT_RP)
input_cell(wsR, 6, 4, 0.30, fmt=FMT_PCT)
formula_cell(wsR, 6, 5, '=C6*D6', fmt=FMT_RP)

label(wsR, 7, 2, "Total Bobot")
formula_cell(wsR, 7, 4, '=SUM(D5:D6)', fmt=FMT_PCT)

label(wsR, 9, 2, "INDIKASI NILAI PASAR (Belum Dibulatkan)")
result_cell(wsR, 9, 3, '=SUM(E5:E6)', fmt=FMT_RP)

label(wsR, 10, 2, "NILAI PASAR (Dibulatkan ke 10 juta)")
result_cell(wsR, 10, 3, '=MROUND(C9,10000000)', fmt=FMT_RP)

# Validasi
label(wsR, 12, 2, "Validasi Bobot = 100%")
formula_cell(wsR, 12, 3,
    '=IF(ABS(D7-1)<0.001,"OK","CEK BOBOT!")')


# ============================================================
# SHEET 9 — JENIS NILAI (BARU)
# ============================================================
wsN = wb.create_sheet("09_JENIS_NILAI")
wsN.sheet_view.showGridLines = False
for col, w in zip("ABCDEF", [3, 38, 18, 22, 18, 38]):
    wsN.column_dimensions[col].width = w

set_title(wsN, 2, 2, 6,
          "JENIS NILAI / BASIS NILAI — SPI 101", height=28)

# Header tabel
hdr = ["", "Jenis Nilai", "Faktor", "Nilai (Rp)",
       "Sumber", "Definisi Singkat"]
for j, h in enumerate(hdr):
    if not h:
        continue
    c = wsN.cell(row=4, column=j + 1, value=h)
    c.fill = fill_subhdr
    c.font = font_subhdr
    c.alignment = align_center
    c.border = border_thin
wsN.row_dimensions[4].height = 22

# Daftar jenis nilai (faktor terhadap Nilai Pasar)
# Sumber definisi: SPI 101 (KPUP), IVS, OJK
jenis = [
    ("Nilai Pasar (Market Value)", 1.00,
     "Estimasi sejumlah uang yang dapat diperoleh atau dibayar untuk pertukaran "
     "aset pada Tanggal Penilaian, antara pembeli & penjual yang berminat dalam "
     "transaksi bebas ikatan, pemasaran yang layak (SPI 101)."),

    ("Nilai Wajar (Fair Value)", 1.00,
     "Estimasi harga pengalihan aset/kewajiban antara pihak-pihak yang "
     "teridentifikasi, berpengetahuan, dan berkeinginan, mencerminkan kepentingan "
     "masing-masing pihak (PSAK 68 / IFRS 13)."),

    ("Nilai Investasi (Investment Value)", 1.05,
     "Nilai aset bagi pemilik atau calon pemilik tertentu untuk tujuan investasi "
     "atau operasional individu — bersifat subjektif berdasarkan ekspektasi pemilik."),

    ("Nilai Penjualan Paksa / Likuidasi (Liquidation Value)", 0.80,
     "Estimasi jumlah yang dapat diperoleh dari penjualan aset dalam jangka waktu "
     "yang dipersingkat (forced sale) — umumnya 70%-85% Nilai Pasar untuk hunian."),

    ("Nilai Sisa (Salvage Value)", 0.10,
     "Estimasi nilai aset pada akhir umur ekonomisnya, umumnya nilai material "
     "bangunan yang dapat didaur ulang setelah dikurangi biaya pembongkaran."),

    ("Nilai Asuransi (Insurable Value)", 1.00,
     "Nilai aset berdasarkan polis asuransi — umumnya = RCN bangunan "
     "(tanpa tanah, tanpa depresiasi karena polis 'new for old')."),

    ("Nilai Kena Pajak (Assessed Value / NJOP)", 0.85,
     "Nilai yang ditetapkan otoritas pajak (DJP/Pemda) sebagai dasar "
     "pengenaan PBB-P2 / BPHTB — umumnya lebih rendah dari Nilai Pasar."),
]

for i, (nama, faktor, definisi) in enumerate(jenis):
    r = 5 + i
    label(wsN, r, 2, nama, bold=True)
    input_cell(wsN, r, 3, faktor, fmt=FMT_NUM,
               comment="Faktor dapat dikalibrasi penilai sesuai kondisi pasar.")

    # Logika perhitungan khusus per jenis
    if "Asuransi" in nama:
        # Insurable value = RCN bangunan saja (tanpa depresiasi)
        formula_cell(wsN, r, 4, "='05_BIAYA_RCN'!C14*C{}".format(r),
                     fmt=FMT_RP, bold=True)
        formula_cell(wsN, r, 5,
            '="RCN Bgn × "&TEXT(C{},"0.00")'.format(r))
    elif "Sisa" in nama:
        # Salvage = faktor × RCN
        formula_cell(wsN, r, 4, "='05_BIAYA_RCN'!C14*C{}".format(r),
                     fmt=FMT_RP, bold=True)
        formula_cell(wsN, r, 5,
            '="RCN × "&TEXT(C{},"0.00")'.format(r))
    elif "NJOP" in nama or "Pajak" in nama:
        formula_cell(wsN, r, 4, "='07_REKONSILIASI'!C10*C{}".format(r),
                     fmt=FMT_RP, bold=True)
        formula_cell(wsN, r, 5,
            '="Market × "&TEXT(C{},"0.00")'.format(r))
    else:
        # Default: faktor × Nilai Pasar (Rekonsiliasi)
        formula_cell(wsN, r, 4, "='07_REKONSILIASI'!C10*C{}".format(r),
                     fmt=FMT_RP, bold=True)
        formula_cell(wsN, r, 5,
            '="Market × "&TEXT(C{},"0.00")'.format(r))

    # Definisi
    c = wsN.cell(row=r, column=6, value=definisi)
    c.font = font_small
    c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    c.border = border_thin
    wsN.row_dimensions[r].height = 60

set_section(wsN, 13, 2, 6, "RANGE NILAI LIKUIDASI (SENSITIVITAS)")
label(wsN, 14, 2, "Range Bawah (70% Market)")
formula_cell(wsN, 14, 4, "='07_REKONSILIASI'!C10*0.70", fmt=FMT_RP)
label(wsN, 15, 2, "Range Atas (85% Market)")
formula_cell(wsN, 15, 4, "='07_REKONSILIASI'!C10*0.85", fmt=FMT_RP)
label(wsN, 16, 2, "Nilai Likuidasi Terpilih")
formula_cell(wsN, 16, 4, '=D8', fmt=FMT_RP, bold=True)

set_section(wsN, 18, 2, 6, "CATATAN PENERAPAN")
catatan = [
    "• Nilai Pasar & Nilai Wajar umumnya identik untuk hunian generik di pasar aktif (SPI 101).",
    "• Nilai Wajar khusus PSAK 68 dapat berbeda jika ada constraint kontrak.",
    "• Nilai Likuidasi diterapkan untuk eksekusi agunan KPR/lelang HT — verifikasi dengan POJK.",
    "• Nilai Asuransi WAJIB hanya bangunan; tanah tidak diasuransikan.",
    "• NJOP bersifat administratif, tidak boleh dijadikan dasar nilai pasar dalam laporan SPI.",
]
for i, t in enumerate(catatan):
    ws_n_c = wsN.cell(row=19 + i, column=2, value=t)
    ws_n_c.font = font_small
    wsN.merge_cells(start_row=19 + i, start_column=2,
                    end_row=19 + i, end_column=6)


# ============================================================
# SHEET 10 — INSTRUKSI
# ============================================================
wsI = wb.create_sheet("00_INSTRUKSI")
wsI.sheet_view.showGridLines = False
for col, w in zip("AB", [3, 110]):
    wsI.column_dimensions[col].width = w

set_title(wsI, 2, 2, 2, "PETUNJUK PENGGUNAAN TEMPLATE", height=28)

instruksi = [
    "",
    "TEMPLATE INI PATUH STANDAR PENILAIAN INDONESIA (SPI) EDISI VII / 2018 + AMANDEMEN",
    "Dirancang untuk objek Rumah Tinggal / Kavling Hunian.",
    "",
    "WARNA SEL:",
    "   • Kuning (FFF2CC)  — INPUT manual oleh penilai",
    "   • Biru muda (DDEBF7) — Sel formula (jangan diketik manual)",
    "   • Hijau (C6E0B4)   — HASIL/OUTPUT akhir",
    "   • Abu-abu (E7E6E6) — Master lookup (hanya admin yang ubah)",
    "",
    "ALUR PENGISIAN (URUTAN WAJIB):",
    "   1. Sheet 01_COVER — isi identitas penugasan & pilih basis nilai",
    "   2. Sheet 02_DATA_OBJEK — isi data fisik, legalitas, faktor mikro",
    "   3. Sheet 03_CHECKLIST_BGN — pilih kelas E/S/M setiap komponen",
    "   4. Sheet 04_PASAR_ADJ — masukkan minimal 3 pembanding rumah",
    "   5. Sheet 05_BIAYA_RCN — verifikasi RCN & atur depresiasi fungsional/ekonomis",
    "   6. Sheet 06_NILAI_TANAH — masukkan pembanding kavling kosong",
    "   7. Sheet 07_REKONSILIASI — atur bobot pendekatan (umumnya Pasar 70% : Biaya 30%)",
    "   8. Sheet 08_LOOKUP — kalibrasi tahunan oleh KJPP (tren pasar, RCN, UE)",
    "   9. Sheet 09_JENIS_NILAI — review semua basis nilai (Pasar, Wajar, Likuidasi, dll.)",
    "  10. Sheet 10_ANALISIS_HBU — lengkapi 4 uji HBU (Legal, Fisik, Keuangan, Produktivitas)",
    "  11. Sheet 11_FOTO_DOKUMENTASI — paste link/nama file foto inspeksi (min 8 foto)",
    "  12. Sheet 12_VBA_MACRO — panduan & kode VBA untuk auto-generate laporan PDF",
    "",
    "VALIDASI SPI:",
    "   • Total Gross Adjustment (per pembanding) ≤ 25% — lihat baris 26 sheet 04_PASAR_ADJ",
    "   • Total bobot rekonsiliasi = 100% — lihat baris 12 sheet 07_REKONSILIASI",
    "   • Selisih luas fisik vs IMB ≤ 10% — lihat sel C22 sheet 02_DATA_OBJEK",
    "",
    "KALIBRASI BERKALA (TANGGUNG JAWAB KJPP):",
    "   • Tabel RCN per kelas (08_LOOKUP, B30:E33) — minimal tahunan",
    "   • Tren apresiasi pasar (08_LOOKUP, C3) — minimal semesteran",
    "   • Faktor status hak & kondisi — review jika ada perubahan regulasi",
    "",
    "© KJPP — Template ini hanya alat bantu. Judgment profesional Penilai Publik tetap menjadi keputusan final.",
]

for i, txt in enumerate(instruksi):
    c = wsI.cell(row=3 + i, column=2, value=txt)
    c.font = (Font(name="Calibri", size=11, bold=True, color="1F4E78")
              if txt.endswith(":") or "PATUH" in txt
              else font_normal)
    c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)


# ============================================================
# SHEET 11 — ANALISIS HBU
# ============================================================
from add_hbu import create_hbu_sheet
create_hbu_sheet(wb, set_title, set_section, label, input_cell,
                 formula_cell, result_cell, add_dv, fill_subhdr,
                 font_subhdr, align_center, border_thin, font_small,
                 font_normal, FMT_PCT, Alignment)

# ============================================================
# SHEET 12 — FOTO DOKUMENTASI
# ============================================================
from add_foto import create_foto_sheet
create_foto_sheet(wb, set_title, set_section, label, input_cell,
                  formula_cell, fill_subhdr, font_subhdr, font_small,
                  font_normal, align_center, border_thin, Alignment)

# ============================================================
# SHEET 13 — VBA MACRO (Panduan + Kode)
# ============================================================
from add_vba import create_vba_sheet, save_vba_file
create_vba_sheet(wb, set_title, set_section, label, input_cell,
                 font_normal, font_small, fill_subhdr, font_subhdr,
                 align_center, border_thin, Alignment, Font)

# Simpan file .bas terpisah
save_vba_file("mdl_GeneratePDF.bas")
print("OK -> mdl_GeneratePDF.bas")


# ============================================================
# URUTAN SHEET (UPDATED — 13 sheets)
# ============================================================
order = [
    "00_INSTRUKSI", "01_COVER", "02_DATA_OBJEK", "03_CHECKLIST_BGN",
    "04_PASAR_ADJ", "05_BIAYA_RCN", "06_NILAI_TANAH", "07_REKONSILIASI",
    "08_LOOKUP", "09_JENIS_NILAI", "10_ANALISIS_HBU",
    "11_FOTO_DOKUMENTASI", "12_VBA_MACRO"
]
wb._sheets = [wb[name] for name in order]
wb.active = 0

OUT = "Residential_Appraisal_Toolkit.xlsx"
wb.save(OUT)
print(f"OK -> {OUT}")
print(f"Sheets ({len(wb.sheetnames)}): {wb.sheetnames}")
