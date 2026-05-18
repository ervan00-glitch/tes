"""
Tambah Sheet 11_FOTO_DOKUMENTASI ke workbook
"""

def create_foto_sheet(wb, set_title, set_section, label, input_cell,
                      formula_cell, fill_subhdr, font_subhdr, font_small,
                      font_normal, align_center, border_thin, Alignment):
    wsF = wb.create_sheet("11_FOTO_DOKUMENTASI")
    wsF.sheet_view.showGridLines = False
    for col, w in zip("ABCDEFG", [3, 6, 30, 30, 18, 18, 36]):
        wsF.column_dimensions[col].width = w

    set_title(wsF, 2, 2, 7,
              "DOKUMENTASI FOTO INSPEKSI PROPERTI", height=28)

    wsF.merge_cells("B3:G3")
    c = wsF.cell(row=3, column=2,
        value="Sisipkan foto atau paste link gambar. "
              "Minimal 8 foto sesuai SPI 106 / PPPI. "
              "Foto akan di-embed saat generate laporan PDF.")
    c.font = font_small
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    # Header
    hdr = ["", "No", "Kategori Foto", "Deskripsi / Caption",
           "Tanggal Foto", "Arah Kamera", "Link / Nama File"]
    for j, h in enumerate(hdr):
        if not h:
            continue
        c = wsF.cell(row=5, column=j + 1, value=h)
        c.fill = fill_subhdr
        c.font = font_subhdr
        c.alignment = align_center
        c.border = border_thin

    # Daftar foto wajib residensial (minimal SPI)
    foto_wajib = [
        ("Tampak Depan (Fasad)", "Foto tampak muka bangunan dari jalan",
         "Depan"),
        ("Tampak Samping Kiri", "Foto sisi kiri bangunan",
         "Samping Kiri"),
        ("Tampak Samping Kanan", "Foto sisi kanan bangunan",
         "Samping Kanan"),
        ("Tampak Belakang", "Foto bagian belakang bangunan",
         "Belakang"),
        ("Interior — Ruang Tamu", "Foto ruang tamu / living room",
         "Interior"),
        ("Interior — Dapur", "Foto area dapur",
         "Interior"),
        ("Interior — Kamar Mandi", "Foto kamar mandi utama",
         "Interior"),
        ("Interior — Kamar Tidur Utama", "Foto kamar tidur master",
         "Interior"),
        ("Lingkungan / Jalan Akses", "Foto jalan depan & lingkungan",
         "Depan"),
        ("Plafon / Atap (kondisi)", "Foto kondisi plafon atau atap",
         "Atas"),
        ("Carport / Garasi", "Foto area parkir",
         "Depan"),
        ("Taman / Halaman Belakang", "Foto taman atau halaman",
         "Belakang"),
        ("Sertifikat / Surat Tanah", "Foto/scan sertifikat hak",
         "-"),
        ("IMB / PBG", "Foto/scan IMB atau PBG",
         "-"),
        ("Denah / Site Plan", "Denah bangunan (jika ada)",
         "-"),
        ("Lain-lain", "Foto tambahan jika diperlukan",
         "-"),
    ]

    for i, (kategori, caption, arah) in enumerate(foto_wajib):
        r = 6 + i
        wsF.row_dimensions[r].height = 22
        label(wsF, r, 2, str(i + 1), bold=False)
        input_cell(wsF, r, 3, kategori)
        input_cell(wsF, r, 4, caption)
        input_cell(wsF, r, 5, "2026-05-10", fmt="dd/mm/yyyy")
        input_cell(wsF, r, 6, arah)
        input_cell(wsF, r, 7, "",
                   comment="Paste hyperlink foto atau nama file di folder foto.")

    # Section catatan inspeksi
    set_section(wsF, 24, 2, 7, "CATATAN INSPEKSI LAPANGAN")

    catatan_fields = [
        (25, "Tanggal Inspeksi",       "10/05/2026"),
        (26, "Waktu Inspeksi",         "10:30 WIB"),
        (27, "Cuaca Saat Inspeksi",    "Cerah"),
        (28, "Penilai Inspeksi",       "Ir. Budi Santoso, MAPPI (Cert)"),
        (29, "Pendamping di Lokasi",   "Pemilik / Perwakilan Bank"),
        (30, "Akses ke Lokasi",        "Bisa diakses kendaraan roda 4"),
    ]
    for r, lab, val in catatan_fields:
        label(wsF, r, 2, lab)
        wsF.merge_cells(start_row=r, start_column=3, end_row=r, end_column=5)
        input_cell(wsF, r, 3, val)

    set_section(wsF, 32, 2, 7, "CATATAN KONDISI KHUSUS (NARATIF)")
    wsF.merge_cells("B33:G38")
    c = wsF.cell(row=33, column=2,
        value="[Isikan catatan kondisi khusus yang ditemui saat inspeksi, "
              "misalnya: keretakan struktural, rembesan air, kerusakan atap, "
              "modifikasi tanpa izin, perbedaan luas aktual vs sertifikat, dll.]")
    c.font = font_normal
    c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    from openpyxl.styles import PatternFill
    c.fill = PatternFill("solid", fgColor="FFF2CC")

    # Checklist kelengkapan foto
    set_section(wsF, 40, 2, 7, "CHECKLIST KELENGKAPAN FOTO (OTOMATIS)")
    label(wsF, 41, 2, "Jumlah foto terisi")
    formula_cell(wsF, 41, 3,
        '=COUNTA(G6:G21)',
        fmt='#,##0')
    label(wsF, 42, 2, "Minimum foto SPI (8)")
    formula_cell(wsF, 42, 3, '=8')
    label(wsF, 43, 2, "Status Kelengkapan")
    from openpyxl.styles import Font as Fnt
    c = wsF.cell(row=43, column=3,
        value='=IF(C41>=C42,"LENGKAP","BELUM LENGKAP — Tambah "&(C42-C41)&" foto")')
    c.font = Fnt(name="Calibri", size=10, bold=True, color="1F4E78")
    c.fill = PatternFill("solid", fgColor="C6E0B4")

    return wsF
