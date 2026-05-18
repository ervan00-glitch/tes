"""
Tambah Sheet 10_ANALISIS_HBU ke workbook yang sudah ada
"""

def create_hbu_sheet(wb, set_title, set_section, label, input_cell, 
                     formula_cell, result_cell, add_dv, fill_subhdr, 
                     font_subhdr, align_center, border_thin, font_small,
                     font_normal, FMT_PCT, Alignment):
    wsH = wb.create_sheet("10_ANALISIS_HBU")
    wsH.sheet_view.showGridLines = False
    for col, w in zip("ABCDEF", [3, 36, 28, 20, 20, 36]):
        wsH.column_dimensions[col].width = w

    set_title(wsH, 2, 2, 6,
              "ANALISIS HIGHEST & BEST USE (HBU) — SPI 101 / PPPI 1", height=28)

    # Pengantar
    wsH.merge_cells("B3:F3")
    c = wsH.cell(row=3, column=2,
        value="Analisis HBU wajib dilakukan untuk menyimpulkan bahwa penggunaan "
              "properti saat ini merupakan penggunaan tertinggi dan terbaik (SPI 101.20).")
    c.font = font_small
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    # ================================================================
    # UJI 1: LEGALLY PERMISSIBLE (Secara Legal Dimungkinkan)
    # ================================================================
    set_section(wsH, 5, 2, 6, "UJI 1: SECARA LEGAL DIMUNGKINKAN (Legally Permissible)")

    legal_items = [
        (6, "Peruntukan RTRW/RDTR",
            "Perumahan / Residential",
            "Sesuai / Tidak Sesuai",
            "Cek Perda RTRW & RDTR setempat; zona kuning = perumahan."),
        (7, "KDB Maksimal (%)",
            "60%",
            "Memenuhi / Melebihi",
            "KDB = Luas Lantai Dasar / Luas Tanah. Cek IMB/PBG."),
        (8, "KLB Maksimal",
            "1.2",
            "Memenuhi / Melebihi",
            "KLB = Total Luas Bgn / Luas Tanah."),
        (9, "GSB Depan (m)",
            "3",
            "Memenuhi / Melebihi",
            "Garis Sempadan Bangunan dari as jalan."),
        (10, "Ketinggian Max (lantai)",
            "3",
            "Memenuhi / Melebihi",
            "Batasan jumlah lantai dari Pemda."),
        (11, "Status IMB/PBG",
            "Ada & Sesuai",
            "Ada / Tidak Ada",
            "Verifikasi nomor PBG dan kesesuaian."),
        (12, "Encumbrance / Pembebanan",
            "Tidak ada",
            "Ada / Tidak Ada",
            "HT, Sita, Sengketa, atau beban lain."),
    ]
    for r, param, contoh, status, catatan in legal_items:
        label(wsH, r, 2, param)
        input_cell(wsH, r, 3, contoh)
        input_cell(wsH, r, 4, "Sesuai" if "Sesuai" in status else "Memenuhi")
        wsH.cell(row=r, column=6, value=catatan).font = font_small
        if "Sesuai" in status:
            add_dv(wsH, '"Sesuai,Tidak Sesuai"', f"D{r}")
        else:
            add_dv(wsH, '"Memenuhi,Melebihi,Tidak Ada"', f"D{r}")

    label(wsH, 13, 2, "KESIMPULAN UJI 1")
    result_cell(wsH, 13, 3,
        '=IF(COUNTIF(D6:D12,"Tidak Sesuai")+COUNTIF(D6:D12,"Melebihi")'
        '+COUNTIF(D6:D12,"Tidak Ada")>0,"TIDAK LOLOS","LOLOS")')

    # ================================================================
    # UJI 2: PHYSICALLY POSSIBLE (Secara Fisik Dimungkinkan)
    # ================================================================
    set_section(wsH, 15, 2, 6, "UJI 2: SECARA FISIK DIMUNGKINKAN (Physically Possible)")

    fisik_items = [
        (16, "Ukuran & Bentuk Tanah",
            "Reguler (persegi panjang)",
            "Layak / Tidak Layak",
            "Kavling reguler >60 m2 layak untuk hunian."),
        (17, "Topografi / Kontur",
            "Rata",
            "Layak / Bermasalah",
            "Kontur miring >15 derajat membutuhkan retaining wall signifikan."),
        (18, "Akses Jalan",
            "Jalan Lingkungan 5m",
            "Layak / Tidak Layak",
            "Akses kendaraan minimal 3m untuk hunian."),
        (19, "Utilitas Tersedia",
            "PLN, PDAM, Telkom",
            "Lengkap / Sebagian / Tidak Ada",
            "Minimal listrik dan air bersih."),
        (20, "Daya Dukung Tanah",
            "Baik (non-rawa)",
            "Layak / Bermasalah",
            "Rawa/bekas sawah butuh perbaikan tanah."),
        (21, "Bebas Banjir",
            "Ya",
            "Ya / Tidak",
            "Riwayat banjir mengurangi kelayakan."),
        (22, "Pencemaran Lingkungan",
            "Tidak ada",
            "Bebas / Tercemar",
            "Dekat TPA/industri: potensi pencemaran."),
    ]
    for r, param, contoh, status, catatan in fisik_items:
        label(wsH, r, 2, param)
        input_cell(wsH, r, 3, contoh)
        first_opt = status.split(" / ")[0]
        input_cell(wsH, r, 4, first_opt)
        wsH.cell(row=r, column=6, value=catatan).font = font_small
        dv_list = '"' + ','.join(s.strip() for s in status.split("/")) + '"'
        add_dv(wsH, dv_list, f"D{r}")

    label(wsH, 23, 2, "KESIMPULAN UJI 2")
    result_cell(wsH, 23, 3,
        '=IF(COUNTIF(D16:D22,"Tidak Layak")+COUNTIF(D16:D22,"Bermasalah")'
        '+COUNTIF(D16:D22,"Tidak Ada")+COUNTIF(D16:D22,"Tidak")'
        '+COUNTIF(D16:D22,"Tercemar")>0,"TIDAK LOLOS","LOLOS")')

    # ================================================================
    # UJI 3: FINANCIALLY FEASIBLE (Secara Keuangan Layak)
    # ================================================================
    set_section(wsH, 25, 2, 6,
               "UJI 3: SECARA KEUANGAN LAYAK (Financially Feasible)")

    label(wsH, 26, 2, "Nilai Tanah Kosong (as if vacant)")
    formula_cell(wsH, 26, 3,
        "='06_NILAI_TANAH'!C12*'02_DATA_OBJEK'!C7", fmt='_-"Rp"* #,##0_-')

    label(wsH, 27, 2, "Biaya Bangun Bangunan Saat Ini (RCN)")
    formula_cell(wsH, 27, 3, "='05_BIAYA_RCN'!C14", fmt='_-"Rp"* #,##0_-')

    label(wsH, 28, 2, "Total Investasi (Tanah + RCN)")
    formula_cell(wsH, 28, 3, '=C26+C27', fmt='_-"Rp"* #,##0_-')

    label(wsH, 29, 2, "Nilai Properti Saat Ini (Market Value)")
    formula_cell(wsH, 29, 3, "='07_REKONSILIASI'!C10", fmt='_-"Rp"* #,##0_-')

    label(wsH, 30, 2, "Residual / Keuntungan (%)")
    formula_cell(wsH, 30, 3, '=IFERROR((C29-C28)/C28,0)', fmt=FMT_PCT)

    label(wsH, 31, 2, "KESIMPULAN UJI 3")
    result_cell(wsH, 31, 3,
        '=IF(C30>0,"LOLOS — Residual Positif "&TEXT(C30,"0.0%"),'
        '"TIDAK LOLOS — Residual Negatif")')

    # ================================================================
    # UJI 4: MAXIMALLY PRODUCTIVE (Penggunaan yang Menghasilkan Nilai Maks)
    # ================================================================
    set_section(wsH, 33, 2, 6,
               "UJI 4: PENGGUNAAN PALING PRODUKTIF (Maximally Productive)")

    label(wsH, 34, 2, "Penggunaan Saat Ini")
    input_cell(wsH, 34, 3, "Rumah Tinggal 2 Lantai")

    label(wsH, 35, 2, "Alternatif Penggunaan Lain")
    input_cell(wsH, 35, 3, "Kos-kosan / Ruko",
               comment="Isi alternatif penggunaan yang lolos Uji 1-3.")

    label(wsH, 36, 2, "Estimasi Nilai jika Alternatif")
    input_cell(wsH, 36, 3, None, fmt='_-"Rp"* #,##0_-',
               comment="Estimasi nilai pasar jika digunakan alternatif.")

    label(wsH, 37, 2, "Perbandingan (Saat Ini vs Alternatif)")
    formula_cell(wsH, 37, 3,
        '=IF(C36="","-",IF(C29>=C36,'
        '"PENGGUNAAN SAAT INI LEBIH PRODUKTIF",'
        '"ALTERNATIF LEBIH PRODUKTIF — Pertimbangkan"))')

    label(wsH, 39, 2, "KESIMPULAN UJI 4")
    input_cell(wsH, 39, 3,
        "Penggunaan saat ini (Rumah Tinggal) merupakan penggunaan paling produktif.",
        comment="Kesimpulan narrative oleh Penilai.")

    # ================================================================
    # KESIMPULAN AKHIR HBU
    # ================================================================
    set_section(wsH, 41, 2, 6, "KESIMPULAN AKHIR ANALISIS HBU")

    label(wsH, 42, 2, "Uji 1 — Legal")
    formula_cell(wsH, 42, 3, '=C13')
    label(wsH, 43, 2, "Uji 2 — Fisik")
    formula_cell(wsH, 43, 3, '=C23')
    label(wsH, 44, 2, "Uji 3 — Keuangan")
    formula_cell(wsH, 44, 3, '=C31')
    label(wsH, 45, 2, "Uji 4 — Produktivitas Maks")
    formula_cell(wsH, 45, 3, '=C39')

    label(wsH, 47, 2, "KESIMPULAN HBU FINAL")
    result_cell(wsH, 47, 3,
        '=IF(AND(LEFT(C42,5)="LOLOS",LEFT(C43,5)="LOLOS",'
        'LEFT(C44,5)="LOLOS"),'
        '"HBU = Penggunaan Saat Ini (Rumah Tinggal) — VALID",'
        '"HBU TIDAK TERPENUHI — Review Penggunaan")')

    wsH.merge_cells("C47:F47")

    return wsH
