"""
Tambah Sheet 12_VBA_MACRO yang berisi kode VBA untuk di-copy paste ke Excel VBA Editor.
Juga buat file .bas terpisah yang bisa diimport langsung.
"""

VBA_CODE = '''
' =============================================================
' MODULE: mdl_GeneratePDF
' Residential Property Appraisal Toolkit - Auto PDF Generator
' Patuh SPI - MAPPI
' =============================================================
' CARA PAKAI:
' 1. Buka file .xlsm (harus format Macro-Enabled)
' 2. Tekan Alt+F11 -> Insert Module -> Paste kode ini
' 3. Jalankan: Alt+F8 -> pilih "GenerateLaporanPDF" -> Run
' 4. Atau assign ke tombol di sheet 01_COVER
' =============================================================

Option Explicit

Public Sub GenerateLaporanPDF()
    ' Main procedure: Generate PDF dari sheet-sheet utama
    
    Dim wsNames As Variant
    Dim ws As Worksheet
    Dim filePath As String
    Dim fileName As String
    Dim noLaporan As String
    Dim tglPenilaian As String
    Dim alamat As String
    Dim i As Long
    
    On Error GoTo ErrHandler
    
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    
    ' Ambil info dari Cover
    noLaporan = Trim(ThisWorkbook.Sheets("01_COVER").Range("C6").Value)
    tglPenilaian = Format(ThisWorkbook.Sheets("01_COVER").Range("C8").Value, "YYYY-MM-DD")
    alamat = Left(Trim(ThisWorkbook.Sheets("02_DATA_OBJEK").Range("C5").Value), 30)
    
    ' Bersihkan karakter illegal untuk filename
    fileName = CleanFileName("Laporan_" & noLaporan & "_" & tglPenilaian)
    
    ' Default save path = folder workbook
    filePath = ThisWorkbook.Path & Application.PathSeparator & fileName & ".pdf"
    
    ' Jika workbook belum disave, gunakan desktop
    If ThisWorkbook.Path = "" Then
        filePath = Environ("USERPROFILE") & "\\Desktop\\" & fileName & ".pdf"
    End If
    
    ' Pilih sheet yang akan di-export
    wsNames = Array("01_COVER", "02_DATA_OBJEK", "03_CHECKLIST_BGN", _
                    "04_PASAR_ADJ", "05_BIAYA_RCN", "06_NILAI_TANAH", _
                    "07_REKONSILIASI", "09_JENIS_NILAI", _
                    "10_ANALISIS_HBU", "11_FOTO_DOKUMENTASI")
    
    ' Validasi semua sheet ada
    For i = LBound(wsNames) To UBound(wsNames)
        If Not SheetExists(CStr(wsNames(i))) Then
            MsgBox "Sheet '" & wsNames(i) & "' tidak ditemukan!" & vbCrLf & _
                   "Pastikan semua sheet template tersedia.", vbExclamation
            GoTo CleanUp
        End If
    Next i
    
    ' Select semua sheet untuk export
    ThisWorkbook.Sheets(wsNames).Select
    
    ' Set print area & page setup untuk setiap sheet
    For i = LBound(wsNames) To UBound(wsNames)
        Set ws = ThisWorkbook.Sheets(CStr(wsNames(i)))
        With ws.PageSetup
            .Orientation = xlLandscape
            .FitToPagesWide = 1
            .FitToPagesTall = False
            .TopMargin = Application.CentimetersToPoints(1.5)
            .BottomMargin = Application.CentimetersToPoints(1.5)
            .LeftMargin = Application.CentimetersToPoints(1)
            .RightMargin = Application.CentimetersToPoints(1)
            .CenterHeader = "&B" & ws.Name
            .LeftFooter = "KJPP - " & noLaporan
            .RightFooter = "Halaman &P dari &N"
            .PrintTitleRows = "$2:$2"
        End With
    Next i
    
    ' Export ke PDF
    ActiveSheet.ExportAsFixedFormat _
        Type:=xlTypePDF, _
        fileName:=filePath, _
        Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, _
        IgnorePrintAreas:=False, _
        OpenAfterPublish:=True
    
    ' Kembali ke sheet Cover
    ThisWorkbook.Sheets("01_COVER").Select
    
    MsgBox "PDF berhasil di-generate!" & vbCrLf & vbCrLf & _
           "Lokasi: " & filePath & vbCrLf & _
           "Jumlah sheet: " & UBound(wsNames) - LBound(wsNames) + 1, _
           vbInformation, "Generate PDF Sukses"
    
CleanUp:
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Exit Sub
    
ErrHandler:
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    MsgBox "Error: " & Err.Description & vbCrLf & _
           "Pastikan tidak ada sheet yang di-protect atau file tidak read-only.", _
           vbCritical, "Error Generate PDF"
End Sub


Public Sub GeneratePDF_SelectedSheets()
    ' Alternatif: generate PDF hanya dari sheet yang dipilih user
    
    Dim dlg As FileDialog
    Dim filePath As String
    
    On Error GoTo ErrHandler
    
    If ActiveWindow.SelectedSheets.Count < 1 Then
        MsgBox "Pilih minimal 1 sheet terlebih dahulu (Ctrl+Click pada tab sheet).", _
               vbExclamation
        Exit Sub
    End If
    
    ' Dialog save-as
    Set dlg = Application.FileDialog(msoFileDialogSaveAs)
    With dlg
        .Title = "Simpan PDF Laporan Penilaian"
        .InitialFileName = ThisWorkbook.Path & "\\Laporan_Penilaian.pdf"
        If .Show = -1 Then
            filePath = .SelectedItems(1)
            If Right(LCase(filePath), 4) <> ".pdf" Then filePath = filePath & ".pdf"
        Else
            Exit Sub
        End If
    End With
    
    Application.ScreenUpdating = False
    
    ActiveWindow.SelectedSheets.ExportAsFixedFormat _
        Type:=xlTypePDF, _
        fileName:=filePath, _
        Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, _
        IgnorePrintAreas:=False, _
        OpenAfterPublish:=True
    
    Application.ScreenUpdating = True
    MsgBox "PDF berhasil disimpan: " & filePath, vbInformation
    Exit Sub
    
ErrHandler:
    Application.ScreenUpdating = True
    MsgBox "Error: " & Err.Description, vbCritical
End Sub


Public Sub GeneratePDF_NilaiSaja()
    ' Quick export: hanya sheet rekonsiliasi & jenis nilai
    ' (untuk keperluan surat pengantar ke bank)
    
    Dim wsNames As Variant
    Dim filePath As String
    Dim noLaporan As String
    
    On Error GoTo ErrHandler
    
    wsNames = Array("01_COVER", "07_REKONSILIASI", "09_JENIS_NILAI")
    noLaporan = Trim(ThisWorkbook.Sheets("01_COVER").Range("C6").Value)
    filePath = ThisWorkbook.Path & "\\Ringkasan_Nilai_" & _
               CleanFileName(noLaporan) & ".pdf"
    
    If ThisWorkbook.Path = "" Then
        filePath = Environ("USERPROFILE") & "\\Desktop\\Ringkasan_Nilai.pdf"
    End If
    
    Application.ScreenUpdating = False
    ThisWorkbook.Sheets(wsNames).Select
    
    ActiveSheet.ExportAsFixedFormat _
        Type:=xlTypePDF, _
        fileName:=filePath, _
        Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, _
        IgnorePrintAreas:=False, _
        OpenAfterPublish:=True
    
    ThisWorkbook.Sheets("01_COVER").Select
    Application.ScreenUpdating = True
    MsgBox "Ringkasan Nilai PDF: " & filePath, vbInformation
    Exit Sub
    
ErrHandler:
    Application.ScreenUpdating = True
    MsgBox "Error: " & Err.Description, vbCritical
End Sub


Private Function SheetExists(shName As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(shName)
    SheetExists = Not ws Is Nothing
    On Error GoTo 0
End Function


Private Function CleanFileName(rawName As String) As String
    Dim illegal As Variant
    Dim ch As Variant
    Dim result As String
    
    result = rawName
    illegal = Array("/", "\\", ":", "*", "?", """", "<", ">", "|", " ")
    
    For Each ch In illegal
        result = Replace(result, CStr(ch), "_")
    Next ch
    
    CleanFileName = result
End Function


Public Sub CreatePDFButton()
    ' Tambahkan tombol ke sheet 01_COVER (jalankan sekali saja)
    
    Dim ws As Worksheet
    Dim btn As Object
    
    Set ws = ThisWorkbook.Sheets("01_COVER")
    
    ' Hapus tombol lama jika ada
    On Error Resume Next
    ws.Buttons("btnPDF").Delete
    ws.Buttons("btnPDFRingkas").Delete
    On Error GoTo 0
    
    ' Tombol Generate Full PDF
    Set btn = ws.Buttons.Add(Left:=400, Top:=10, Width:=180, Height:=30)
    With btn
        .Name = "btnPDF"
        .Caption = "GENERATE LAPORAN PDF"
        .OnAction = "GenerateLaporanPDF"
        .Font.Bold = True
        .Font.Size = 10
    End With
    
    ' Tombol Ringkasan Nilai
    Set btn = ws.Buttons.Add(Left:=400, Top:=45, Width:=180, Height:=25)
    With btn
        .Name = "btnPDFRingkas"
        .Caption = "PDF Ringkasan Nilai"
        .OnAction = "GeneratePDF_NilaiSaja"
        .Font.Size = 9
    End With
    
    MsgBox "Tombol PDF berhasil ditambahkan di sheet 01_COVER.", vbInformation
End Sub
'''


def create_vba_sheet(wb, set_title, set_section, label, input_cell,
                     font_normal, font_small, fill_subhdr, font_subhdr,
                     align_center, border_thin, Alignment, Font):
    """Buat sheet panduan VBA dan simpan file .bas"""
    
    wsV = wb.create_sheet("12_VBA_MACRO")
    wsV.sheet_view.showGridLines = False
    for col, w in zip("ABC", [3, 110, 20]):
        wsV.column_dimensions[col].width = w

    set_title(wsV, 2, 2, 2,
              "VBA MACRO — AUTO GENERATE LAPORAN PDF", height=28)

    panduan = [
        "",
        "PETUNJUK PENGGUNAAN VBA MACRO",
        "",
        "LANGKAH SETUP (SEKALI SAJA):",
        "   1. Simpan file ini sebagai format .xlsm (Excel Macro-Enabled Workbook)",
        "   2. Tekan Alt+F11 untuk membuka VBA Editor",
        "   3. Di panel kiri, klik kanan pada VBAProject -> Insert -> Module",
        "   4. Copy-paste seluruh kode dari file 'mdl_GeneratePDF.bas' (ada di folder yang sama)",
        "   5. Tutup VBA Editor (Ctrl+Q)",
        "   6. Jalankan macro 'CreatePDFButton' sekali (Alt+F8) untuk menambahkan tombol di Cover",
        "",
        "MACRO YANG TERSEDIA:",
        "",
        "   1. GenerateLaporanPDF",
        "      - Export 10 sheet utama ke 1 file PDF",
        "      - Otomatis set landscape, fit-to-page, header/footer",
        "      - Nama file otomatis dari Nomor Laporan + Tanggal",
        "      - PDF disimpan di folder yang sama dengan file Excel",
        "",
        "   2. GeneratePDF_SelectedSheets",
        "      - Export hanya sheet yang sedang dipilih (Ctrl+Click tab)",
        "      - Muncul dialog Save As untuk memilih lokasi",
        "",
        "   3. GeneratePDF_NilaiSaja",
        "      - Quick export: Cover + Rekonsiliasi + Jenis Nilai",
        "      - Untuk keperluan surat pengantar ke bank/klien",
        "",
        "   4. CreatePDFButton",
        "      - Menambahkan 2 tombol shortcut di sheet 01_COVER",
        "      - Jalankan sekali setelah setup awal",
        "",
        "CATATAN PENTING:",
        "   - File HARUS dalam format .xlsm agar macro bisa berjalan",
        "   - Jika ada error 'Subscript out of range', pastikan semua sheet tersedia",
        "   - PDF membutuhkan printer virtual (biasanya sudah ada di Windows 10/11)",
        "   - Untuk Mac: gunakan menu File > Save As > PDF sebagai alternatif",
        "",
        "KODE VBA LENGKAP: (lihat file mdl_GeneratePDF.bas di folder yang sama)",
        "="*90,
    ]

    for i, txt in enumerate(panduan):
        c = wsV.cell(row=3 + i, column=2, value=txt)
        if txt.endswith(":") or "PETUNJUK" in txt or "MACRO" in txt:
            c.font = Font(name="Calibri", size=11, bold=True, color="1F4E78")
        elif txt.startswith("   ") and txt.strip().startswith(("1.", "2.", "3.", "4.")):
            c.font = Font(name="Calibri", size=10, bold=True)
        else:
            c.font = font_normal
        c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

    # Tulis VBA code di baris berikutnya (agar user bisa copy dari Excel juga)
    start_row = 3 + len(panduan) + 1
    wsV.cell(row=start_row, column=2,
             value="KODE VBA (copy dari sini ke VBA Editor):").font = \
        Font(name="Calibri", size=10, bold=True, color="1F4E78")
    
    vba_lines = VBA_CODE.strip().split('\n')
    for i, line in enumerate(vba_lines):
        c = wsV.cell(row=start_row + 1 + i, column=2, value=line)
        c.font = Font(name="Consolas", size=9)
        c.alignment = Alignment(horizontal="left", vertical="top")

    return wsV


def save_vba_file(output_path):
    """Simpan kode VBA sebagai file .bas yang bisa di-import ke Excel"""
    with open(output_path, 'w', encoding='utf-8') as f:
        f.write("Attribute VB_Name = \"mdl_GeneratePDF\"\n")
        f.write(VBA_CODE.strip())
    return output_path
