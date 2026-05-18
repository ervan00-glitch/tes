# RESIDENTIAL PROPERTY APPRAISAL TOOLKIT

**Dokumen Teknis Implementasi Excel — Patuh SPI (KPUP & KPI 2018 + Amandemen)**
*Disusun sebagai panduan instruksional MAPPI untuk objek Rumah Tinggal / Kavling Hunian*

---

## STRUKTUR WORKBOOK (SHEET MAP)

| Sheet | Nama | Fungsi |
|-------|------|--------|
| 01 | `COVER` | Identitas penilai, tanggal penilaian, klien, tujuan, dasar nilai |
| 02 | `DATA_OBJEK` | Form data fisik, legalitas, dan faktor mikro |
| 03 | `CHECKLIST_BGN` | Checklist spesifikasi interior/eksterior |
| 04 | `PASAR_ADJ` | Engine Pendekatan Data Pasar (3 pembanding) |
| 05 | `BIAYA_RCN` | Engine Pendekatan Biaya (RCN + Depresiasi) |
| 06 | `NILAI_TANAH` | Indikasi nilai tanah (pembanding kavling kosong) |
| 07 | `REKONSILIASI` | Pembobotan final & kesimpulan nilai |
| 08 | `LOOKUP` | Master tabel referensi (dipakai semua sheet) |

---

## 1. FORM DATA FISIK & LEGALITAS RESIDENSIAL

### 1.1 Sheet `DATA_OBJEK` — Struktur Kolom

| Sel | Field | Tipe Input | Contoh |
|-----|-------|------------|--------|
| C5  | Alamat Objek | Text | Jl. Melati No. 12, Bekasi |
| C6  | Titik Koordinat | Text | -6.2456, 106.9921 |
| C7  | Luas Tanah (m²) | Number | 120 |
| C8  | Luas Bangunan (m²) | Number | 95 |
| C9  | Jumlah Lantai | Number | 2 |
| C10 | Tahun Dibangun | Number (YYYY) | 2012 |
| C11 | Tahun Renovasi Terakhir | Number (YYYY) | 2020 |
| C12 | Tanggal Penilaian | Date | 13/05/2026 |

### 1.2 Blok Legalitas (C15:C22)

| Sel | Field | Data Validation / List |
|-----|-------|------------------------|
| C15 | Status Hak | `SHM / HGB / HPL / Girik / AJB` |
| C16 | Nomor Sertifikat | Text |
| C17 | Tanggal Terbit | Date |
| C18 | Tanggal Berakhir Hak | Date (hanya HGB/HPL) |
| C19 | **Sisa Umur Hak (tahun)** | **Formula** — lihat di bawah |
| C20 | Status IMB/PBG | `Ada & Sesuai / Ada Tidak Sesuai / Tidak Ada` |
| C21 | Luas IMB (m²) | Number |
| C22 | **Flag Kesesuaian Fisik vs IMB** | **Formula** — lihat di bawah |

**Formula Sisa Umur Hak (C19):**
```excel
=IF(OR(C15="SHM",C15="Girik"),"Tidak Terbatas",
   IF(C18="","-",
      MAX(0, DATEDIF(C12,C18,"Y"))))
```

**Formula Kesesuaian Fisik vs IMB (C22):**
```excel
=IF(C20="Tidak Ada","Perlu Pemutihan / Penyesuaian Nilai",
   IF(ABS(C8-C21)/C21>0.1,
      "TIDAK SESUAI — Selisih "&TEXT((C8-C21)/C21,"0.0%"),
      "SESUAI"))
```
> *Toleransi 10% mengacu praktik umum MAPPI; selisih >10% memicu penyesuaian legal pada pendekatan pasar.*

### 1.3 Blok Faktor Mikro Residensial (C25:C34)

Gunakan skoring 1–5 per faktor agar dapat di-agregat ke dalam *Locational Adjustment Index* (LAI).

| Sel | Faktor | Skala Input | Bobot |
|-----|--------|-------------|-------|
| C25 | Lebar Jalan Akses / ROW (m) | Number | — |
| C26 | Tipe Akses | `Jalan Utama / Jalan Lingkungan / Gang / Buntu` | 25% |
| C27 | Bebas Banjir | `Ya / Pernah 1x / Rutin` | 20% |
| C28 | Posisi Tusuk Sate | `Tidak / Ya` | 10% |
| C29 | Jarak ke SUTET (m) | Number | 10% |
| C30 | Jarak ke Kuburan (m) | Number | 10% |
| C31 | Kontur Tanah | `Rata / Miring <10° / Miring >10°` | 10% |
| C32 | Elevasi vs Jalan | `Sejajar / Lebih Tinggi / Lebih Rendah` | 5% |
| C33 | Hunian Sekitar | `Homogen Setara / Campur / Kumuh` | 10% |
| C34 | **LAI (0–1.00)** | **Formula** | — |

**Formula ROW Class (helper di D25):**
```excel
=IF(C25<4,"Sempit",IF(C25<=6,"Sedang","Lebar"))
```

**Formula LAI (C34) — skala 0.80–1.10:**
```excel
=0.80
 + IF(C26="Jalan Utama",0.08,IF(C26="Jalan Lingkungan",0.05,IF(C26="Gang",0.02,0)))
 + IF(C27="Ya",0.06,IF(C27="Pernah 1x",0.03,0))
 + IF(C28="Tidak",0.03,0)
 + IF(C29>100,0.03,IF(C29>50,0.015,0))
 + IF(C30>100,0.03,IF(C30>50,0.015,0))
 + IF(C31="Rata",0.03,IF(C31="Miring <10°",0.015,0))
 + IF(C32="Sejajar",0.02,IF(C32="Lebih Tinggi",0.015,0))
 + IF(C33="Homogen Setara",0.04,IF(C33="Campur",0.02,0))
```

---

## 2. SHEET `CHECKLIST_BGN` — Spesifikasi Interior/Eksterior

Struktur checklist dibagi ke dalam **4 klaster komponen** sesuai metode depresiasi berkomponen:

### 2.1 Klaster Struktur (bobot RCN ± 35–45%)

| Elemen | Pilihan Material | Kode Mutu |
|--------|------------------|-----------|
| Pondasi | Batu kali / Beton bertulang / Tiang pancang | E/S/M |
| Kolom & Balok | Beton praktis / Beton bertulang K-225 / K-300 | E/S/M |
| Struktur Lantai | Plat bondek / Plat konvensional / Plat + waterproofing | E/S/M |

### 2.2 Klaster Arsitektur / Finishing (bobot ± 30–35%)

| Elemen | Kolom Ekonomis | Kolom Standar | Kolom Mewah |
|--------|----------------|---------------|-------------|
| Lantai | Keramik 30×30 lokal | Granit tile 60×60 | Marmer impor / parket |
| Dinding | Plester aci + cat ekonomis | Plester aci + cat acrylic | Batu alam / wallpaper premium |
| Plafon | Gypsum 9mm | Gypsum + list | Kayu solid / drop ceiling multilayer |
| Atap Penutup | Genteng beton | Genteng keramik | Genteng glazur / metal bitumen |
| Kusen | Kayu kamper / alumunium | Alumunium powder coating | Kayu jati / UPVC |

### 2.3 Klaster Utilitas & Sanitasi (bobot ± 15–20%)

| Elemen | Ekonomis | Standar | Mewah |
|--------|----------|---------|-------|
| Saniter | Closet duduk lokal | Closet merek nasional | Closet wall-hung impor |
| Air Bersih | Sumur + jet pump | PDAM + tandon 500L | PDAM + filter + tandon 1000L |
| Listrik | 1300 VA | 2200–3500 VA | ≥4400 VA + genset |
| AC | Tidak ada / 1 unit | 2–3 unit | Multi-split/VRV |

### 2.4 Klaster Eksterior & Sitework (bobot ± 5–10%)

Pagar, carport, taman, kolam, pavement, retaining wall.

**Formula Auto-Klasifikasi Kelas Bangunan (sel D50):**
```excel
=IF(COUNTIF(C40:C49,"Mewah")>=5,"Mewah",
   IF(COUNTIF(C40:C49,"Ekonomis")>=5,"Ekonomis","Standar"))
```
> Sel `D50` ini menjadi *driver* untuk lookup RCN di sheet `BIAYA_RCN`.

---

## 3. ENGINE PENDEKATAN DATA PASAR — Sheet `PASAR_ADJ`

### 3.1 Layout Tabel Adjustment

| Baris | Parameter | Kolom C (Subjek) | Kolom D (Pemb. 1) | Kolom E (Pemb. 2) | Kolom F (Pemb. 3) |
|-------|-----------|------------------|-------------------|-------------------|-------------------|
| 4 | Alamat | … | … | … | … |
| 5 | Harga Penawaran/Transaksi (Rp) | — | 1.800.000.000 | 1.950.000.000 | 1.650.000.000 |
| 6 | Sumber Data | — | Iklan / Transaksi / Broker | … | … |
| 7 | Tanggal Data | — | 01/11/2025 | 15/01/2026 | 10/03/2026 |
| 8 | Luas Tanah (m²) | 120 | 130 | 110 | 125 |
| 9 | Luas Bangunan (m²) | 95 | 100 | 90 | 98 |
| 10 | **Harga per m² Tanah (Rp)** | **Formula** | **Formula** | … | … |
| 11 | Status Hak | SHM | HGB | SHM | Girik |
| 12 | Lebar ROW (m) | 5 | 4 | 6 | 3 |
| 13 | Kondisi Bangunan | Baik | Baik | Sangat Baik | Cukup |
| 14 | Orientasi (Tusuk Sate) | Tidak | Tidak | Ya | Tidak |

### 3.2 Blok Penyesuaian (Baris 20 – 30)

Penyesuaian menggunakan **metode persentase aditif** (bukan perkalian beruntun) — sesuai praktik umum yang diajarkan di PLP MAPPI.

| Baris | Penyesuaian | Arah | Formula (Kolom D — Pembanding 1) |
|-------|-------------|------|-----------------------------------|
| 20 | Diskon Penawaran | negatif jika iklan | lihat §3.3 |
| 21 | Waktu Transaksi | positif/negatif | lihat §3.4 |
| 22 | Status Surat | positif/negatif | lihat §3.5 |
| 23 | Lokasi & ROW | positif/negatif | lihat §3.6 |
| 24 | Luas Tanah | positif/negatif | lihat §3.7 |
| 25 | Kondisi Bangunan | positif/negatif | §3.8 |
| 26 | Tusuk Sate | positif/negatif | §3.9 |
| 27 | **TOTAL ADJUSTMENT (%)** | `=SUM(D20:D26)` | |
| 28 | **Harga Terindikasi (Rp/m²)** | `=D10*(1+D27)` | |
| 29 | **Bobot Kepercayaan** | manual (mis. 40%) | |
| 30 | Kontribusi Nilai | `=D28*D29` | |

**Rekonsiliasi final (C32):**
```excel
=SUMPRODUCT(D28:F28,D29:F29)/SUM(D29:F29)
```

### 3.3 Formula Diskon Penawaran (D20)
Konvensi MAPPI: iklan/listing di-diskon 5–10% tergantung likuiditas pasar.
```excel
=IF(D6="Iklan",-7%,IF(D6="Broker",-3%,0%))
```

### 3.4 Formula Penyesuaian Waktu (D21)
Asumsikan tren apresiasi pasar residensial tercatat di `LOOKUP!$B$3` (mis. 4%/tahun).
```excel
=(LOOKUP!$B$3/12) * DATEDIF(D7,$C$12,"M")
```
> Positif karena semakin lama data → harus di-*uplift* ke tanggal penilaian.

### 3.5 Formula Penyesuaian Status Surat (D22)
Subjek di `$C$11`; pembanding di `D11`. Nilai legalitas diambil dari lookup:

Tabel `LOOKUP` (range `LOOKUP!A10:B14`):
| Status | Faktor |
|--------|--------|
| SHM    | 1.00 |
| HGB    | 0.97 |
| HPL    | 0.95 |
| AJB    | 0.90 |
| Girik  | 0.80 |

Formula:
```excel
=VLOOKUP($C$11,LOOKUP!$A$10:$B$14,2,FALSE)
 / VLOOKUP(D11,LOOKUP!$A$10:$B$14,2,FALSE) - 1
```
> Rasio (Subjek/Pembanding − 1) menghasilkan penyesuaian positif jika subjek lebih kuat legalitasnya.

### 3.6 Formula Penyesuaian Lokasi & ROW (D23)
```excel
=IF($C$12<4,-8%,IF($C$12<=6,0%,6%))
 - IF(D12<4,-8%,IF(D12<=6,0%,6%))
 + (DATA_OBJEK!$C$34 - 1) * 0.5
```
> Komponen pertama: adjustment akses jalan (ROW).
> Komponen kedua: spread LAI subjek relatif terhadap normal (×50% untuk menghindari *double counting* dengan faktor lain).

### 3.7 Formula Penyesuaian Luas Tanah (D24)
Menggunakan **Size Adjustment** non-linear (elastisitas −0.15 lazim untuk residensial menengah):
```excel
=((D8/$C$8)^-0.15) - 1
```
> Pembanding lebih besar → harga/m² biasanya lebih rendah → butuh *uplift* positif saat dibandingkan ke subjek yang lebih kecil.

### 3.8 Formula Penyesuaian Kondisi Bangunan (D25)
Tabel kondisi di `LOOKUP!A20:B24`:
| Kondisi | Faktor |
|---------|--------|
| Sangat Baik | 1.05 |
| Baik | 1.00 |
| Cukup | 0.92 |
| Kurang | 0.80 |
| Rusak Berat | 0.60 |

```excel
=VLOOKUP($C$13,LOOKUP!$A$20:$B$24,2,FALSE)
 / VLOOKUP(D13,LOOKUP!$A$20:$B$24,2,FALSE) - 1
```

### 3.9 Formula Penyesuaian Tusuk Sate (D26)
```excel
=IF($C$14=D14, 0%, IF(D14="Ya", 5%, -5%))
```
> Jika pembanding tusuk sate dan subjek tidak → pembanding lebih murah → subjek butuh adjustment positif (+5%).

---

## 4. ENGINE PENDEKATAN BIAYA — Sheet `BIAYA_RCN`

### 4.1 Input Utama

| Sel | Field | Sumber |
|-----|-------|--------|
| C5 | Luas Bangunan (m²) | = `DATA_OBJEK!C8` |
| C6 | Kelas Bangunan | = `CHECKLIST_BGN!D50` |
| C7 | Tahun Dibangun | = `DATA_OBJEK!C10` |
| C8 | Tahun Renovasi | = `DATA_OBJEK!C11` |
| C9 | Tanggal Penilaian | = `DATA_OBJEK!C12` |
| C10 | Umur Efektif (tahun) | **Formula** (§4.3) |

### 4.2 Tabel RCN Dasar — Sheet `LOOKUP!A30:D33`

*(Harga satuan per m² dalam Rupiah; kalibrasi tahunan dari survey MAPPI Komisariat setempat & SBKBG)*

| Kelas | Harga Rendah | Harga Tengah | Harga Atas |
|-------|--------------|--------------|------------|
| Ekonomis | 3.200.000 | 4.000.000 | 4.800.000 |
| Standar | 5.500.000 | 6.800.000 | 8.000.000 |
| Mewah | 9.500.000 | 12.000.000 | 16.500.000 |

**Formula RCN per m² (C13):**
```excel
=VLOOKUP(C6,LOOKUP!$A$30:$D$33,3,FALSE)
```
> Kolom ke-3 (Harga Tengah) sebagai default; penilai dapat override manual ke kolom 2 atau 4 dengan justifikasi di kolom catatan.

**Formula Total RCN Bangunan (C14):**
```excel
=C5*C13
```

### 4.3 Formula Umur Efektif (C10)

Umur efektif = umur kronologis yang disesuaikan dengan perbaikan besar (renovasi mayor mengurangi umur efektif sekitar 40–60%):
```excel
=IF(C8="",DATEDIF(DATE(C7,1,1),C9,"Y"),
      DATEDIF(DATE(C7,1,1),C9,"Y")
      - 0.5*DATEDIF(DATE(C7,1,1),DATE(C8,1,1),"Y"))
```

### 4.4 Depresiasi Fisik — Metode Garis Lurus Berkomponen

Tabel Umur Ekonomis (UE) per komponen — `LOOKUP!A40:D43`:

| Komponen | Bobot RCN | UE (tahun) |
|----------|-----------|------------|
| Struktur | 40% | 50 |
| Arsitektur / Finishing | 35% | 25 |
| Utilitas & MEP | 20% | 15 |
| Sitework / Eksterior | 5% | 20 |

**Formula Depresiasi per Komponen (baris 20–23):**
```excel
D20 =MIN(1, $C$10/VLOOKUP(A20,LOOKUP!$A$40:$C$43,3,FALSE))
D21 =MIN(1, $C$10/VLOOKUP(A21,LOOKUP!$A$40:$C$43,3,FALSE))
D22 =MIN(1, $C$10/VLOOKUP(A22,LOOKUP!$A$40:$C$43,3,FALSE))
D23 =MIN(1, $C$10/VLOOKUP(A23,LOOKUP!$A$40:$C$43,3,FALSE))
```
> `MIN(1, …)` mencegah depresiasi >100% untuk bangunan yang sudah melewati UE.

**Formula Depresiasi Tertimbang (C25):**
```excel
=SUMPRODUCT(D20:D23, VLOOKUP_RANGE_BOBOT)
```
Atau eksplisit:
```excel
=D20*0.40 + D21*0.35 + D22*0.20 + D23*0.05
```

### 4.5 Perhitungan Nilai Bangunan

| Sel | Komponen | Formula |
|-----|----------|---------|
| C27 | Depresiasi Fisik (Rp) | `=C14*C25` |
| C28 | Depresiasi Fungsional (%) | input manual (mis. 0–10%) |
| C29 | Depresiasi Fungsional (Rp) | `=C14*C28` |
| C30 | Depresiasi Ekonomis (%) | input manual (0–5%) |
| C31 | Depresiasi Ekonomis (Rp) | `=(C14-C27-C29)*C30` |
| C32 | **Nilai Bangunan** | `=C14-C27-C29-C31` |

### 4.6 Nilai Tanah + Bangunan (Indikasi Cost Approach)

| Sel | Komponen | Formula |
|-----|----------|---------|
| C35 | Luas Tanah (m²) | `=DATA_OBJEK!C7` |
| C36 | Harga Tanah per m² (dari sheet NILAI_TANAH) | `=NILAI_TANAH!C20` |
| C37 | Nilai Tanah | `=C35*C36` |
| C38 | **Indikasi Nilai Cost Approach** | `=C32+C37` |

---

## 5. REKONSILIASI NILAI — Sheet `REKONSILIASI`

| Pendekatan | Indikasi Nilai | Bobot | Nilai Tertimbang |
|------------|----------------|-------|------------------|
| Data Pasar | `=PASAR_ADJ!C32*DATA_OBJEK!C7` | 70% | `=B4*C4` |
| Biaya | `=BIAYA_RCN!C38` | 30% | `=B5*C5` |
| **NILAI PASAR (Market Value)** | | | `=SUM(D4:D5)` |

**Pembulatan akhir (SPI 106 — Pelaporan):**
```excel
=MROUND(D6, 10000000)
```
> Pembulatan ke Rp 10 juta terdekat untuk properti residensial (sesuaikan dengan besaran nilai).

---

## 6. LOOKUP TABLE (Sheet `LOOKUP`) — Ringkasan

| Range | Isi |
|-------|-----|
| `B3` | Tren apresiasi pasar tahunan (%) |
| `A10:B14` | Faktor status hak |
| `A20:B24` | Faktor kondisi bangunan |
| `A30:D33` | Tabel RCN per kelas |
| `A40:C43` | Bobot & Umur Ekonomis komponen |

---

## 7. CATATAN KEPATUHAN SPI

1. **KPUP 2 & SPI 103** — Seluruh asumsi (tren pasar, diskon penawaran, UE komponen) wajib didokumentasikan di sheet `COVER` sebagai *asumsi khusus*.
2. **SPI 201 (Penilaian untuk Tujuan Pelaporan Keuangan)** — Apabila digunakan untuk agunan, output final harus dalam konteks *Market Value* dan *Liquidation Value* (Liquidation = Market × 0.75–0.85).
3. **PPPI 3.5** — Pendekatan Biaya *tidak* dijadikan indikasi tunggal untuk rumah tinggal di pasar aktif — harus dicross-check ke Pendekatan Pasar.
4. **Total Gross Adjustment** dalam Pendekatan Pasar disarankan **≤ 25%** per pembanding. Baris validasi:
   ```excel
   =IF(SUMPRODUCT(ABS(D20:D26))>0.25,"CEK ULANG","OK")
   ```
5. **Net Adjustment** disarankan **≤ 15%** — gunakan validasi serupa di baris tersendiri.

---

## 8. URUTAN IMPLEMENTASI DI EXCEL

1. Buat sheet `LOOKUP` dan isi seluruh tabel referensi terlebih dahulu.
2. Buat sheet `DATA_OBJEK` dengan *Data Validation* (List) untuk semua field kategorikal.
3. Buat sheet `CHECKLIST_BGN` — gunakan *Conditional Formatting* per kelas (Ekonomis = hijau muda, Standar = kuning, Mewah = biru).
4. Bangun sheet `PASAR_ADJ` — kunci baris 27 dan 28 dengan *Cell Protection* agar formula tidak tertimpa.
5. Bangun sheet `BIAYA_RCN` — tambahkan chart depresiasi per komponen sebagai visualisasi.
6. Terakhir buat sheet `REKONSILIASI` dan `COVER`.
7. Simpan sebagai template `.xltx` agar dapat digunakan ulang oleh KJPP.

---

*Dokumen ini disiapkan sebagai blueprint teknis. Setiap parameter numerik (faktor status, diskon penawaran, tren pasar, UE komponen, kurva elastisitas luas) wajib dikalibrasi berkala oleh Kantor Jasa Penilai Publik (KJPP) sesuai kondisi pasar lokal dan direviu oleh Penilai Publik terdaftar MAPPI.*
