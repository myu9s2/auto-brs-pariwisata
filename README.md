# 📊 BPS Automated Statistical Report Generation System (BRS)

Sistem Otomatisasi Penyusunan Laporan Statistik resmi Badan Pusat Statistik (BPS) Kota Tasikmalaya untuk **Berita Resmi Statistik (BRS) Pariwisata: Tingkat Penghunian Kamar (TPK) & Rata-rata Lama Menginap Tamu (RLMT)**.

Sistem dibangun berdasarkan spesifikasi lengkap yang telah disusun:
- **SRS v1.0** (`SRS_v1_Automated_Statistical_Report_BPS.docx`)
- **Use Case Specification v1.0** (`Use_Case_Specification_v1_Automated_Statistical_Report_BPS.docx`)
- **Data Model & ERD v1.0** (`Data_Model_ERD_v1_Automated_Statistical_Report_BPS.docx`)
- **Data Flow Diagram (DFD) v1.0** (`DFD_v1_Automated_Statistical_Report_BPS.docx`)
- **Activity Diagram Specification v1.0** (`Activity_Diagram_Specification_v1_Automated_Statistical_Report_BPS.docx`)
- **Component & Module Architecture v1.0** (`Component_Module_Architecture_v1_Automated_Statistical_Report_BPS.docx`)
- **Data Contract Specification (FactJSON & ContentPlan)** (`Data_Contract_Specification_v1_FactJSON_ContentPlan_BPS.docx`)
- **Template Layout Resmi**: `BRS Pariwisata Juli Rilis 1 September 2026.pptx`
- **Sumber Data Input**: unggah berkas Excel melalui dashboard atau atur `data.local_tpk_file` di `config.json`.

---

## 🏛️ Arsitektur & Struktur Direktori

Sistem mengadopsi arsitektur berlapis (*Layered Architecture*) modular dan *provider-agnostic*:

```
f:/Project/BRS/
├── app/
│   ├── api/
│   │   └── server.py             # REST API FastAPI (Upload, Run Pipeline, Edit, Re-verify, Export)
│   ├── orchestration/
│   │   └── report_orchestrator.py # Orkestrasi 8 proses end-to-end (P1 - P8)
│   └── ui/
│       ├── index.html            # Web Dashboard interaktif resmi BPS
│       ├── index.css             # Vanilla CSS design system (Navy/Cyan BPS theme, Dark/Light mode)
│       └── app.js                # Frontend client logic & visualisasi Chart.js
├── domain/
│   ├── ingestion/
│   │   └── excel_parser.py       # Parser spreadsheet BPS dengan pencatatan cell provenance
│   ├── validation/
│   │   └── validator.py          # Validasi skema, tipe data, rentang nilai statistik [0-100%]
│   ├── normalization/
│   │   └── period_parser.py      # Normalisasi label periode ('Juli 2026' <-> '2026-07', T-1, T-12)
│   ├── historical/
│   │   └── repository.py         # Historical Repository SQLite terindeks, deduplikasi & upsert
│   ├── statistics/
│   │   └── statistical_engine.py # Statistical Engine deterministik (MoM, YoY, arah, selisih)
│   ├── facts/
│   │   └── fact_builder.py       # Pembentuk FactJSON terstandar dengan provenance lengkap
│   ├── insights/
│   │   └── insight_engine.py     # Insight Selection Engine (dinamika utama, segmen, durasi)
│   ├── planning/
│   │   └── content_planner.py    # Macro Content Planner untuk cover, bullets, & paragraf analisis
│   ├── nlg/
│   │   └── nlg_adapter.py        # NLG Bahasa Indonesia resmi BPS (Template & opsional Gemini API)
│   └── verification/
│       ├── claim_extractor.py    # Ekstraktor klaim numerik & arah perubahan (bebas false-positive tahun)
│       └── verification_engine.py# Quality Gate: Verifikasi klaim terhadap FactJSON & auto-repair
├── reporting/
│   ├── workspace/
│   │   └── workspace_manager.py  # Pengelola workspace laporan, revisi, & human-in-the-loop review
│   ├── template_mapping/
│   │   └── template_mapper.py    # Pemetaan field laporan ke elemen template presentasi
│   └── export/
│       └── presentation_adapter.py # Populasi PowerPoint (.pptx) resmi & generator grafik tren
├── schemas/
│   ├── contracts.py              # Pydantic schemas (FactJSON, ContentPlan, Claim, ReportObject)
│   └── __init__.py
├── tests/
│   └── test_end_to_end.py        # Unit & Integration test suite otomatis
├── outputs/                      # Direktori output (.pptx terisi, chart .png)
├── main.py                       # Entrypoint aplikasi server
└── requirements.txt              # Dependensi Python
```

---

## ⚡ Alur Proses 8 Tahap (P1 - P8)

1. **P1 — Ingestion & Validation**: Membaca file Excel (`TPK.xlsx` atau sheet bulanan baru), memvalidasi kelengkapan, tipe data, dan rentang nilai numerik tanpa silent correction.
2. **P2 — Historical Data Management**: Menormalisasi observasi ke format kanonikal dan menyimpannya ke `HistoricalRepository` SQLite dengan pencatatan audit provenance (sheet asal dan alamat sel).
3. **P3 — Statistical Analysis**: Mengambil periode berjalan ($T$), bulan sebelumnya ($T-1$ MoM), dan tahun sebelumnya ($T-12$ YoY), lalu menghitung perubahan persentase/poin secara deterministik tanpa LLM.
4. **P4 — Fact Construction**: Mengonversi hasil perhitungan ke objek `FactJSON` terstandarisasi lengkap dengan audit formula dan referensi sel.
5. **P5 — Insight Selection & Content Planning**: Menyaring insight prioritas dan menyusun `ContentPlan` terstruktur dengan batasan generasi.
6. **P6 — Narrative Generation (NLG)**: Menghasilkan narasi Bahasa Indonesia formal dengan gaya resmi statistik BPS (didukung integrasi Gemini API dengan fallback deterministik).
7. **P7 — Factuality Verification & Quality Gate**: Mengekstrak seluruh klaim angka dan arah perubahan, mencocokkannya dengan `FactJSON`. Jika klaim tidak didukung fakta, sistem menahan laporan pada status review.
8. **P8 — Presentation Generation & Export**: Memetakan teks terverifikasi, tabel statistik, dan grafik tren langsung ke dalam template `BRS Pariwisata Juli Rilis 1 September 2026.pptx` dan mengekspor file presentasi siap rilis.

---

## 🤖 Model AI dan Metode Analitis

| Komponen | Spesifikasi |
|---|---|
| Penyedia | Google Gemini API |
| Model generatif | `gemini-2.5-flash` |
| SDK Python | `google-genai==2.25.0` |
| Fungsi model | Generasi narasi analitis berbahasa Indonesia pada mode **Best / rekomendasi AI** |
| Konfigurasi akses | Variabel lingkungan `GEMINI_API_KEY` |
| Mode bawaan | `default`, menggunakan template narasi deterministik tanpa memanggil model AI |

Komponen lain dalam pipeline bukan model machine learning atau LLM:

| Tahap | Metode yang digunakan | Model AI? |
|---|---|---|
| Ekstraksi data Excel | Parser berbasis aturan untuk membaca struktur TPK/RLMT, mengenali periode dan kategori, lalu mencatat asal sheet/sel | Tidak |
| Statistik dan pembentukan fakta | Perhitungan deterministik MoM/YoY dan pembentukan objek `FactJSON` dari observasi beserta provenance | Tidak |
| Temuan fakta (*insight*) | Aturan pada `InsightEngine`, misalnya dinamika TPK total, perbandingan hotel bintang/nonbintang, dan profil RLMT | Tidak |
| Pemeringkatan insight | Kategori dan prioritas `high`/`medium` ditetapkan oleh aturan kode; bukan hasil model ranking atau skor yang dipelajari | Tidak |
| Data-to-text / generasi narasi | Mode **Default** memakai template deterministik. Mode **Best** memakai Gemini jika API key tersedia; jika tidak, atau panggilan gagal/tidak menghasilkan teks, digunakan generator analitis deterministik | Hanya mode Best dengan Gemini |
| Konfirmasi/verifikasi narasi | `ClaimExtractor` menggunakan pola regex untuk menemukan angka dan kata arah; `VerificationEngine` mencocokkan dukungan fakta, nilai numerik (toleransi 0,05), dan arah perubahan dengan `FactJSON` | Tidak |

Gemini hanya dipanggil untuk generasi teks pada mode **Best** ketika `GEMINI_API_KEY` tersedia. Prompt memuat konteks bagian laporan dan fakta terpilih dari `FactJSON`, serta instruksi agar tidak menambah atau mengubah angka. Hasilnya kemudian tetap melewati Quality Gate deterministik—Gemini bukan pemeriksa atau pemberi persetujuan narasi. Validasi klaim saat ini memeriksa dukungan fakta, angka, dan arah perubahan; satuan yang diekstrak belum dibandingkan sebagai pemeriksaan terpisah.

Data yang diunggah tidak digunakan untuk melatih atau melakukan fine-tuning model.

---

## 🚀 Panduan Menjalankan Aplikasi

### 1. Prasyarat
- Python 3.12+
- Virtual Environment dan dependensi dari `requirements.txt`

Jika virtual environment belum tersedia, siapkan sekali dari folder proyek:

```powershell
py -3 -m venv .venv
.venv\Scripts\python.exe -m pip install -r requirements.txt
```

### 2. Konfigurasi Lokal per Komputer
Setiap komputer menggunakan `config.json` lokalnya sendiri. Buat dari contoh:

```powershell
Copy-Item config.example.json config.json
```

Edit `config.json` sesuai lokasi file dan kredensial komputer tersebut. File ini diabaikan Git karena dapat berisi pengaturan privat; jangan mengunggah file kredensial Service Account ke repository.
Jika pengaturan diubah saat server berjalan, mulai ulang server agar konfigurasi dan kredensial baru dimuat.
Database lokal, berkas unggahan, hasil ekspor, dan data sumber Excel juga tidak dimasukkan ke repository.

| Pengaturan | Isi |
|---|---|
| `google_cloud.service_account_key_file` | Path file JSON kredensial Google Service Account milik unit/pegawai, misalnya `credentials/service_account.json`. Path relatif dihitung dari folder proyek; path absolut juga didukung. Tidak ada akun atau kredensial pribadi yang menjadi default aplikasi. |
| `google_cloud.spreadsheet_id` | ID spreadsheet tujuan atau URL Google Sheets lengkap. Sistem memilih spreadsheet berdasarkan **ID** (bagian setelah `/spreadsheets/d/`), bukan nama file, karena nama bisa sama. Spreadsheet harus sudah ada dan dibagikan dengan email Service Account sebagai Editor. |
| `data.local_tpk_file` | Path file Excel yang dipakai tombol **Muat Ulang TPK.xlsx Lokal**. Dapat berupa path relatif dari folder proyek atau path absolut. Upload melalui browser tetap memilih file langsung dari komputer pengguna. |
| `report.template_pptx` | Path template PowerPoint lokal yang digunakan untuk membuat presentasi. |
| `gemini.api_key` | Opsional; API key Gemini lokal untuk narasi mode Best. Variabel lingkungan `GEMINI_API_KEY` jika tersedia akan diprioritaskan. |

Integrasi Google saat ini menggunakan **Service Account**, bukan login OAuth interaktif ke akun Google masing-masing pegawai. Siapkan Service Account organisasi atau Service Account tersendiri, aktifkan Google Sheets API dan Google Drive API pada proyek Google Cloud-nya, simpan file JSON secara lokal, lalu bagikan spreadsheet tujuan dengan alamat email Service Account. Kredensial tetap berada di komputer pengguna dan tidak perlu memakai akun pribadi pengembang.

Contoh: bila URL spreadsheet adalah `https://docs.google.com/spreadsheets/d/1ContohIDSpreadsheet/edit`, isi `spreadsheet_id` dengan URL tersebut atau hanya `1ContohIDSpreadsheet`. Jangan mengandalkan nama spreadsheet untuk pemilihan otomatis.

### 3. Menjalankan Web Dashboard & API Server
Setelah konfigurasi lokal siap, gunakan shortcut:

- Klik dua kali `Jalankan BRS.bat` untuk menyalakan server. Browser akan terbuka otomatis setelah dashboard siap.
- Klik dua kali `Matikan BRS.bat` untuk mematikan server yang dijalankan shortcut tersebut.
- Jika ingin akses dari Desktop, klik kanan file `.bat` lalu pilih **Send to > Desktop (create shortcut)**.

Shortcut mengharuskan `.venv` dan dependensi sudah tersedia. Jika BRS sudah aktif di port 8000, tombol jalankan hanya membuka browser; tombol matikan tidak menghentikan proses yang dijalankan dari luar shortcut. Jika memilih menjalankan melalui terminal, gunakan:

```powershell
.venv\Scripts\python.exe main.py
```

Aplikasi akan aktif pada:
- **Web Dashboard**: [http://127.0.0.1:8000](http://127.0.0.1:8000)
- **API Swagger Docs**: [http://127.0.0.1:8000/docs](http://127.0.0.1:8000/docs)

### 4. Menjalankan Test Suite Otomatis
Jalankan seluruh tes dari folder proyek:

```powershell
.venv\Scripts\python.exe -m unittest discover -s tests -p "test_*.py"
```

---

## 🖥️ Fitur Web Dashboard

1. **Tab 1: Ingestion & Histori Data**
   - Drag & drop upload file Excel baru.
   - Riwayat unggahan menyediakan aksi hapus file mentah tersimpan; observasi yang sudah diimpor tetap tersimpan.
   - Tabel observasi historis dengan live filter berdasarkan periode dan indikator (TPK/RLMT).
   - Tag provenance menampilkan sheet dan koordinat sel asal data.

2. **Tab 2: Statistik & FactJSON**
   - Pemilihan periode rilis laporan (misal: Juli 2026).
   - Kartu metrik utama (TPK Total, Hotel Bintang, Hotel Nonbintang, RLMT) dengan indikator MoM/YoY.
   - Grafik interaktif tren 13 bulan Chart.js.
   - Tabel katalog `FactJSON` yang dapat diexport langsung.

3. **Tab 3: Insight & Content Plan**
   - Temuan analitis prioritas tinggi hasil saringan `InsightEngine`.
   - Rencana makro setiap bagian laporan beserta batasan klaim.

4. **Tab 4: Narasi & Verifikasi Klaim (Quality Gate)**
   - Tampilan narasi resmi Bahasa Indonesia dengan chip interaktif untuk setiap klaim numerik.
   - Klik pada chip klaim untuk melihat detail verifikasi (pemeriksaan nilai, arah, satuan, dan bukti fakta pendukung).
   - Fitur edit teks *Human-in-the-Loop* dengan tombol verifikasi ulang real-time.
   - Tombol persetujuan dan finalisasi laporan.

5. **Tab 5: Presentasi & Export Deck**
   - Pratinjau visual 4 slide presentasi BRS resmi:
     - Slide 1: Cover, Nomor Rilis, dan Ringkasan Utama.
     - Slide 2: Analisis TPK & Poin-poin Perkembangan Utama.
     - Slide 3: Tabel 1 TPK, Tabel 2 RLMT, dan Infografis.
     - Slide 4: Kontak Resmi & Pelayanan Statistik Terpadu (PST).
   - Tombol satu klik: **Unduh File PowerPoint (.pptx)** terisi dan **Export ReportObject (.json)**.

---

## 📐 Verifikasi Data & Ground Truth (Juli 2026)

| Indikator / Klasifikasi | Juli 2025 ($T-12$) | Juni 2026 ($T-1$) | Juli 2026 ($T$) | Perubahan YoY (poin) | Perubahan MoM (poin) | Arah MoM |
|---|---|---|---|---|---|---|
| **TPK Total** | 34,14% | 44,85% | 39,94% | +5,80 | -4,91 | Turun |
| **TPK Hotel Bintang** | 48,15% | 63,22% | 54,94% | +6,79 | -8,28 | Turun |
| **TPK Hotel Nonbintang** | 18,31% | 24,99% | 23,73% | +5,42 | -1,26 | Turun |
| **RLMT Total** | 1,08 malam | 1,18 malam | 1,16 malam | +0,08 | -0,02 | Lebih singkat |
| **RLMT Tamu Asing** | 1,71 malam | 2,18 malam | 1,88 malam | +0,17 | -0,30 | Lebih singkat |
| **RLMT Tamu Indonesia**| 1,08 malam | 1,18 malam | 1,16 malam | +0,08 | -0,02 | Lebih singkat |

Semua angka di atas cocok 100% dengan dokumen acuan `BRS Pariwisata Juli Rilis 1 September 2026.pptx` dan telah tervalidasi secara deterministik.

---

## 🔄 Alur Kerja Multi-Bulan & Integrasi Google Workspace (Sheets & Slides)

Sistem dirancang untuk digunakan pada bulan-bulan selanjutnya (Agustus 2026, September 2026, dst.) secara berkelanjutan:

### 1. Siklus Rilis Bulanan Baru
1. **Upload Bahan Bulanan**: Pengguna mengunggah berkas Excel survei bulanan baru (misal data Agustus 2026).
2. **Auto-Detection Periode**: Sistem membaca berkas, mendeteksi periode terbaru, dan menyinkronkan data dengan database historis SQLite.
3. **Penyusunan Deterministik**: Sistem secara otomatis menentukan $T$ (bulan berjalan), $T-1$ (MoM), dan $T-12$ (YoY), menghitung indikator, menyusun `FactJSON`, membuat draf narasi BPS, dan menjalankan quality gate verifikasi klaim 100%.

### 2. Integrasi Google Sheets & Google Slides (Auto-Refresh)
Alih-alih menyalin angka secara manual, sistem mengekspor laporan ke Google Sheets dengan **koordinat sel permanen** yang telah dipetakan untuk ditautkan ke Google Slides:

#### Kamus Pemetaan Sel:
| Target Slide | Elemen Presentasi | Nama Sheet | Alamat Sel / Range | Petunjuk Google Slides |
| :--- | :--- | :--- | :--- | :--- |
| **Slide 1** | Judul, nomor, tanggal, wilayah, headline | `Slide_1_Cover` | `B3:B9` | Copy sel yang diperlukan -> Paste di Slide 1 -> *Link to spreadsheet* |
| **Slide 2** | Poin Ringkasan Eksekutif (semua poin tanpa numbering dalam satu sel, dipisahkan baris) | `Slide_2_Ringkasan` | `B4` | Copy sel B4 -> Paste di Slide 2 -> *Link to spreadsheet* |
| **Slide 3** | Narasi, tabel dan dua grafik bulanan TPK untuk 13 bulan hingga periode berjalan | `Slide_3_TPK` | Narasi `A4...`, tabel `A10:C24` dan `D10:F24`, seri Nonbintang untuk grafik Gabungan `G11:G24`, grafik di `H3` dan `H24` | Grafik Gabungan berisi seri Total, Bintang, dan Nonbintang dengan legenda; grafik Bintang berisi seri Bintang saja. Semua menampilkan 13 titik bulanan, marker, dan label nilai |
| **Slide 4** | Tabel TPK dan RLMT | `Slide_4_Tabel` | TPK `A3:F7`, rentang periode TPK `G3`, RLMT `A9:F26` | Sel `G3` berisi bulan yang sama tahun sebelumnya hingga bulan/tahun berjalan, misalnya `Juli 2025 - Juli 2026`; nilai data yang tidak tersedia ditampilkan sebagai `-` |
| **Slide 4** | Narasi RLMT (dua paragraf, satu paragraf per sel) | `Slide_4_Tabel` | `A29`, `A30` | Hubungkan masing-masing sel ke paragraf pada Slide 4 |
| **Slide 5** | Ringkasan TPK Total/Bintang dan RLMT Total/Bintang dengan selisih MoM serta indikator arah; grafik RLMT | `Slide_5_Infografis` | Ringkasan `A3:G7`, grafik di `I3` dan `I22` | Segitiga hijau menghadap atas untuk kenaikan, merah menghadap bawah untuk penurunan; grafik RLMT menampilkan marker dan label nilai |
| **Slide 6** | Informasi halaman tambahan | `Slide_6_Tambahan` | `A3:B7` | Konten halaman tambahan |
| **Slide 7** | Penutup dan sumber | `Slide_7_Penutup` | `A3:B5` | Konten penutup |

Workbook ekspor berisi tepat tujuh sheet, satu untuk setiap slide. Data sumber chart ditempatkan di sheet slide terkait, bukan di sheet tambahan.
Semua grafik TPK dan RLMT menampilkan marker pada tiap titik dan label nilai di atasnya. Rentang sumbu Y diberi ruang dinamis di atas nilai maksimum agar label tidak terpotong, baik pada workbook maupun chart yang disinkronkan ke Google Sheets.

#### Keunggulan untuk Bulan Berikutnya:
- Tautan di Google Slides **hanya perlu dibuat satu kali** pada awal setup.
- Pada bulan-bulan berikutnya (misal Agustus, September): Cukup upload file mentah baru ke sistem -> Buka Google Slides -> Muncul tombol **"Update" (Perbarui)** di pojok setiap tabel dan narasi -> Klik 1 kali, seluruh slide presentasi langsung terbarui secara instan dengan angka dan narasi terverifikasi!
