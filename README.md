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
- **Layout laporan**: spreadsheet tujuh sheet yang ditautkan secara manual ke Google Slides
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
│       └── google_sheets_adapter.py # Workbook laporan dan sinkronisasi langsung ke Google Sheets
├── schemas/
│   ├── contracts.py              # Pydantic schemas (FactJSON, ContentPlan, Claim, ReportObject)
│   └── __init__.py
├── tests/
│   └── test_end_to_end.py        # Unit & Integration test suite otomatis
├── outputs/                      # Aset lama; generate laporan tidak menyimpan XLSX/PPTX lokal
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
8. **P8 — Integrasi Google Sheets**: Menyusun workbook tujuh sheet di memori dan, setelah pengguna menekan sinkronisasi, memperbarui spreadsheet Google melalui Service Account. Tidak ada ekspor XLSX atau PPTX lokal.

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

### 1. Instalasi pada Komputer Baru

Siapkan Windows, Git, dan Python 3.12 atau lebih baru. Jika menggunakan Python Launcher, buka PowerShell lalu jalankan:

```powershell
git clone https://github.com/myu9s2/auto-brs-pariwisata.git
Set-Location auto-brs-pariwisata
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install --upgrade pip
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
Copy-Item config.example.json config.json
```

Jika Python 3.12 belum terpasang, pasang Python terlebih dahulu dan pastikan Python Launcher tersedia. Jika memakai versi Python 3 lain yang didukung, sesuaikan opsi versi pada `py -3.12`.

### 2. Integrasi Google Sheets

Integrasi menggunakan **Google Service Account**, bukan login interaktif ke akun Google pengguna. Persiapan dilakukan satu kali oleh pengelola Google Cloud:

1. Buat atau pilih proyek di Google Cloud Console.
2. Aktifkan **Google Sheets API** dan **Google Drive API**.
3. Buat Service Account, buat key JSON, lalu simpan key secara lokal, misalnya `credentials\brs-service-account.json`. Jangan unggah key ke GitHub atau membagikannya melalui chat.
4. Buat Google Spreadsheet kosong di Drive dan bagikan kepada alamat email Service Account dengan izin **Editor**.
5. Salin ID spreadsheet dari URL `https://docs.google.com/spreadsheets/d/ID_SPREADSHEET/edit`.
6. Isi nilai pada bagian `google_cloud` di `config.json`:

```json
{
  "google_cloud": {
    "service_account_key_file": "credentials/brs-service-account.json",
    "spreadsheet_id": "ID_SPREADSHEET",
    "drive_folder_id": ""
  }
}
```

Gabungkan nilai tersebut ke dalam konfigurasi yang sudah ada, jangan menghapus bagian lain seperti `data`, `report`, dan `bps_metadata`. Path relatif dihitung dari folder proyek. Buat spreadsheet tujuan terlebih dahulu; tombol sinkronisasi UI menggunakan spreadsheet ID yang tersimpan di konfigurasi. Setelah perubahan konfigurasi, mulai ulang server.

`gemini.api_key` bersifat opsional. Tanpa key, mode **Default** tetap dapat digunakan; mode **Best** memakai Gemini bila tersedia dan dapat menggunakan generator deterministik sebagai fallback.

Pengaturan lokal penting lainnya:

| Key | Fungsi |
|---|---|
| `data.local_tpk_file` | File Excel untuk aksi **Muat Ulang TPK Lokal**; jika kosong, upload melalui dashboard/API tetap bisa digunakan. |
| `bps_metadata` | Wilayah, nama/jabatan kepala BPS, nomor telepon, dan email yang digunakan pada laporan. |
| `gemini.api_key` | Opsional, untuk narasi mode Best; `GEMINI_API_KEY` dari environment mengesampingkan nilai config. |

### 3. Menjalankan Dashboard dan API

- Klik dua kali [Jalankan BRS.bat](./Jalankan%20BRS.bat) untuk memulai server dan membuka dashboard setelah server siap.
- Klik dua kali [Matikan BRS.bat](./Matikan%20BRS.bat) untuk menghentikan server yang dijalankan shortcut.
- Untuk menambahkan shortcut Desktop, klik kanan file `.bat`, lalu pilih **Send to > Desktop (create shortcut)**.
- Alternatif dari PowerShell di folder proyek:

```powershell
.\.venv\Scripts\python.exe main.py
```

| Alamat | Kegunaan |
|---|---|
| [http://127.0.0.1:8000](http://127.0.0.1:8000) | Web dashboard |
| [http://127.0.0.1:8000/docs](http://127.0.0.1:8000/docs) | Swagger UI untuk mencoba API |
| [http://127.0.0.1:8000/api/health](http://127.0.0.1:8000/api/health) | Pemeriksaan server; respons normal memuat `status: ok` |

`127.0.0.1` hanya merujuk ke komputer yang menjalankan aplikasi. Aplikasi ditujukan untuk penggunaan lokal; jangan membuka port ke internet atau jaringan umum karena API saat ini tidak memakai autentikasi. Setiap komputer memiliki konfigurasi dan data lokal sendiri: observasi di `data\historical_repository.db`, file upload di `uploads\`, dan laporan JSON di `data\workspace\`. Menghapus file mentah dari riwayat upload tidak menghapus observasi yang telah diimpor. Generate dan sinkronisasi tidak menyimpan workbook XLSX atau presentasi PPTX ke `outputs\`; file hasil ekspor lama yang sudah ada tidak dihapus otomatis.

### 4. Alur Penggunaan: Upload hingga BRS

1. Buka **Tab 1 — Ingestion & Histori Data**, lalu unggah file Excel TPK/RLMT. Sistem memvalidasi workbook, mendeteksi periode, dan menyimpan observasi. Setelah upload, dashboard otomatis mulai membuat draf untuk periode terbaru yang terdeteksi.
2. Periksa hasil validasi, periode, dan tabel observasi. Dropdown periode di navbar akan langsung menjalankan pipeline untuk periode yang dipilih. Pastikan data periode berjalan (T), bulan sebelumnya (T-1), dan tahun sebelumnya (T-12) tersedia sebelum menilai perubahan.
3. Tinjau angka, fakta, dan insight di **Tab 2 — Statistik, Fakta & Insight**.
4. Di **Tab 3 — Narasi & Verifikasi Klaim**, pilih gaya **Default** atau **Best** lalu tekan **Terapkan**. Tinjau klaim yang ditandai; bila narasi diedit, simpan lalu jalankan verifikasi ulang.
5. Pastikan status Quality Gate, angka, dan narasi telah ditinjau sebelum menekan **Setujui & Finalisasi**. Endpoint persetujuan saat ini mengubah status laporan menjadi `approved` dan tidak menolak status awal `review_required`; persetujuan tombol bukan pengganti pemeriksaan manusia.
6. Untuk menyimpan hasil ke Google, buka **Tab 4 — Google Sheets & Slides** lalu tekan **Sinkronkan ke Google Sheets**. Generate hanya membuat dan menyimpan objek laporan JSON lokal; tidak membuat file XLSX/PPTX. Sinkronisasi membangun workbook di memori lalu memperbarui Google Spreadsheet melalui kredensial Service Account.

Upload ulang melakukan upsert pada kunci observasi yang sama (periode, indikator, kategori, dan subkategori). Nilai berkunci sama diperbarui, tetapi observasi lama yang tidak ada pada file baru tidak otomatis dihapus. Karena itu, upload parsial bukan cara untuk menghapus observasi lama.

### 5. API untuk Integrasi dan Otomasi

Gunakan Swagger UI di `/docs` untuk melihat skema dan mencoba endpoint. Endpoint utama:

| Method dan path | Fungsi |
|---|---|
| `GET /api/health` | Status server |
| `GET /api/periods` | Daftar periode tersimpan |
| `GET /api/observations?period_code=2026-07&indicator_code=TPK` | Observasi; filter periode/indikator opsional |
| `GET /api/timeseries?period_code=2026-07&limit=13` | Deret waktu TPK |
| `GET /api/upload-history` | Riwayat file mentah |
| `POST /api/upload` | Unggah file Excel multipart dengan field `file`; tanpa file memakai `data.local_tpk_file` |
| `POST /api/generate` | Buat laporan. JSON minimal `{"period_code":"2026-07"}`; juga menerima `narrative_mode`, `release_no`, `release_date`, `region`, dan `head_name` |
| `GET /api/reports` / `GET /api/report/{report_id}` | Daftar atau baca laporan |
| `PUT /api/report/{report_id}/section/{section_code}` | Simpan perubahan teks dengan JSON `{"section_code":"...","new_text":"..."}` |
| `POST /api/report/{report_id}/reverify` | Jalankan ulang Quality Gate setelah perubahan |
| `POST /api/report/{report_id}/change-narrative-mode?mode=default` | Buat ulang narasi; `mode` dapat `default` atau `best` |
| `POST /api/report/{report_id}/approve` | Tandai laporan disetujui |
| `GET /api/report/{report_id}/download/json` | Unduh objek laporan JSON |
| `POST /api/report/{report_id}/sync/google` | Sinkronkan workbook ke spreadsheet Google yang dikonfigurasi |

Contoh PowerShell untuk upload dan membuat laporan:

```powershell
curl.exe -F "file=@C:\Data\TPK.xlsx" http://127.0.0.1:8000/api/upload

$body = @{ period_code = "2026-07"; narrative_mode = "default" } | ConvertTo-Json
$report = Invoke-RestMethod `
  -Uri http://127.0.0.1:8000/api/generate `
  -Method Post `
  -ContentType "application/json" `
  -Body $body
$report.report_id
```

Gunakan `report_id` yang dikembalikan untuk membaca laporan JSON atau menyinkronkannya langsung ke Google Spreadsheet yang dikonfigurasi:

```powershell
$id = $report.report_id
Invoke-RestMethod "http://127.0.0.1:8000/api/report/$id/sync/google" `
  -Method Post -ContentType "application/json" -Body "{}"
```

Panggilan sinkronisasi memakai Service Account dan `spreadsheet_id` dari konfigurasi; respons menyertakan URL spreadsheet Google.

### 6. Menjalankan Test Suite Otomatis
Jalankan seluruh tes dari folder proyek:

```powershell
.\.venv\Scripts\python.exe -m unittest discover -s tests -p "test_*.py"
```

---

## 🖥️ Fitur Web Dashboard

1. **Tab 1: Ingestion & Histori Data**
   - Drag & drop upload file Excel baru.
   - Riwayat unggahan menyediakan aksi hapus file mentah tersimpan; observasi yang sudah diimpor tetap tersimpan.
   - Tabel observasi historis dengan live filter berdasarkan periode dan indikator (TPK/RLMT).
   - Tag provenance menampilkan sheet dan koordinat sel asal data.

2. **Tab 2: Statistik, Fakta & Insight**
   - Pemilihan periode rilis laporan (misal: Juli 2026).
   - Kartu metrik utama (TPK Total, Hotel Bintang, Hotel Nonbintang, RLMT) dengan indikator MoM/YoY.
   - Grafik interaktif tren 13 bulan Chart.js.
   - Temuan analitis dan rencana konten laporan.

3. **Tab 3: Narasi & Verifikasi Klaim (Quality Gate)**
   - Tampilan narasi resmi Bahasa Indonesia dengan chip interaktif untuk setiap klaim numerik.
   - Klik pada chip klaim untuk melihat detail verifikasi nilai, arah perubahan, dan fakta pendukung.
   - Fitur edit teks *Human-in-the-Loop* dengan tombol verifikasi ulang real-time.
   - Tombol persetujuan dan finalisasi laporan.

4. **Tab 4: Google Sheets & Slides**
   - Sinkronkan laporan ke spreadsheet Google yang dikonfigurasi.
   - Buka spreadsheet dan Google Slides dari tautan dashboard, lalu tautkan elemen slide secara manual pada setup pertama.
   - Baca atau ekspor objek laporan JSON melalui API.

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
3. **Analisis dan penyusunan laporan**: Sistem menggunakan $T$ (bulan berjalan), $T-1$ (MoM), dan $T-12$ (YoY) untuk menghitung indikator, menyusun `FactJSON`, membuat draf narasi, lalu memeriksa klaim yang terdeteksi. Klaim yang tidak didukung dapat menghasilkan status `review_required` dan perlu ditinjau pengguna.

### 2. Sinkronisasi Spreadsheet dan Menghubungkan Google Slides

Generate menyimpan objek laporan JSON untuk alur review. Saat pengguna menekan tombol sinkronisasi di Tab 4, sistem menyusun workbook di memori lalu mengirim perubahan langsung ke Google Spreadsheet yang ID-nya ada di `config.json`; tidak ada file XLSX/PPTX lokal yang dibuat. Sinkronisasi tidak secara otomatis menyusun slide atau menautkan elemen di Google Slides.

Workbook yang dibuat di memori berisi tujuh sheet, satu untuk setiap slide. Tabel dan narasi berada di sheet slide terkait; grafik TPK berada di `Slide_3_TPK`, sedangkan grafik RLMT berada di `Slide_5_Infografis`. Sinkronisasi langsung memperbarui spreadsheet Google yang sama sehingga tautan Slides tetap merujuk ke sumber data yang sama. Pemetaan isi yang tersedia:

| Sheet | Isi dan titik awal yang berguna |
|---|---|
| `Slide_1_Cover` | Metadata cover pada `B3:B7`, headline pada `B9` |
| `Slide_2_Ringkasan` | Ringkasan eksekutif pada `B4` |
| `Slide_3_TPK` | Narasi per paragraf mulai `A4`; grafik TPK berada sekitar `H3` dan `H24`. Baris tabel/chart bergantung pada panjang narasi dan jumlah periode |
| `Slide_4_Tabel` | Tabel TPK dan RLMT mulai baris 3, 9, 15, dan 21; narasi RLMT ditulis satu paragraf per sel mulai `A29` |
| `Slide_5_Infografis` | Ringkasan infografis mulai `A3`; grafik RLMT berada sekitar `I3` dan `I22` |
| `Slide_6_Tambahan` | Informasi tambahan |
| `Slide_7_Penutup` | Informasi penutup dan sumber |

Alamat chart adalah posisi awal (anchor), bukan rentang data. Tabel dan grafik dapat meluas sesuai jumlah observasi. Nilai data yang tidak tersedia ditampilkan sebagai `-`; grafik menampilkan marker dan label nilai dengan ruang sumbu Y agar label tidak terpotong.

#### Tautkan objek ke Google Slides pada setup pertama

1. Pastikan Google Slides yang akan dipakai sudah tersedia dan Anda memiliki izin edit. Tombol buka pada dashboard menunjuk ke dokumen yang ditetapkan pada UI; bila memakai presentasi lain, buka dokumen itu langsung.
2. Jalankan laporan lalu sinkronkan ke Google Sheets. Buka spreadsheet tujuan dan pastikan tujuh sheet terisi.
3. Untuk teks/narasi, pilih sel sumber (contoh `Slide_1_Cover!B3` atau `Slide_4_Tabel!A29`), salin, lalu di Google Slides gunakan **Edit > Paste**. Pilih opsi **Link to spreadsheet** pada dialog paste.
4. Untuk tabel, pilih seluruh rentang yang diperlukan di sheet terkait, salin, lalu paste ke slide dan pilih **Link to spreadsheet**.
5. Untuk grafik, gunakan **Insert > Chart > From Sheets**, pilih spreadsheet dan chart yang sesuai, serta aktifkan opsi **Link to spreadsheet**.
6. Ulangi untuk setiap elemen yang ingin diperbarui dari spreadsheet, lalu simpan presentasi.

#### Pembaruan untuk periode berikutnya

1. Upload file bulan berikutnya dan periksa periode serta observasinya di dashboard.
2. Generate dan tinjau ulang laporan periode tersebut, lalu sinkronkan ke **spreadsheet Google yang sama**.
3. Sinkronisasi memperbarui sel dan spesifikasi empat chart terkelola tanpa mengganti chart ID atau posisinya. Untuk chart yang sudah tertaut, buka Google Slides dan tekan **Update** pada objek yang menampilkan pemberitahuan pembaruan.
4. Periksa hasil akhir di Slides, khususnya teks yang panjang, tabel, dan label grafik. Elemen yang tidak ditautkan, atau chart yang ID-nya sudah terhapus sebelum perubahan ini, perlu ditautkan ulang satu kali.

#### Pemecahan masalah singkat

- **Dashboard tidak terbuka:** periksa `http://127.0.0.1:8000/api/health`. Jika server tidak merespons, pastikan `.venv` dan dependensi sudah dibuat; periksa `.brs-server.stderr.log` bila dijalankan lewat shortcut.
- **Periode tidak terdeteksi atau validasi gagal:** pastikan file berformat Excel yang didukung dan struktur sheet/label indikatornya sesuai dengan file sumber TPK/RLMT. Baca pesan validasi sebelum mengunggah ulang.
- **Sinkronisasi Google gagal:** pastikan path key Service Account benar, kedua API Google aktif, spreadsheet ID benar, dan spreadsheet telah dibagikan ke Service Account sebagai Editor.
- **Slides tidak menunjukkan perubahan:** sinkronkan ke spreadsheet yang sama, lalu tekan **Update** pada objek tertaut. Jika objek tidak tertaut atau chart ID lama telah dihapus, tautkan kembali objek tersebut.
