# Product

<!-- impeccable:product-schema 1 -->

## Platform

web

## Users

Petugas/penyusun BRS pariwisata BPS Kota Tasikmalaya yang mengolah data bulanan.

## Product Purpose

Mempercepat dan menstandarkan penyusunan Berita Resmi Statistik bulanan untuk data pariwisata. Keberhasilan berarti pengguna dapat meninjau dan mengubah narasi yang telah diperiksa, lalu menggunakan hasil spreadsheet dan PowerPoint untuk menyiapkan publikasi dan mengatur presentasi di Google Slides.

## Positioning

Alur laporan menghubungkan data Excel berprovenance dengan perhitungan statistik deterministik, FactJSON, pemilihan insight, narasi berbahasa Indonesia, dan quality gate verifikasi klaim. Hasilnya dipetakan ke spreadsheet yang dapat ditautkan ke Google Slides dan ke template PowerPoint BRS.

## Operating Context

- Pengguna mengunggah data sumber Excel bulanan, memilih periode laporan, dan meninjau histori serta observasi yang telah dinormalisasi.
- Sistem menyusun perbandingan periode berjalan, bulan sebelumnya (MoM), dan periode yang sama tahun sebelumnya (YoY).
- Pengguna meninjau metrik, insight, rencana konten, dan narasi; pengguna dapat menyunting narasi, menjalankan verifikasi ulang, lalu menyetujui laporan.
- Hasil digunakan untuk menyiapkan BRS pariwisata, termasuk ekspor spreadsheet dan presentasi yang dapat ditautkan atau diatur lebih lanjut di Google Slides.

## Capabilities and Constraints

- Cakupan saat ini adalah TPK dan Rata-rata Lama Menginap Tamu (RLMT) untuk BRS pariwisata Kota Tasikmalaya.
- Masukan utama adalah workbook Excel survei TPK; data historis disimpan di SQLite dengan provenance sheet dan sel asal.
- Perubahan statistik MoM/YoY dihitung secara deterministik. Generasi narasi dapat menggunakan template dan integrasi Gemini API dengan fallback deterministik; klaim diperiksa terhadap fakta.
- Laporan dapat diedit, diverifikasi ulang, disetujui, dan diekspor ke PowerPoint serta Google Sheets.
- Workbook ekspor harus memiliki satu sheet untuk setiap slide. Paragraf narasi yang berbeda, termasuk dua paragraf RLMT pada slide 4, harus ditempatkan pada sel yang terpisah. Tabel dan grafik BRS/infografis harus tersedia di workbook.
- Kontrol UI yang ada harus tetap dapat digunakan; tindakan yang sedang berjalan boleh menunjukkan status sibuk tanpa mematikan semua tombol.
- Nama dan susunan slide akhir mengikuti template presentasi BRS yang digunakan untuk rilis.

## Brand Commitments

- Produk ditujukan untuk penyusunan BRS resmi BPS Kota Tasikmalaya dan menggunakan Bahasa Indonesia formal statistik.
- Pertahankan istilah TPK, RLMT, MoM, YoY, FactJSON, dan Quality Gate sesuai konteks kerja statistik.
- Template presentasi BRS resmi menjadi acuan konten untuk ekspor PowerPoint.

## Evidence on Hand

- Workbook sumber yang disebut dalam proyek: `TPK.xlsx`.
- Template rilis yang disebut dalam proyek: `BRS Pariwisata Juli Rilis 1 September 2026.pptx`.
- README proyek menjelaskan tahapan pipeline, peran dashboard, validasi fakta, dan integrasi Google Workspace.

## Product Principles

- Pertahankan jejak asal data agar hasil statistik dapat ditelusuri.
- Utamakan perhitungan deterministik dan jangan menyajikan klaim narasi tanpa dukungan fakta.
- Pertahankan tinjauan manusia: pengguna dapat menyunting, memverifikasi ulang, dan menyetujui laporan.
- Susun hasil agar mudah dipindahkan dan ditautkan ke materi BRS/Google Slides.
