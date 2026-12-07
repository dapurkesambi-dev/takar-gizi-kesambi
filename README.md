# Kalkulator Gizi Harian SPPG

Aplikasi web statis (tanpa server) untuk menghitung kebutuhan bahan baku dan memverifikasi nilai gizi harian,
lalu mencetak lembar A4 bertanda tangan atau mengunduh file Excel.

## Upload ke Netlify
1. Buka https://app.netlify.com/drop
2. Seret folder ini (yang berisi `index.html`) ke halaman tersebut.
3. Selesai — Netlify memberi alamat situsnya.

## Isi folder
- `index.html`, `styles.css`, `app.js` — aplikasi
- `data.js` — referensi TKPI 2020 (1.134 bahan, nilai gizi makro per 100 g BDD) dan AKG per kelompok sasaran (Permenkes 28/2019), diambil dari template Excel.
- `vendor/exceljs.min.js` — library pembuat file Excel (lisensi MIT).
- `vendor/html2canvas.min.js`, `vendor/jspdf.umd.min.js` — pembuat PDF A4 (lisensi MIT), dimuat saat tombol "Unduh PDF A4" ditekan.

## Data referensi (Google Sheets)
- Aplikasi membaca tab REF_TKPI (kolom A–H) dan REF_AKG_SASARAN (kolom A–R) dari spreadsheet "REF Kalkulator Gizi SPPG",
  yang susunannya sama dengan sheet REF_ di template Excel (data mulai baris 4):
  https://docs.google.com/spreadsheets/d/1glJzQpX1CFT55TIVEY-sT3oc1Y9C05Q78wNj6V_73xw/edit
- Tab REF_STANDAR_PORSI: standar porsi berat bersih (g) Juknis MBG 2026 Gambar 11–17 per kelompok sasaran, dibaca mulai baris 4 (kolom A–K; kolom K = berat bersih 1 satuan penukar). Dipakai untuk membagi total bahan ke porsi besar/kecil dan cek standar porsi (tabel E.3). Kata kunci di kolom C dicocokkan ke nama TKPI (pisahkan dengan |); baris kata kunci SP = satuan penukar per kelompok pangan.
- Tab REF_TUGAS_PENGAWAS_GIZI: ringkasan tugas dan dasar kerja Pengawas Gizi dari Juknis 401.1/2025 (acuan, tidak dibaca aplikasi).
- Bahan baru: tambahkan di baris paling bawah REF_TKPI. Target AKG: ubah di REF_AKG_SASARAN (kolom 100% AKG dihitung otomatis dari REF_AKG_HARIAN).
- Ubah data di spreadsheet, lalu buka ulang aplikasi (atau tekan "Muat ulang data" di langkah 4). Tidak perlu upload ulang ke Netlify.
- Spreadsheet harus tetap dibagikan "Siapa saja yang memiliki link: Pelihat". Jangan ganti nama tab, jangan geser kolom, dan jangan sisipkan baris di atas baris 4.
- Ganti spreadsheet: ubah `sheetId` di `config.js`, lalu upload ulang folder ini.
- Kalau Google Sheets tidak bisa diakses, aplikasi memakai salinan terakhir yang pernah dimuat, atau data bawaan di `data.js`.

## Catatan
- Data lembar harian yang diisi tersimpan otomatis di browser perangkat masing-masing (tidak dikirim ke mana pun).

## Versi 1.0 (siap dibagikan)
- Lembar baru dimulai kosong: tanpa nama SPPG, menu, atau jumlah PM bawaan.
- Logo kop bawaan: logo BGN (logo-bgn.png). Pengguna bisa mengganti, menghapus, atau memasang kembali lewat langkah 4 → Kop dokumen → Logo kop.
- Cadangan data: langkah 4 → Cadangan data → Unduh cadangan / Pulihkan dari cadangan (file .json).
- PDF & Excel memuat nomor dokumen otomatis (TG-tanggal-kode isi), waktu cetak, acuan perhitungan, nomor STR penyusun (opsional), dan penafian.
