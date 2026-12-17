# RAPIH1900 — Rekap Aktivitas Pemeliharaan dan Inspeksi Harian

Aplikasi web statis (HTML/CSS/JS) dengan backend Google Apps Script (Google Sheets + Google Drive) untuk pencatatan ceklis kebersihan harian PPPK, pelaporan kerusakan fasilitas, ekspor rekap Excel bulanan, dan pembersihan otomatis foto lama di Google Drive.

## Fitur Utama
- **Ceklis Harian PPPK:** pilih nama & tanggal, centang tugas per ruangan (penguncian otomatis setelah 10 detik), tandai libur (`X`), dan unggah foto bukti terkompresi HD (`<= 500 KB`, maks `1600 px`).
- **Lapor Kerusakan:** formulir laporan publik dengan prioritas (`Ringan` / `Sedang` / `Mendesak`), maks 3 foto bukti, filter status, dan penanda laporan terlambat (`>= 3 hari`).
- **Panel Admin (ketuk Logo BPS):**
  - Kelola **Petugas** (Nama, NIK, penugasan ruangan).
  - Kelola **Tugas** (tambah/ubah/hapus ruangan & daftar pekerjaan hingga 15 item).
  - Kelola **Laporan** (ubah status `Baru`/`Diproses`/`Selesai`, tulis tindak lanjut, hapus).
  - Kelola **Pejabat TTD** (3 pejabat penandatangan pada dokumen Excel).
  - **Unduh Excel** bulanan berbasis `template.xlsx` (otomatis menyesuaikan jumlah hari 28–31, paraf, logo, dan TTD).
  - **Penyimpanan:** atur masa simpan foto otomatis (**30 / 60 / 90 hari**), tombol bersihkan foto lama manual, dan ubah password admin.

## Cara Pemasangan
Ikuti panduan lengkap langkah demi langkah di [backend/PANDUAN_SETUP.md](backend/PANDUAN_SETUP.md).
