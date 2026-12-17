# Panduan Setup RAPIH1900 (Versi Mandiri — Akun Gmail & GitHub Baru)

Panduan ini menjelaskan langkah demi langkah cara memasang **RAPIH1900** pada akun **Gmail/Google Drive khusus** (bukan akun pribadi pegawai) dan **repository GitHub baru**, lengkap dengan fitur **kompresi foto HD** serta **penghapusan foto otomatis setelah 1–3 bulan**.

---

## Ringkasan Yang Akan Dibuat
1. **1 Akun Gmail khusus RAPIH1900** (untuk menyimpan Google Sheets + Google Drive foto + Google Apps Script).
2. **1 Google Spreadsheet** sebagai database (`Master_Petugas`, `Master_Area`, `Master_Tugas`, `Master_Pejabat`, `Harian`, `Laporan`).
3. **1 Skrip Google Apps Script (`backend/Code.gs`)** dengan trigger harian otomatis pembersih foto lama.
4. **1 Repository GitHub baru** yang diaktifkan **GitHub Pages** untuk menayangkan aplikasi web.

---

## Tahap 1 — Buat Akun Gmail & Google Spreadsheet Baru

1. Buat akun Gmail baru khusus untuk operasional web ini (contoh: `rapih1900.bpsbabel@gmail.com`) dan catat email serta password-nya agar dikelola bersama oleh tim Umum.
2. Login ke akun Gmail baru tersebut, lalu buka **[Google Sheets](https://sheets.google.com)**.
3. Klik **Blank spreadsheet (Spreadsheet kosong)** dan beri nama, misalnya: `Database RAPIH1900`.

---

## Tahap 2 — Pasang Backend (`backend/Code.gs`)

1. Di dalam Google Spreadsheet tadi, klik menu **Ekstensi (Extensions) → Apps Script**.
2. Hapus seluruh isi default di editor `Code.gs`.
3. Buka file `backend/Code.gs` dari folder proyek `Rapih1900-Baru` ini, salin seluruh isinya, lalu tempel ke editor `Code.gs` di Apps Script.
4. Klik ikon **Simpan (💾)** (atau `Ctrl + S`) dan beri nama proyek, misalnya `Backend RAPIH1900`.

### Jalankan Setup Otomatis (`setupAwal`)
5. Pada dropdown pemilihan fungsi di toolbar atas (sebelah tombol *Run / Jalankan*), pilih **`setupAwal`**.
6. Klik tombol **Jalankan (Run)**.
7. Saat muncul jendela **Authorization required (Perlu otorisasi)**:
   - Klik **Review permissions (Tinjau izin)** → pilih akun Gmail baru tadi.
   - Jika muncul peringatan *"Google hasn't verified this app"*, klik **Advanced (Lanjutan)** → klik **Go to Backend RAPIH1900 (unsafe)**.
   - Klik **Allow (Izinkan)**.
8. Tunggu beberapa detik sampai selesai. Fungsi `setupAwal` secara otomatis akan:
   - Membuat 6 sheet (`Master_Petugas`, `Master_Area`, `Master_Tugas`, `Master_Pejabat`, `Harian`, `Laporan`) beserta header-nya.
   - Mengisi seluruh **83 daftar pekerjaan bawaan** untuk 8 kategori ruangan (sesuai `template.xlsx`).
   - Mengisi data awal **3 Pejabat TTD** (bisa diubah kapan saja dari Panel Admin).
   - Membuat folder **`RAPIH1900_FOTO`** di Google Drive akun Gmail baru.
   - Mengatur password admin awal: **`admin1900`** (segera ubah nanti lewat Panel Admin).
   - Mengaktifkan **Time-driven Trigger harian (pukul 02:00 WIB)** untuk menghapus foto lama secara otomatis (default: **60 hari / 2 bulan**, bisa diubah ke 30/60/90 hari dari Panel Admin).

### (Opsional — Disarankan) Aktifkan Hapus Permanen Langsung
Secara bawaan, foto yang lewat masa simpan dipindahkan ke **Sampah (Trash)** Google Drive dan akan dihapus permanen otomatis oleh Google setelah 30 hari.
Jika ingin kuota Drive **langsung lega seketika** tanpa menunggu 30 hari di Sampah:
1. Di panel kiri editor Apps Script, klik tanda **`+`** di samping **Services (Layanan)**.
2. Pilih **Drive API** → klik **Add (Tambahkan)**.
3. Selesai! `Code.gs` otomatis mendeteksi Drive API dan langsung menggunakan penghapusan permanen.

---

## Tahap 3 — Deploy Apps Script sebagai Web App

1. Di pojok kanan atas editor Apps Script, klik **Terapkan (Deploy) → Deployment baru (New deployment)**.
2. Klik ikon gerigi ⚙️ di samping *Select type*, pilih **Aplikasi web (Web app)**.
3. Isi pengaturannya:
   - **Deskripsi:** `RAPIH1900 v1`
   - **Jalankan sebagai (Execute as):** `Saya (Me)`
   - **Yang memiliki akses (Who has access):** `Siapa saja (Anyone)`
4. Klik **Terapkan (Deploy)**.
5. **Salin URL Aplikasi Web** yang muncul (bentuknya `https://script.google.com/macros/s/...../exec`).

> **Penting:** Jika suatu saat Anda mengubah kode di `Code.gs`, lakukan **Deploy → Manage deployments → Edit (ikon pensil) → Version: New version → Deploy** agar URL `/exec` tetap sama.

---

## Tahap 4 — Hubungkan Web ke Backend (`config.js`)

1. Buka file `config.js` di folder proyek baru (`Rapih1900-Baru`).
2. Ganti bagian `API_URL` dengan URL `/exec` dari Tahap 3:
   ```javascript
   API_URL: 'https://script.google.com/macros/s/ISI_URL_BARU_ANDA/exec',
   ```
3. Simpan file `config.js`.

---

## Tahap 5 — Upload ke Repository GitHub Baru & Aktifkan GitHub Pages

1. Login ke akun GitHub baru (atau akun organisasi/tim yang diinginkan).
2. Buat repository baru (misalnya `Rapih1900`), pilih visibilitas **Public** (agar GitHub Pages gratis bisa aktif).
3. Buka terminal (PowerShell / Git Bash) di dalam folder `Rapih1900-Baru`, lalu jalankan:
   ```powershell
   git init
   git branch -M main
   git add .
   git commit -m "Inisialisasi RAPIH1900 versi mandiri dengan auto-hapus foto"
   git remote add origin https://github.com/USERNAME_ANDA/Rapih1900.git
   git push -u origin main
   ```
4. Di halaman repository GitHub tersebut, buka menu **Settings → Pages**:
   - **Source:** `Deploy from a branch`
   - **Branch:** `main` / `/ (root)` → klik **Save**.
5. Tunggu 1–2 menit. Web RAPIH1900 baru akan aktif di alamat:
   `https://USERNAME_ANDA.github.io/Rapih1900/`

---

## Tahap 6 — Pengaturan Awal di Panel Admin Web

1. Buka alamat web baru Anda.
2. Ketuk **Logo BPS** untuk masuk ke Panel Admin.
3. Masukkan password admin awal: **`admin1900`**.
4. Masuk ke tab **Penyimpanan**:
   - **Segera ubah Password Admin** di bagian *Ubah Password Admin*.
   - Pilih **Masa simpan foto** yang diinginkan (**30 hari / 60 hari / 90 hari**) lalu klik **Simpan Pengaturan**.
   - Pastikan status jadwal otomatis menampilkan **`✔ Aktif`**.
5. Masuk ke tab **Petugas** → tambahkan daftar nama & NIK petugas PPPK beserta ruangan yang menjadi tanggung jawab masing-masing.
6. Cek tab **Tugas** & **Pejabat TTD** bila ada penyesuaian nama ruangan, pekerjaan, atau pejabat penandatangan Excel.

---

## Catatan Tentang Cara Kerja Auto-Hapus Foto

- **Foto Ceklis Harian:** otomatis dihapus dari Google Drive setelah melewati batas masa simpan (30/60/90 hari). **Data ceklis (`V`/`X`) di Google Sheets tidak ikut terhapus**, sehingga unduh rekap Excel bulan-bulan lama tetap aman.
- **Foto Lapor Kerusakan:** **hanya** dihapus jika status laporan sudah **`Selesai`** dan umurnya melewati batas masa simpan. Laporan yang masih **`Baru`** atau **`Diproses`** tidak akan dihapus fotonya meskipun sudah lewat 3 bulan.
- **Kompresi Otomatis:** setiap foto dari kamera/galeri pegawai otomatis dikompresi di browser menjadi JPEG tajam (`<= 500 KB`, maks `1600 px`) sebelum masuk ke Drive.
