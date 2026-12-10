# Lestari Jaya Raya — Monitoring Perbaikan Motor Box

Aplikasi web monitoring kerusakan dan penyelesaian perbaikan unit Motor Box yang terhubung langsung ke **Google Sheets** sebagai database utama dan **Google Drive** sebagai penyimpanan dokumentasi foto.

## Struktur Folder
- `index.html` — Antarmuka web responsif (Dashboard KPI, Data Monitoring, Hari Libur, Panduan, Ekspor CSV, & Pengaturan Koneksi Database).
- `Code.gs` — Backend Google Apps Script (API CRUD ke Google Sheets, deteksi header & formula otomatis, serta upload foto ke Google Drive).
- `README.md` — Panduan setup dan deployment.

---

## Target Database & Penyimpanan
- **Spreadsheet ID:** `1sHssz1FOZYfPvuka8IWi1UBryqeCXGYiRbEViiFUclk` (tab `gid=2087015574` untuk data Monitoring, plus tab `Hari Libur` otomatis dibuat jika belum ada).
- **Google Drive Foto:** Secara default, `Code.gs` otomatis membuat/menggunakan folder bernama **`Monitoring Perbaikan Motor Box - Foto`** di Google Drive Anda (atau isi konstanta `DRIVE_FOLDER_ID` di baris 12 `Code.gs` jika ingin mengarahkan ke folder Drive tertentu). Hanya link file Drive yang ditulis ke sel Google Sheets.

---

## Cara Setup & Deploy

### 1. Pasang `Code.gs` dan `index.html` di Google Apps Script
1. Buka spreadsheet Anda: `https://docs.google.com/spreadsheets/d/1sHssz1FOZYfPvuka8IWi1UBryqeCXGYiRbEViiFUclk/edit?gid=2087015574#gid=2087015574`
2. Klik menu **Extensions (Ekstensi)** → **Apps Script**.
3. Di editor Apps Script, buka `Code.gs`, hapus isinya, lalu salin seluruh isi file [`Code.gs`](./Code.gs) dan simpan (**Ctrl + S**).
4. *(Opsional jika ingin host langsung dari Apps Script)* Klik **+** di sebelah **Files** → pilih **HTML** → beri nama **`index`** (`index.html`), lalu salin seluruh isi file [`index.html`](./index.html) dan simpan (**Ctrl + S**).

### 2. Aktifkan Izin Akses & Cek Struktur Kolom
1. Di toolbar atas editor Apps Script, pilih fungsi **`aktifkanIzinDrive`** lalu klik **Run (Jalankan)**.
2. Setujui pop-up izin akses **Google Sheets** dan **Google Drive** pada akun Google Anda.
3. *(Disarankan)* Pilih fungsi **`cekStrukturSheet`** lalu klik **Run** dan periksa **Execution log** untuk memastikan baris header serta kolom (`Cabang`, `Nopol`, `Issue`, `Action Plan`, `Tanggal Laporan`, `SLA`, `Target Penyelesaian`, `Actual`, `Status`, `Ketepatan`, `Bukti Foto`, `Foto Perbaikan 1`, `Foto Perbaikan 2`) terdeteksi dengan benar.

### 3. Deploy sebagai Web App
1. Klik tombol **Deploy** → **New deployment**.
2. Pilih jenis (**Select type**): **Web app**.
3. Isi konfigurasi:
   - **Execute as:** `Me` (email Anda)
   - **Who has access:** `Anyone` (atau `Anyone with Google account` sesuai kebijakan akses tim Anda; jika diakses dari GitHub Pages / HTML luar via `fetch`, pilih **`Anyone`**)
4. Klik **Deploy** lalu salin **Web app URL** (`https://script.google.com/macros/s/.../exec`).

### 4. Cara Menggunakan Aplikasi
Anda memiliki dua pilihan cara membuka aplikasi:
1. **Langsung via URL Web App Apps Script:** Buka URL `/exec` hasil deploy. Aplikasi otomatis terhubung ke Google Sheets & Google Drive tanpa konfigurasi tambahan.
2. **Via GitHub Pages / File HTML Terpisah:**
   - Buka `index.html` → klik **⚙ Koneksi Database** di sidebar (atau badge status di kanan breadcrumb) → tempel **Web app URL** (`/exec`) → klik **Uji & Simpan Koneksi**; **atau**
   - Isi variabel `DEFAULT_API_URL` di `index.html` agar seluruh pengguna otomatis terhubung saat membuka halaman GitHub Pages.
