# 📄 Site Lembar Penagihan Harian (Pembuat Tagihan LHT — PTM)

![Python](https://img.shields.io/badge/Python-3.8%2B-3776AB?style=for-the-badge&logo=python&logoColor=white)
![Pandas](https://img.shields.io/badge/Pipeline-11--Stage%20ETL%20%26%20Sync-150458?style=for-the-badge&logo=pandas&logoColor=white)
![Google Sheets](https://img.shields.io/badge/Google_Sheets-API_%26_Apps_Script-34A853?style=for-the-badge&logo=googlesheets&logoColor=white)
![TailwindCSS](https://img.shields.io/badge/Tailwind_CSS-Modular_UI-06B6D4?style=for-the-badge&logo=tailwindcss&logoColor=white)
![jsPDF](https://img.shields.io/badge/jsPDF-Vector_Print_Engine-E11D48?style=for-the-badge)
![Status](https://img.shields.io/badge/Status-Active-success?style=for-the-badge)

Sistem otomatisasi *end-to-end* untuk pengolahan data **Piutang Dagang (*Accounts Receivable* / AR)** dan **Giro** dari Accurate Desktop, filter data bermasalah/fraud, sinkronisasi otomatis ke **Google Sheets**, hingga aplikasi web **Pembuat Tagihan LHT (Laporan Hasil Tagihan)** berbasis Google Apps Script yang modular.

Dirancang untuk mempercepat operasional Admin dan Finance Depo: mulai dari ekspor laporan akuntansi (`Piutang.xls` & `Giro.xls`), normalisasi nama pelanggan dari Master Data, pemotongan faktur lunas/klop Giro, eliminasi data *case/fraud*, injeksi otomatis ke Spreadsheet, penjadwalan kunjungan otomatis (**SmartFill**), penyuntingan baris kosong langsung di kanvas (*inline editing* & *merge* kolom), pemilihan multi-target arsip LHT, hingga pencetakan presisi (*Continuous Form / Letter* maupun *A4 Landscape*) dengan tema otomatis **PTM (Biru)** dan **SBB (Merah)**.

---

## 📋 Daftar Isi

- [Fitur Utama](#-fitur-utama)
- [Arsitektur & Alur Kerja Sistem](#-arsitektur--alur-kerja-sistem)
- [Teknologi yang Digunakan](#-teknologi-yang-digunakan)
- [Struktur Direktori](#-struktur-direktori)
- [Prasyarat Sistem](#-prasyarat-sistem)
- [Panduan Instalasi & Konfigurasi](#-panduan-instalasi--konfigurasi)
  - [1. Persiapan Lingkungan Python](#1-persiapan-lingkungan-python)
  - [2. Konfigurasi Google Service Account (`credentials.json`)](#2-konfigurasi-google-service-account-credentialsjson)
  - [3. Konfigurasi Pipeline (`piutang.conf`)](#3-konfigurasi-pipeline-piutangconf)
  - [4. Pemasangan Struktur Google Sheets (`Piutang` & `conf`)](#4-pemasangan-struktur-google-sheets-piutang--conf)
  - [5. Deployment Web App / Add-on Google Apps Script (`Addon/`)](#5-deployment-web-app--add-on-google-apps-script-addon)
- [Cara Penggunaan](#-cara-penggunaan)
  - [A. Ekspor Data dari Accurate Desktop (`Ekspor Data.png`)](#a-ekspor-data-dari-accurate-desktop-ekspor-datapng)
  - [B. Menjalankan Pipeline Pembaruan Data AR](#b-menjalankan-pipeline-pembaruan-data-ar)
  - [C. Menggunakan Aplikasi Web Pembuat Tagihan LHT](#c-menggunakan-aplikasi-web-pembuat-tagihan-lht)
- [Referensi Lengkap Skrip & Modul](#-referensi-lengkap-skrip--modul)
  - [Orkestrator & Pipeline Python (`Dapur/`)](#orkestrator--pipeline-python-dapur)
  - [Backend & Frontend Google Apps Script (`Addon/`)](#backend--frontend-google-apps-script-addon)
- [Referensi Konfigurasi & Skema Data](#-referensi-konfigurasi--skema-data)
- [Penanganan Masalah Umum (Troubleshooting)](#-penanganan-masalah-umum-troubleshooting)
- [Kontribusi & Lisensi](#-kontribusi--lisensi)

---

## ✨ Fitur Utama

### 1. Pipeline ETL Piutang, Giro & Sync Otomatis (`Dapur/` — 11 Tahap)
- **Validasi Orkestrator Terpusat (`Perbarui Data AR.py`)**: Memeriksa kelengkapan 14 berkas wajib di `Dapur/`, menyalin `Piutang.xls` (wajib) dan `Giro.xls` (opsional), menjalankan Tahap `0` hingga `10` secara berurutan, dan berhenti otomatis jika ada skrip yang mengembalikan *error code* selain `0`.
- **Unduh Master Pelanggan Otomatis (`0_DownloaderMasterData.py`)**: Mengunduh Google Spreadsheet Master dalam format `.xlsx` berdasarkan URL di `piutang.conf`.
- **Deteksi Header Dinamis & Fallback (`1_CleanerAcc.py`)**: Memindai hingga 150 baris pertama `Piutang.xls`, mendukung berbagai nama alias kolom, mengonversi tanggal Indonesia (`Peb`, `Mei`, `Agu`/`Ags`/`Agt`, `Okt`, `Nop`/`Nov`, `Des`), serta menstandarkan format angka ribuan/desimal campuran.
- **Pembersihan & Rekonsiliasi Giro (`2_CleanerAccGiro.py`, `5_CompareGiro.py`)**: Mengakumulasi nilai terima `Giro.xls` per pelanggan dan nomor faktur, lalu menghapus faktur yang selisihnya dengan `Nilai Faktur` berada dalam batas toleransi `giro_cut`.
- **Sinkronisasi Nama Pelanggan Master (`3_MergedMaster2Main.py`)**: Memetakan ulang `Nama Pelanggan` berdasarkan kunci `Kode Pelanggan` (`NOPEL`) dari `Master_temp.xlsx`.
- **Eliminasi Piutang Nol & Data Fraud (`4_CleanZeroAR.py`, `8_HelperFraudData.py`)**: Menghapus baris dengan `Sisa Piutang = 0` serta baris yang kolom `Nama Penjual`-nya cocok dengan pola regex `ar_fraud_keyword` (default `CASE|FRAUD`).
- **Normalisasi Tanggal & Skema Kolom (`6_AdjDateFormat.py`, `7_HelperSSData.py`)**: Menyeragamkan tanggal menjadi `DD MMM YYYY` dan menghapus kolom bantu `SS`/`SS.1`.
- **Injeksi Google Sheets & Peluncuran Otomatis (`9_ARInjectionToSS.py`, `10_AutoOpenBrow.py`)**: Membersihkan `A2:K`, menulis data bersih ke `A2`, mencatat timestamp pembaruan di `L2`, lalu membuka URL Web App LHT di browser secara otomatis.

### 2. Aplikasi Web Pembuat Tagihan LHT Modular (`Addon/` — 5 Berkas)
- **Dual Branding PTM / SBB Otomatis**: Warna header, tabel, dropdown aktif, switch, dan modal otomatis beralih antara tema **Biru (PTM)** dan **Merah (SBB)** berdasarkan pilihan `Perusahaan`.
- **Multi-Target Simpan Data**: Mendukung lebih dari satu spreadsheet/sheet tujuan arsip LHT yang didefinisikan pada sheet `conf` (`Nama Simpan Data`, `Tautan LHT`, `LHT Sheet`). Dropdown **`Simpan Data Ke:`** muncul otomatis ketika target tersedia.
- **SmartFill Jadwal Penagihan (`Smartfill.gs`)**: Otomatis mencentang daftar pelanggan sesuai **Penagih (Sales)**, **Minggu (`Minggu 1`–`Minggu 4`)**, dan **Hari (`Senin`–`Minggu`)** dari tanggal terpilih, dilengkapi opsi paksa minggu (`Paksa Minggu 1`–`4`).
- **Kontrol Baris Kosong (*Inline Canvas Editing* & *Merge*)**:
  - Tombol **Tambah / Hapus Baris Kosong** untuk sisipan catatan lapangan.
  - Switch **Edit Manual Baris Kosong**: mengetik langsung (*contenteditable*) di seluruh kolom baris kosong pada kanvas, memformat Rupiah otomatis saat keluar sel, memperbarui total halaman secara *real-time*, dan memindahkan posisi baris naik/turun sambil menomori ulang kolom `No.`.
  - Switch **Merge Kolom (Nilai Faktur, Terbayar, Terhutang)**: menggabungkan/memisahkan kolom `L:N` per baris kosong menjadi satu sel teks terpusat — ikut tersimpan sebagai *merged cell* di Google Sheets dan dirender pada cetak/PDF (tidak ikut dijumlahkan ke total angka saat sedang di-merge).
- **Kontrol Ketebalan Huruf Granular (Bold / Normal)**: Saklar cepat *Paksa Semua Bold* / *Paksa Semua Normal* sekaligus 4 kontrol tersegmentasi per bagian dokumen: **Judul & Info Header**, **Header Tabel**, **Isi Data Faktur**, dan **Total & TTD**.
- **Mode Advance & Preset `.json` (`localStorage: LHT_ADVANCE_SETTINGS_V1`)**:
  - **10 Font Standar Faktur** berfitur *tabular-nums* (`Inter`, `Roboto`, `Open Sans`, `IBM Plex Sans`, `Source Sans 3`, `PT Sans`, `Inconsolata`, `Roboto Mono`, `IBM Plex Mono`, `Tinos`).
  - **Mode Perhitungan Umur**: *Standar (Real-Time Server)* atau *Dinamis mengikuti Tanggal LHT yang dipilih*.
  - **3 Mode Sortir Dinamis**: *Nama A–Z (lalu tgl/umur tertua)*, *Nomor Faktur (natural numeric A–Z)*, atau *Tgl. Faktur Terlama (umur tertua)*.
  - Kustomisasi penuh ukuran font (px), tinggi baris (px), lebar 8 kolom info header (%), dan lebar 15 kolom tabel data (%) lengkap dengan **Ekspor / Impor Preset `.json`** dan **Reset ke Standar**.
- **Seleksi Aman, Toast & Custom Dropdown**: Klik di mana saja pada baris tabel faktur untuk mencentang (aman terhadap *drag* teks untuk copy-paste), mengingat faktur yang sengaja tidak dicentang, dropdown kustom bernavigasi keyboard (`.cselect-*`), ikon **Lucide**, notifikasi *toast*, dan modal konfirmasi.
- **5 Mode Simpan & Cetak Multi-Format (Maks. 17 Baris/Halaman)**: *Simpan Spreadsheet*, *Cetak Langsung (Browser)*, *Cetak Langsung (PDF Vektor)*, *Unduh PDF Saja*, dan *Simpan & Unduh PDF* dengan pilihan **Continuous Form / Letter (279 × 216 mm)** atau **A4 Landscape (297 × 210 mm)**.

---

## 🔄 Arsitektur & Alur Kerja Sistem

```text
+-----------------------------------------------------------------------------+
|                        FOLDER UTAMA (EKSPOR ACCURATE)                       |
|   [Piutang.xls (Wajib)]        [Giro.xls (Opsional)]     [Ekspor Data.png]  |
+-------------------------------------+---------------------------------------+
                                      |
                                      v
+-----------------------------------------------------------------------------+
|                    ENTRY POINT: Perbarui Data AR.py                         |
|  1. Validasi 14 berkas wajib di folder Dapur/                               |
|  2. Salin Piutang.xls (dan Giro.xls jika ada) ke Dapur/                     |
|  3. Jalankan Tahap 0 -> Tahap 10 (cwd = Dapur/, stop jika exit code != 0)   |
+-------------------------------------+---------------------------------------+
                                      |
                                      v
+-----------------------------------------------------------------------------+
|                       PIPELINE 11 TAHAP (FOLDER Dapur/)                     |
|                                                                             |
|  [0] 0_DownloaderMasterData.py  --> Unduh Master_temp.xlsx (jika masdatus=Ya)|
|  [1] 1_CleanerAcc.py            --> Bersihkan Piutang.xls -> clean_temp     |
|  [2] 2_CleanerAccGiro.py        --> Bersihkan Giro.xls -> Giro_temp.xlsx    |
|  [3] 3_MergedMaster2Main.py     --> Sinkron Nama Pelanggan dari Master      |
|  [4] 4_CleanZeroAR.py           --> Hapus baris Sisa Piutang == 0           |
|  [5] 5_CompareGiro.py           --> Hapus faktur klop Giro (<= giro_cut)    |
|  [6] 6_AdjDateFormat.py         --> Format tanggal -> "DD MMM YYYY"         |
|  [7] 7_HelperSSData.py          --> Hapus kolom bantu "SS" & "SS.1"         |
|  [8] 8_HelperFraudData.py       --> Hapus baris regex ar_fraud_keyword      |
|  [9] 9_ARInjectionToSS.py       --> Clear A2:K, tulis A2, timestamp di L2   |
| [10] 10_AutoOpenBrow.py         --> Buka url_apps di peramban default       |
+-------------------------------------+---------------------------------------+
                                      |
                                      v
+-----------------------------------------------------------------------------+
|               GOOGLE SPREADSHEET DATABASE (Service Account)                 |
|  • Sheet "Piutang" : Data bersih A2:J (clear A2:K) + Waktu pembaruan L2     |
|  • Sheet "conf"    : Dropdown, Multi-target LHT, & Jadwal SmartFill         |
+-------------------------------------+---------------------------------------+
                                      |
                                      v
+-----------------------------------------------------------------------------+
|             APLIKASI WEB GOOGLE APPS SCRIPT (FOLDER Addon/)                 |
|  • Code.gs         : doGet(), include(), getConfData(), getPiutangData(),   |
|                      simpanKeSpreadsheetTarget() (20 kolom A-T + merge L:N) |
|  • Smartfill.gs    : Parser aturan kunjungan Sales/Minggu/Hari/No.Pelanggan |
|  • Index.html      : Markup UI + Tailwind + jsPDF + AutoTable + Lucide      |
|  • Index-css.html  : Tema PTM/SBB, 10 Fonts, Custom Select, Print CSS       |
|  • Index-js.html   : State, SmartFill, Advance Preset, Edit/Merge, PDF      |
+-------------------------------------+---------------------------------------+
                                      |
                                      v
+-----------------------------------------------------------------------------+
|                              KELUARAN AKHIR                                 |
|   [Arsip Spreadsheet Target LHT (A:T)]     [PDF Vektor / Cetak Dot-Matrix]  |
+-----------------------------------------------------------------------------+
```

---

## 🛠️ Teknologi yang Digunakan

| Lapisan | Teknologi / Pustaka | Peran Utama |
| :--- | :--- | :--- |
| **Runtime & Otomatisasi** | Python 3.8+, `subprocess`, `shutil`, `webbrowser` | Orkestrasi pipeline 11 tahap dan pembukaan otomatis URL Web App. |
| **Pengolahan Data** | `pandas`, `numpy` | Pembersihan dataframe, deteksi header dinamis, agregasi Giro, dan filter regex. |
| **Mesin Spreadsheet** | `python-calamine` *(utama)*, `openpyxl`, `xlsxwriter`, `xlrd` | Pembacaan `.xls`/`.xlsx` cepat dengan *fallback* otomatis, penghapusan baris/kolom, dan pemformatan Excel. |
| **Integrasi Google API** | `gspread`, `requests`, `configparser` | Autentikasi Service Account, pengunduhan Master `.xlsx`, injeksi Google Sheets, dan baca `piutang.conf`. |
| **Backend Web App** | Google Apps Script (`Code.gs`, `Smartfill.gs`) | Server `HtmlService`, pembacaan konfigurasi/piutang, pengurutan server, dan penulisan/merge baris ke sheet target. |
| **Frontend UI** | HTML5, CSS3, ES6 JavaScript, Tailwind CSS (CDN), Lucide Icons (CDN) | Antarmuka responsif modular, tema dinamis PTM/SBB, dropdown kustom, switch, *inline editor*, toast & modal. |
| **Generator Dokumen & Font** | `jsPDF` v2.5.1, `jsPDF-AutoTable` v3.5.31, Google Fonts | Rendering PDF vektor lanskap presisi (maks. 17 baris/halaman) dan 10 font angka *tabular-nums*. |

---

## 📂 Struktur Direktori

```text
Site-Lembar-Penagihan-Harian/
├── Perbarui Data AR.py             # Entry point / orkestrator utama pipeline Python (Tahap 0-10)
├── Ekspor Data.png                 # Panduan visual opsi "Export to Excel" dari Accurate Desktop
├── Piutang.xls                     # [Input Wajib] File ekspor laporan piutang (diletakkan saat menjalankan)
├── Giro.xls                        # [Input Opsional] File ekspor laporan giro (diletakkan jika GIRO aktif)
├── README.md                       # Dokumentasi proyek ini
├── Addon/                          # Berkas sumber Google Apps Script Web App
│   ├── Code.gs                     # Backend utama: routing HTML, ambil data, & simpan ke target LHT
│   ├── Smartfill.gs                # Parser aturan jadwal penagihan otomatis dari sheet 'conf'
│   ├── Index.html                  # Template HTML utama & impor pustaka CDN
│   ├── Index-css.html              # Stylesheet modular, tema PTM/SBB, custom select, switch, & @media print
│   └── Index-js.html               # Logika klien: SmartFill, Advance preset, edit/merge baris kosong, PDF
└── Dapur/                          # Direktori kerja internal pipeline Python (14 berkas wajib)
    ├── __init__.py                 # Penanda paket Python (Maintainer: me@ihfandica.com)
    ├── 0_DownloaderMasterData.py   # Tahap 0: Unduh Google Sheets Master Data -> Master_temp.xlsx
    ├── 1_CleanerAcc.py             # Tahap 1: Bersihkan Piutang.xls -> Piutang_clean_temp.xlsx
    ├── 2_CleanerAccGiro.py         # Tahap 2: Bersihkan Giro.xls -> Giro_temp.xlsx
    ├── 3_MergedMaster2Main.py      # Tahap 3: Sinkronisasi Nama Pelanggan dari Master_temp.xlsx
    ├── 4_CleanZeroAR.py            # Tahap 4: Hapus baris dengan Sisa Piutang == 0
    ├── 5_CompareGiro.py            # Tahap 5: Potong faktur yang klop dengan akumulasi Giro
    ├── 6_AdjDateFormat.py          # Tahap 6: Standarisasi tanggal menjadi "DD MMM YYYY"
    ├── 7_HelperSSData.py           # Tahap 7: Hapus kolom bantu "SS" dan "SS.1"
    ├── 8_HelperFraudData.py        # Tahap 8: Hapus baris data case/fraud berdasarkan regex Nama Penjual
    ├── 9_ARInjectionToSS.py        # Tahap 9: Kosongkan A2:K, tulis data A2, & timestamp ke L2
    ├── 10_AutoOpenBrow.py          # Tahap 10: Buka URL Web App di browser default
    ├── credentials.json            # Kunci autentikasi Google Cloud Service Account (JANGAN di-commit aktif)
    └── piutang.conf                # Konfigurasi GIRO, URL, MASTER, dan AR
```

---

## 📋 Prasyarat Sistem

1. **Python 3.8 atau lebih baru** terpasang di sistem dan terdaftar di `PATH`.
2. **Proyek Google Cloud Platform (GCP)** dengan **Google Sheets API** dan **Google Drive API** aktif, serta berkas kunci **Service Account** (`Dapur/credentials.json`).
3. **Google Spreadsheet Database** yang sudah dibagikan (*Share* → **Editor**) kepada `client_email` pada `credentials.json`, serta memuat sheet `Piutang` dan `conf`.
4. **File ekspor dari Accurate Desktop** diletakkan di folder utama:
   - `Piutang.xls` *(wajib)*
   - `Giro.xls` *(opsional; diperlukan bila `[GIRO] giro_stats = Ya`)*
5. **Koneksi internet** untuk mengunduh Master Data (Tahap 0), injeksi ke Google Sheets (Tahap 9), serta akses Web App dan CDN frontend.

---

## 🚀 Panduan Instalasi & Konfigurasi

### 1. Persiapan Lingkungan Python

1. Kloning repositori:
   ```bash
   git clone [https://github.com/ACC-TAX-REIGHTEEN/Site-Lembar-Penagihan-Harian.git](https://github.com/ACC-TAX-REIGHTEEN/Site-Lembar-Penagihan-Harian.git)
   cd Site-Lembar-Penagihan-Harian
   ```

2. Buat dan aktifkan *virtual environment*:
   - **Windows (CMD):**
     ```cmd
     python -m venv .venv
     .venv\Scripts\activate
     ```
   - **Windows (PowerShell):**
     ```powershell
     python -m venv .venv
     .\.venv\Scripts\Activate.ps1
     ```
   - **macOS / Linux:**
     ```bash
     python3 -m venv .venv
     source .venv/bin/activate
     ```

3. Pasang seluruh dependensi Python:
   ```bash
   pip install pandas numpy openpyxl xlsxwriter xlrd python-calamine requests gspread
   ```
   > *Catatan:* Jika `python-calamine` gagal terpasang di workstation lama, Anda bisa menghapusnya dari perintah instalasi — seluruh skrip pembacaan akan otomatis beralih (*fallback*) ke `openpyxl` / `xlrd`. Paket `xlrd` tetap direkomendasikan untuk membaca file `.xls` lama.

### 2. Konfigurasi Google Service Account (`credentials.json`)

1. Buka Google Cloud Console, aktifkan **Google Sheets API** dan **Google Drive API**, lalu buat *Service Account* dan unduh kunci JSON.
2. Simpan sebagai `Dapur/credentials.json` dengan struktur standar berikut:
   ```json
   {
     "type": "service_account",
     "project_id": "nama-project-gcp",
     "private_key_id": "id-kunci-privat",
     "private_key": "-----BEGIN PRIVATE KEY-----\n...\n-----END PRIVATE KEY-----\n",
     "client_email": "nama-service-account@project.iam.gserviceaccount.com",
     "client_id": "1234567890",
     "auth_uri": "[https://accounts.google.com/o/oauth2/auth](https://accounts.google.com/o/oauth2/auth)",
     "token_uri": "[https://oauth2.googleapis.com/token](https://oauth2.googleapis.com/token)",
     "auth_provider_x509_cert_url": "[https://www.googleapis.com/oauth2/v1/certs](https://www.googleapis.com/oauth2/v1/certs)",
     "client_x509_cert_url": "[https://www.googleapis.com/robot/v1/metadata/x509/](https://www.googleapis.com/robot/v1/metadata/x509/)...",
     "universe_domain": "googleapis.com"
   }
   ```
3. Bagikan Google Spreadsheet database Anda ke alamat **`client_email`** dengan izin **Editor**.
4. **Keamanan:** Pastikan `Dapur/credentials.json` asli tidak diunggah ke repositori publik.

### 3. Konfigurasi Pipeline (`piutang.conf`)

Sesuaikan isi `Dapur/piutang.conf`:

```ini
[GIRO]
giro_stats = Ya
giro_cut = 1000

[URL]
url_ss = [https://docs.google.com/spreadsheets/d/ID_SPREADSHEET_DATABASE_ANDA/edit](https://docs.google.com/spreadsheets/d/ID_SPREADSHEET_DATABASE_ANDA/edit)
url_ss_sheet = Piutang
url_apps = [https://script.google.com/macros/s/ID_DEPLOYMENT_WEBAPP_ANDA/exec](https://script.google.com/macros/s/ID_DEPLOYMENT_WEBAPP_ANDA/exec)

[MASTER]
masdatus = Ya
url = [https://docs.google.com/spreadsheets/d/ID_SPREADSHEET_MASTER_ANDA/edit](https://docs.google.com/spreadsheets/d/ID_SPREADSHEET_MASTER_ANDA/edit)
mas_sheet = MIRROR PCMO
mas_col_key = NOPEL
mas_col_ret = NAMA PELANGGAN

[AR]
ar_data_fraud = Ya
ar_fraud_keyword = CASE|FRAUD
```

> **Penting:** Pada bagian `[GIRO]`, pastikan `giro_stats = Ya` (atau `Tidak`) selalu berada tepat di baris **pertama** setelah `[GIRO]` tanpa baris kosong atau komentar di antaranya, karena `2_CleanerAccGiro.py` membaca baris `idx + 1` secara langsung. Hindari pula komentar sebaris (`#` / `;`) pada bagian `[URL]` dan `[MASTER]` karena `9_ARInjectionToSS.py` menggunakan parser INI standar.

### 4. Pemasangan Struktur Google Sheets (`Piutang` & `conf`)

Pada Spreadsheet database utama, siapkan 2 sheet wajib berikut:

1. **Sheet `Piutang`** (diisi otomatis oleh `9_ARInjectionToSS.py`, baris 1 = header):
   - `A`: `Kode Pelanggan` → `B`: `No. Faktur` → `C`: `Tgl Faktur` → `D`: `Jatuh Tempo` → `E`: `Nilai Faktur` → `F`: `Sisa Piutang` → `G`: `Umur JT` → `H`: `Nama Pelanggan` → `I`: `Nama Penjual` → `J`: `Nama Kontak`
   - `K`: Cadangan/dikosongkan otomatis oleh `batch_clear(['A2:K'])`
   - `L1`: Header `Waktu Pembaruan` (opsional, direkomendasikan) → `L2`: Diisi otomatis timestamp pembaruan (`DD MMM YYYY - HH.MM`).

2. **Sheet `conf`** (baris 1 = header):
   - **Kolom A–E (Identitas):** `Admin` (A), `Penagih` (B), `Depo` (C), `Perusahaan` (D — atau dicari via header `perusahaan`), `Divisi` (E).
   - **Kolom I–K (Multi-Target Simpan LHT, dicari via header):**
     - `Nama Simpan Data` (default I): label pilihan di dropdown **`Simpan Data Ke:`**.
     - `Tautan LHT` (default J): URL lengkap Spreadsheet tujuan penyimpanan LHT.
     - `LHT Sheet` (default K): nama sheet tujuan di Spreadsheet target tersebut.
   - **Kolom SmartFill (dicari dinamis via nama header):**
     - `Nama Penagih`, `Minggu` (`Minggu 1` s.d. `Minggu 4`), `Hari` (`Senin` s.d. `Minggu` / `Jum'at`), dan `No. Pelanggan` (atau `No Pelanggan`) berisi kode pelanggan dipisahkan karakter pipa `|` (contoh: `C001|C002|C003`).

### 5. Deployment Web App / Add-on Google Apps Script (`Addon/`)

1. Buka Spreadsheet database utama, pilih **Ekstensi > Apps Script**.
2. Buat **5 berkas** dengan nama yang persis sesuai pemanggilan `include()` dan salin isinya dari folder `Addon/`:
   - `Code.gs` *(script)*
   - `Smartfill.gs` *(script)*
   - `Index.html` *(HTML)*
   - `Index-css.html` *(HTML — dipanggil oleh `include('Index-css')`)*
   - `Index-js.html` *(HTML — dipanggil oleh `include('Index-js')`)*
3. Klik **Terapkan > Deployment baru**, pilih jenis **Aplikasi Web**, atur akses sesuai kebijakan organisasi, lalu klik **Terapkan**.
4. Berikan izin akses spreadsheet saat diminta, salin URL `/exec` hasil deployment, lalu tempelkan ke parameter `url_apps` di `Dapur/piutang.conf`.

---

## 💻 Cara Penggunaan

### A. Ekspor Data dari Accurate Desktop (`Ekspor Data.png`)

Saat mengekspor laporan Piutang (`Piutang.xls`) maupun Giro (`Giro.xls`) melalui dialog **Export to Excel** pada Accurate Desktop, gunakan pengaturan tepat seperti panduan `Ekspor Data.png`:

- **Page range:** pilih **`All`**.
- **Export settings:** centang **hanya `Fast export`**.
  - Biarkan **tidak dicentang**: `Continuous`, `Pictures`, `As text`, `Merge cells`, `WYSIWYG`, `Background`, `Page breaks`, dan `Open Excel after export`.
- Simpan hasil ekspor di **folder utama proyek** (sejajar dengan `Perbarui Data AR.py`) dengan nama persis:
  - `Piutang.xls` *(wajib)*
  - `Giro.xls` *(opsional)*

### B. Menjalankan Pipeline Pembaruan Data AR

1. Klik ganda `Perbarui Data AR.py` atau jalankan lewat terminal dari direktori utama:
   ```bash
   python "Perbarui Data AR.py"
   ```
2. Orkestrator akan memvalidasi 14 berkas di `Dapur/`, menyalin `Piutang.xls` (dan `Giro.xls` bila tersedia) ke `Dapur/`, lalu menjalankan Tahap `0` hingga `10`.
3. Bila seluruh tahap berhasil, `9_ARInjectionToSS.py` memperbarui sheet `Piutang` dan `10_AutoOpenBrow.py` otomatis membuka Web App LHT di browser.
4. Tekan **Enter** pada jendela terminal setelah muncul `Program telah selesai di jalankan dan tekan enter untuk keluar.`

> **Eksekusi Modular (Debugging):** Karena skrip `0_`–`10_` menggunakan *path* relatif terhadap `Dapur/`, masuk terlebih dahulu ke folder `Dapur/` (`cd Dapur`) sebelum menjalankan satu skrip tertentu secara terpisah, misalnya `python 5_CompareGiro.py`.

### C. Menggunakan Aplikasi Web Pembuat Tagihan LHT

1. **Atur Identitas Dokumen:** Pilih **Nama Depo**, **Penagih (Sales)**, **Perusahaan** (mengubah tema biru PTM / merah SBB otomatis), **Divisi**, **Tanggal**, dan **Admin**.
2. **Pilih Pelanggan (SmartFill / Manual):**
   - Setiap perubahan **Penagih**, **Tanggal**, atau **Komposisi Minggu** (`Otomatis dari Tanggal` / `Paksa Minggu 1–4`) otomatis mencentang daftar pelanggan sesuai aturan di sheet `conf`.
   - Gunakan kotak pencarian, tombol **Terapkan SmartFill**, **Centang Semua**, atau **Hapus Semua** sesuai kebutuhan.
3. **Saring Faktur & Baris Kosong:**
   - Klik di mana saja pada baris tabel faktur (selain saat menyeleksi teks) untuk mencentang atau membatalkan centang faktur.
   - Klik **Tambah Baris Kosong** / **Hapus Baris Kosong** bila perlu baris tambahan.
   - Aktifkan switch **Edit Manual Baris Kosong** untuk mengetik langsung di sel baris kosong pada kanvas serta memindahkan baris naik/turun menggunakan tombol panah di kanan baris.
   - Aktifkan switch **Merge Kolom (Nilai Faktur, Terbayar, Terhutang)** untuk menampilkan tombol **Merge/Split** pada baris kosong.
4. **Sesuaikan Tampilan Cetak (Opsional):**
   - Pilih target arsip pada **Simpan Data Ke:** (muncul jika multi-target tersedia di sheet `conf`).
   - Pilih ukuran kertas (**Continuous Form / Letter** atau **A4 Landscape**) dan atur **Bold/Normal** global maupun per bagian.
   - Buka **Mode Advance** untuk memilih 1 dari 10 font, mode perhitungan **Umur**, mode **Sortir**, serta ukuran font/baris/kolom (tersimpan otomatis di browser dan dapat diekspor/impor sebagai `Preset_Pengaturan_LHT.json`).
5. **Simpan & Cetak:**
   - **Simpan Spreadsheet**: menyisipkan seluruh baris terpilih (dan baris kosong beserta status *merge*) ke spreadsheet target tepat di atas baris `TOTAL` terakhir.
   - **Cetak Langsung (Browser)** / **Cetak Langsung (PDF)** / **Unduh PDF Saja** / **Simpan & Unduh PDF** (`LHT_<Depo>_<Penagih>_<DD-MM-YYYY>.pdf`).

---

## 🧩 Referensi Lengkap Skrip & Modul

### Orkestrator & Pipeline Python (`Dapur/`)

#### 0. `Perbarui Data AR.py` (Orkestrator Utama)
| Fungsi | Peran & Alur Kerja |
| :--- | :--- |
| `main()` | Mendeteksi `dapur_dir` (bekerja baik dari root maupun dari dalam `Dapur/`), memvalidasi 14 file wajib (`__init__.py`, `0_`–`10_`, `piutang.conf`, `credentials.json`), menyalin `Piutang.xls` (wajib) dan `Giro.xls` (opsional) dengan `shutil.copy2()`, mengeksekusi 11 skrip secara berurutan lewat `subprocess.run(..., cwd=dapur_dir)`, menghentikan loop jika `returncode != 0`, lalu menunggu Enter sebelum keluar. |

#### 1. `Dapur/0_DownloaderMasterData.py`
| Fungsi | Peran & Alur Kerja |
| :--- | :--- |
| `download_sheet(url, output_name)` | Mengambil *spreadsheet ID* di antara `/d/` dan `/`, membentuk endpoint ekspor `.../export?format=xlsx`, mengunduh via `requests.get()`, dan menyimpannya ke `output_name`. |
| `main()` | Membaca seksi `[MASTER]` di `piutang.conf` (`allow_no_value=True, strict=False`). Jika `masdatus = ya` (*case-insensitive*), mengunduh file ke `Master_temp.xlsx`; selain itu proses dilewati. |

#### 2. `Dapur/1_CleanerAcc.py`
| Fungsi | Peran & Alur Kerja |
| :--- | :--- |
| `parse_tgl_faktur(val)` | Mengonversi tanggal objek maupun teks berbahasa Indonesia (`Peb`, `Mei`, `Agu`/`Ags`/`Agt`, `Okt`, `Nop`/`Nov`, `Des`) ke string `%Y-%m-%d %H:%M:%S` (`dayfirst=True`). |
| `baca_excel_adaptif(file_path)` | Membaca Excel `header=None` secara berurutan: `calamine` → `openpyxl` → default engine (`xlrd`). |
| `parse_to_float(val)` | Mengurai string angka format Indonesia maupun internasional (`.` / `,` campuran) menjadi `float`. |
| `clean_data_autofit(input_file, output_file)` | Memindai 150 baris pertama `Piutang.xls` untuk memetakan kolom dengan `header_fallbacks`, membuang baris kosong/subtotal/header berulang (`Total`, `Halaman`, `Page`, `Tanggal`, dll.), menyusun 12 kolom (termasuk 2 kolom bantu `SS`), memformat nominal `#,##0.00` via `xlsxwriter` + *auto-fit*, dan menyimpan `Piutang_clean_temp.xlsx` (sheet `Data Bersih`). |

#### 3. `Dapur/2_CleanerAccGiro.py`
| Fungsi / Logika | Peran & Alur Kerja |
| :--- | :--- |
| `baca_excel_adaptif(file_path)` | Membaca `Giro.xls` tanpa header dengan urutan `calamine` → `openpyxl` → default engine. |
| Parser `[GIRO]` & Ekstraksi | Membaca baris tepat di bawah `[GIRO]` (`idx + 1`) untuk mengecek `giro_stats=ya`. Jika aktif, mengambil baris dengan `>= 9` sel terisi, memetakan 9 kolom (`No. Pelanggan`, `Nama Pelanggan`, `Tgl Faktur`, `No. Faktur. (SO)`, `No. Form`, `Total Diterima`, `Nilai terima`, `Nama Bank`, `Tgl Cek`), mengonversi kolom nominal ke numerik, dan menyimpan `Giro_temp.xlsx`. |

#### 4. `Dapur/3_MergedMaster2Main.py`
| Fungsi | Peran & Alur Kerja |
| :--- | :--- |
| `read_excel_auto(file_path, **kwargs)` | Membaca Excel memakai `python-calamine` (jika terpasang) dengan *fallback* ke `openpyxl`. |
| `find_header_and_read(file_path, sheet_name, required_cols_options)` | Mencari baris header yang memuat seluruh kolom wajib (mendukung daftar alternatif nama kolom). |
| `process_piutang()` | Jika `[MASTER] masdatus = ya`, membangun kamus `lookup_dict` (`mas_col_key` uppercase → `mas_col_ret`) dari `Master_temp.xlsx` sheet `mas_sheet`, memperbarui kolom `Nama Pelanggan` pada `Piutang_clean_temp.xlsx`, dan menyimpan ulang file tersebut. |

#### 5. `Dapur/4_CleanZeroAR.py`
| Logika | Peran & Alur Kerja |
| :--- | :--- |
| Penghapusan `Sisa Piutang == 0` | Membuka `Piutang_clean_temp.xlsx` via `openpyxl`, mencari kolom `Sisa Piutang`, melakukan iterasi dari baris terbawah ke baris 2, mengonversi teks angka format Indonesia ke `float`, menghapus baris bernilai `0.0` dengan `ws.delete_rows()`, dan menyimpan perubahan. |

#### 6. `Dapur/5_CompareGiro.py`
| Fungsi | Peran & Alur Kerja |
| :--- | :--- |
| `baca_excel_adaptif(file_path, sheet_name, header)` | Membaca Excel dengan *fallback* `calamine` → `openpyxl` → default engine. |
| `cek_konfigurasi(config_path)` | Mengecek `[GIRO] giro_stats = ya` dan membaca nilai numerik toleransi `giro_cut`. |
| `proses_pencocokan_giro()` | Menjumlahkan `Nilai terima` di `Giro_temp.xlsx` per pasangan `(No. Pelanggan, No. Faktur. (SO))`, menggabungkannya (*left merge*) ke `Piutang_clean_temp.xlsx`, lalu menghapus baris yang memenuhi `abs(Nilai Faktur - total_nilai_terima) <= giro_cut`. |

#### 7. `Dapur/6_AdjDateFormat.py`
| Fungsi | Peran & Alur Kerja |
| :--- | :--- |
| `read_excel_auto(file_path, **kwargs)` | Membaca Excel memakai `calamine` / `openpyxl`. |
| `ubah_format(nilai)` | Mengonversi `Tgl Faktur` dan `Jatuh Tempo` dari tanggal objek maupun singkatan Indonesia ke format seragam `DD MMM YYYY` (`Jan`, `Feb`, `Mar`, `Apr`, `Mei`, `Jun`, `Jul`, `Agu`, `Sep`, `Okt`, `Nov`, `Des`). |

#### 8. `Dapur/7_HelperSSData.py`
| Fungsi | Peran & Alur Kerja |
| :--- | :--- |
| `hapus_kolom_spesifik(nama_file, kolom_yang_dihapus)` | Mencari dan menghapus kolom `["SS", "SS.1"]` dari `Piutang_clean_temp.xlsx` secara terurut dari kanan ke kiri (`reverse=True`) agar pergeseran indeks tidak merusak penghapusan kolom berikutnya. |

#### 9. `Dapur/8_HelperFraudData.py`
| Fungsi / Logika | Peran & Alur Kerja |
| :--- | :--- |
| `read_excel_auto(file_path, **kwargs)` | Membaca `Piutang_clean_temp.xlsx` memakai `calamine` / `openpyxl`. |
| Filter Regex Fraud | Membaca seksi `[AR]` (`inline_comment_prefixes=('#', ';')`). Jika `ar_data_fraud = ya`, memfilter kolom `Nama Penjual` menggunakan `str.contains(ar_fraud_keyword, case=False, regex=True)` (default `CASE\|FRAUD`), menghapus baris yang cocok, dan memperbarui `Piutang_clean_temp.xlsx`. |

#### 10. `Dapur/9_ARInjectionToSS.py`
| Fungsi | Peran & Alur Kerja |
| :--- | :--- |
| `read_excel_auto(file_path, **kwargs)` | Membaca `Piutang_clean_temp.xlsx` memakai `calamine` / `openpyxl`. |
| `sinkronkan_data_sheets()` | Mengautentikasi `gspread.service_account('credentials.json')`, membuka `url_ss` & worksheet `url_ss_sheet`, menjalankan `batch_clear(['A2:K'])`, menulis hingga 11 kolom pertama (`df.iloc[:, :11]`) mulai `A2` (`USER_ENTERED`), lalu menulis timestamp format `DD MMM YYYY - HH.MM` (singkatan bulan `Ags` untuk Agustus) ke sel `L2`. |

#### 11. `Dapur/10_AutoOpenBrow.py`
| Fungsi | Peran & Alur Kerja |
| :--- | :--- |
| `baca_url_apps(file_path)` | Membaca nilai `url_apps` dari seksi `[URL]` pada `piutang.conf`. |
| `main()` | Membuka `url_apps` di browser default via `webbrowser.open()` (dilewati dengan aman bila URL kosong). |

---

### Backend & Frontend Google Apps Script (`Addon/`)

#### 1. `Addon/Code.gs`
| Fungsi | Peran & Alur Kerja |
| :--- | :--- |
| `doGet()` / `include(filename)` | Menyajikan template `Index` dengan `XFrameOptionsMode.ALLOWALL` (siap disematkan via iframe) serta helper penyertaan `Index-css` dan `Index-js`. |
| `sortServerItemsByMode(itemsArray, sortMode)` | Mengurutkan data berdasarkan mode `nama_az`, `no_faktur` (numeric localeCompare), atau `tgl_faktur` (terlama/umur tertua), menjaga baris kosong selalu di akhir saat sortir default. |
| `getConfData()` | Membaca sheet `conf`: daftar unik `admins`, `penagihs`, `depos`, `perusahaans`, `divisis`, `saveTargets` (kolom `Nama Simpan Data`, `Tautan LHT`, `LHT Sheet`), `headerPerusahaan`, serta `smartFillRules` (memanggil `parseSmartFillFromConfValues`). |
| `getPiutangData()` | Membaca sheet `Piutang` (`row[0]`–`row[9]`), menghitung ulang `umurHari` dan `terbayar = nilaiFaktur - sisaPiutang`, mengambil timestamp dari kolom header `Waktu Pembaruan` (fallback sel `L2`), lalu mengembalikan data terurut `nama_az`. |
| `parseServerManualValue(val)` | Mengonversi input manual Rupiah/angka berformat Indonesia maupun internasional pada baris kosong ke angka numerik sebelum ditulis ke Spreadsheet. |
| `simpanKeSpreadsheetTarget(headerConfig, itemsData)` | Memilih target sesuai `saveTargetId`, mencari kemunculan terakhir teks `'TOTAL'`, menyisipkan baris baru tepat di atasnya (20 kolom `A:T`), menyalin format baris sebelumnya, memecah merge `L:N` sisa salinan format (dengan *donor row* s.d. 15 baris ke atas bila sumber sebelumnya merged), menghapus *data validation*, menulis nilai, lalu menerapkan `merge()` + perataan tengah pada rentang `L:N` untuk baris kosong bertanda `isMergedNilai`. |
| `parseIndoDate(val)` / `formatDateDMY(val)` | Parsing tanggal objek/Indonesia/slash dan pemformatan ke `DD/MM/YYYY`. |

#### 2. `Addon/Smartfill.gs`
| Fungsi | Peran & Alur Kerja |
| :--- | :--- |
| `getSmartFillData()` | Endpoint mandiri untuk membaca aturan SmartFill dari sheet `conf`. |
| `parseSmartFillFromConfValues(values)` | Menemukan kolom `Nama Penagih`, `Minggu`, `Hari`, dan `No. Pelanggan` / `No Pelanggan` secara dinamis dari baris header lalu memecah kode pelanggan berdasarkan delimiter pipa `\|`. |
| `normalizeHariName(hariStr)` | Menyeragamkan nama hari Indonesia (termasuk variasi apostrof `jumat` → `"Jum'at"` dan `ahad` → `"Minggu"`). |

#### 3. `Addon/Index.html`, `Index-css.html`, `Index-js.html`
| Kelompok Fungsi (`Index-js.html`) | Peran & Alur Kerja |
| :--- | :--- |
| **Tema & UI Kustom** (`applyCompanyTheme`, `initCustomSelect`, `showNotification`, `showConfirmModal`) | Penggantian tema PTM (biru) / SBB (merah), dropdown aksesibel bernavigasi keyboard dengan auto dropup/align-right, toast notification ber-progress bar, dan modal konfirmasi. |
| **Konfigurasi Advance & Preset** (`mergeAdvanceConfig`, `setSectionFontWeight`, `onPaperOrBoldChange`, `exportAdvancePreset`, `importAdvancePreset`, `resetAdvanceToDefault`) | Manajemen `localStorage` (`LHT_ADVANCE_SETTINGS_V1`), sinkronisasi 4 toggle *Bold/Normal* per bagian dan 2 master checkbox, 10 font Google/PDF, serta ekspor/impor `Preset_Pengaturan_LHT.json`. |
| **Perhitungan Umur & Sortir** (`recalculateItemsUmur`, `sortItemsByCustomerAZ`, `syncSortModeBadges`) | Menghitung ulang umur faktur dari server atau dari `confTanggal` serta mengurutkan baris sesuai `nama_az` / `no_faktur` / `tgl_faktur`. |
| **SmartFill & Seleksi Aman** (`getMingguAndHariFromDate`, `applySmartFill`, `handleSafeRowClick`, `syncMasterCheckboxState`) | Menentukan minggu ke-1 s.d. ke-4 (`Math.ceil(day / 7)` maks 4) dan hari kunjungan, mencentang pelanggan otomatis, mengingat faktur tidak tercentang (`uncheckedInvoiceKeys`), serta melindungi aksi seleksi teks dari klik toggle baris. |
| **Kontrol Baris Kosong** (`addEmptyRow`, `removeEmptyRow`, `onEmptyRowModeChange`, `moveEmptyRow`, `toggleEmptyRowMerge`, `bindEmptyRowCellEvents`, `updatePageFooterTotals`) | Pengelolaan array `customEmptyRows`, posisi *pinned* via panah atas/bawah sambil menomori ulang `No.`, penggabungan/pemisahan kolom `Nilai Faktur`/`Terbayar`/`Terhutang`, *contenteditable* dengan pemformatan Rupiah otomatis saat blur, dan pembaruan total footer instan. |
| **Render Kanvas & PDF Vektor** (`renderPDFPreview`, `executeSaveProcess`, `generateAndDownloadPDF`, `handleDirectPrintBrowser`, `handleDirectPrintPDF`) | Paginasi otomatis maksimal **17 baris/halaman**, sinkronisasi proporsi lebar kolom ke HTML & `jsPDF-AutoTable`, pengiriman `itemsToSave` dengan `preserveRowOrder: true` ke `simpanKeSpreadsheetTarget()`, serta ekspor/cetak PDF vektor. |

---

## ⚙️ Referensi Konfigurasi & Skema Data

### 1. Parameter Lengkap `Dapur/piutang.conf`

| Seksi | Parameter | Nilai Default | Digunakan Oleh | Deskripsi |
| :--- | :--- | :--- | :--- | :--- |
| `[GIRO]` | `giro_stats` | `Ya` | Tahap 2, Tahap 5 | `Ya` untuk memproses `Giro.xls` & memotong faktur klop; selain itu dilewati. *(Wajib berada tepat di baris pertama bawah `[GIRO]`)* |
| `[GIRO]` | `giro_cut` | `1000` | Tahap 5 | Batas toleransi selisih (Rupiah) antara `Nilai Faktur` dan total `Nilai terima` Giro. |
| `[URL]` | `url_ss` | `https://docs.google.com/spreadsheets/d/...` | Tahap 9 | URL Google Spreadsheet database tujuan injeksi piutang. |
| `[URL]` | `url_ss_sheet` | `Piutang` | Tahap 9 | Nama sheet tujuan penyimpanan data bersih piutang. |
| `[URL]` | `url_apps` | `https://script.google.com/macros/s/.../exec` | Tahap 10 | URL deployment Web App LHT yang dibuka otomatis di browser setelah sync (opsional). |
| `[MASTER]` | `masdatus` | `Ya` | Tahap 0, Tahap 3 | `Ya` untuk mengunduh Master Data & menyinkronkan `Nama Pelanggan`; selain itu dilewati. |
| `[MASTER]` | `url` | `https://docs.google.com/spreadsheets/d/...` | Tahap 0 | URL Google Spreadsheet Master Data (harus dapat diekspor sebagai `.xlsx`). |
| `[MASTER]` | `mas_sheet` | `MIRROR PCMO` | Tahap 3 | Nama sheet referensi di dalam `Master_temp.xlsx`. |
| `[MASTER]` | `mas_col_key` | `NOPEL` | Tahap 3 | Nama kolom kode pelanggan kunci pada Master Data. |
| `[MASTER]` | `mas_col_ret` | `NAMA PELANGGAN` | Tahap 3 | Nama kolom nama pelanggan yang diambil dari Master Data. |
| `[AR]` | `ar_data_fraud` | `Ya` | Tahap 8 | `Ya` untuk mengaktifkan penghapusan data bermasalah/fraud berdasarkan kata kunci. |
| `[AR]` | `ar_fraud_keyword` | `CASE\|FRAUD` | Tahap 8 | Pola **regex** (*case-insensitive*) untuk mencocokkan teks pada kolom `Nama Penjual`. Gunakan `\|` untuk memisahkan beberapa kata kunci. |

### 2. Pemetaan 20 Kolom Simpan Target LHT (`Code.gs` → Spreadsheet Tujuan)

| Kolom | Isi Data | Sumber / Catatan |
| :---: | :--- | :--- |
| `A`–`E` | `Perusahaan`, `Penagih`, `Divisi`, `Tanggal (DD/MM/YYYY)`, `Admin` | Header aktif (diisi juga pada baris kosong karena `ISI_IDENTITAS_PADA_BARIS_KOSONG = true`). |
| `F` | `No.` | Nomor urut kanvas (1..N, karena `GUNAKAN_NOMOR_KANVAS = true`). |
| `G`–`K` | `No. Pelanggan`, `Nama Pelanggan`, `Umur`, `No. Faktur`, `Tgl. Faktur` | Dari baris piutang atau input manual baris kosong. |
| `L`–`N` | `Nilai Faktur`, `Terbayar`, `Terhutang` | Nilai angka (atau di-merge menjadi teks tengah bila `isMergedNilai = true`). |
| `O`–`T` | `BG / Bank`, `No. BG / Rek.`, `Tgl Bayar`, `Nilai TF/BG`, `Nilai Tunai`, `Ket` | Kosong untuk faktur otomatis; dapat diisi manual pada baris kosong di kanvas. |

### 3. Properti Konfigurasi Browser (`localStorage: LHT_ADVANCE_SETTINGS_V1`)

Default utama di `Index-js.html`:
- `paperSize`: `'letter'` (`279 × 216 mm`) | opsi lain `'a4'` (`297 × 210 mm`)
- `forceAllBold`: `true`, `forceAllNormal`: `false`, `sectionBold`: `{ header: true, tableHead: true, tableBody: true, tableFoot: true }`
- `fontFamily`: `'Inter'` (dari 10 font tersedia)
- `dynamicAgeByDate`: `false` (default real-time server)
- `sortMode`: `'nama_az'` (`'nama_az'`, `'no_faktur'`, `'tgl_faktur'`)
- `infoColWidths`: 8 rasio kolom header (`[6, 24, 10, 18, 6, 10, 8, 18]`)
- `colWidths`: 15 rasio kolom data (`[2.2, 5.1, 15.4, 3.1, 6.0, 6.6, 7.2, 7.2, 7.2, 5.1, 5.1, 3.1, 7.6, 7.6, 6.2]`)

---

## 🔧 Penanganan Masalah Umum (Troubleshooting)

| Masalah / Pesan Error | Penyebab Umum | Solusi |
| :--- | :--- | :--- |
| `[ERROR] Proses digagalkan! Berkas berikut tidak ditemukan di folder Dapur:` | Salah satu dari 14 berkas wajib (termasuk `8_HelperFraudData.py`–`10_AutoOpenBrow.py`, `piutang.conf`, atau `credentials.json`) tidak ada di `Dapur/`. | Pastikan seluruh 14 berkas berada di dalam folder `Dapur/` dengan nama persis. |
| `[ERROR] Berkas wajib 'Piutang.xls' nggak ditemukan di folder utama!` | `Piutang.xls` diletakkan hanya di `Dapur/` atau salah penamaan. | Simpan `Piutang.xls` sejajar dengan `Perbarui Data AR.py`. |
| `--> Error: Kolom No. Faktur tidak ditemukan.` (`1_CleanerAcc.py`) | Format ekspor `Piutang.xls` tidak sesuai standar (mis. `Merge cells` atau `Continuous` tercentang). | Ekspor ulang dari Accurate mengikuti `Ekspor Data.png` (centang **hanya** `Fast export`, *Page range* `All`). |
| Proses Giro ter-skip padahal sudah ditulis `giro_stats = Ya` | Ada baris kosong atau komentar tepat di antara `[GIRO]` dan `giro_stats = Ya`. | Pastikan `giro_stats = Ya` tepat satu baris di bawah `[GIRO]`. |
| `Gagal mengunduh Master_temp.xlsx` (`0_DownloaderMasterData.py`) | `url` di `[MASTER]` kosong/salah atau izin berbagi spreadsheet belum terbuka. | Isi URL Spreadsheet Master yang valid dan aktifkan *Anyone with the link can view*. |
| `SpreadsheetNotFound` / `PermissionError` (`9_ARInjectionToSS.py`) | `url_ss` salah atau email *Service Account* belum diberi akses Editor. | Bagikan Spreadsheet database ke `client_email` di `Dapur/credentials.json` sebagai **Editor**. |
| Dropdown `Simpan Data Ke:` tidak muncul di Web App | Kolom header `Nama Simpan Data`, `Tautan LHT`, dan `LHT Sheet` pada sheet `conf` belum lengkap terisi. | Lengkapi ketiga kolom tersebut pada sheet `conf` (default kolom I, J, K) minimal satu baris valid. |
| Error `Index-css` / `Index-js` tidak ditemukan saat membuka Web App | Nama berkas HTML di editor Apps Script berbeda huruf besar/kecil atau masih memakai 1 file lama. | Pastikan di Apps Script tersedia persis `Index`, `Index-css`, dan `Index-js` (HTML), lalu *Deploy > Manage deployments > New version*. |
| Ukuran kertas saat klik **Cetak Langsung (Browser)** selalu A4 | Aturan CSS `@media print` menggunakan `@page { size: A4 landscape; margin: 5mm; }`. | Jika menggunakan kertas *Continuous Form / Letter*, gunakan tombol **Cetak Langsung (PDF)** atau sesuaikan ukuran kertas di dialog printer/PDF. |
| Baris baru yang tersimpan ke Google Sheets tetap menempel *merge* pada `L:N` | Tidak ada baris non-merged dalam 15 baris di atas posisi `TOTAL` untuk dijadikan format donor. | Pastikan terdapat minimal satu baris faktur normal di area atas `TOTAL` sebelum menyimpan. |

---

## 🤝 Kontribusi & Lisensi

### Alur Kontribusi
1. *Fork* repositori ini dan buat *branch* fitur baru (`git checkout -b fitur/nama-fitur`).
2. Pastikan setiap penambahan/perubahan skrip di `Dapur/` disinkronkan dengan daftar `required_files` dan `scripts_to_run` pada `Perbarui Data AR.py`.
3. Jangan pernah melakukan *commit* berkas `Dapur/credentials.json` asli, `Piutang.xls`, `Giro.xls`, atau file `*temp.xlsx`.
4. Ajukan *Pull Request* dengan deskripsi perubahan dan hasil pengujian.

### Lisensi & Kontak
- **Maintainer:** `me@ihfandica.com`
- **Lisensi:** Proyek ini dikembangkan untuk keperluan internal perusahaan. Silakan sesuaikan distribusi dan penggunaan dengan kebijakan organisasi Anda.

---

*Dikembangkan oleh [ACC-TAX-REIGHTEEN](https://github.com/ACC-TAX-REIGHTEEN)*
