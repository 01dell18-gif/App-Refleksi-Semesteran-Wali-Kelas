# Portal Refleksi Pembagian Rapor & Generator Paket Dokumen (`.docx` & `.pdf`)

**Versi Saat Ini:** `v2.5.0` (Final Release)

Aplikasi web terintegrasi berbasis **HTML5/JavaScript** dan **Google Apps Script (Google Spreadsheet)** untuk mengelola pengisian **Kartu Refleksi Diri Siswa** dan **Kartu Refleksi Orang Tua / Wali** secara daring, sekaligus menghasilkan **Profil Capaian Belajar** dan paket dokumen cetak **Microsoft Word (`.docx`)** secara otomatis.

---

## 1. Informasi & Fitur Utama Aplikasi

1. **Portal Pengisian Publik (Siswa & Orang Tua / Wali)**
   - **Pencarian Nama Siswa Cepat (*Autocomplete*)**: Menampilkan daftar siswa beserta informasi **NIS**, **NISN**, dan **Kelas** langsung dari database Google Spreadsheet.
   - **Kartu Refleksi Diri Siswa**: Formulir 5 butir refleksi perjalanan belajar siswa selama satu semester.
   - **Kartu Refleksi Orang Tua / Wali + TTD Digital Wajib**: Formulir 5 butir refleksi pendampingan orang tua dilengkapi kanvas **Tanda Tangan (TTD) Digital** interaktif (mendukung layar sentuh *smartphone*/tablet maupun *mouse* komputer) yang wajib diisi sebelum data disimpan.
   - **Pratinjau Dokumen *Real-Time***: Menampilkan tata letak dokumen asli secara langsung saat formulir diisi.
   - **Otomatisasi PDF Profil Capaian Belajar (Khusus Orang Tua)**: Sesaat setelah orang tua mengirim refleksi dan data tersimpan ke Spreadsheet, aplikasi menampilkan jendela **Profil Capaian Belajar** anak dan mengunduhnya secara otomatis dalam format **`.pdf`**.

2. **Deteksi Semester & Tahun Pelajaran Otomatis**
   - Sistem membaca tanggal pengisian secara otomatis:
     - **Januari – Juni** $\rightarrow$ Otomatis terdeteksi sebagai **Semester Genap** (Tahun Pelajaran `Tahun-1 / Tahun`).
     - **Juli – Desember** $\rightarrow$ Otomatis terdeteksi sebagai **Semester Ganjil** (Tahun Pelajaran `Tahun / Tahun+1`).

3. **Panel Wali Kelas / Admin (Terlindungi Password)**
   - Dilindungi autentikasi password yang tersimpan pada Google Spreadsheet (**Sheet `Pengaturan` Kolom B**).
   - **Parser Excel Leger e-Rapor Cerdas**: Membaca file leger nilai (`.xlsx` / `.xls`), mendeteksi daftar siswa, nilai per mata pelajaran, serta mencocokkan kode mata pelajaran dengan daftar **`KETERANGAN MAPEL :`** secara berurutan (termasuk menangani kode ganda seperti `BI` pertama untuk *Bahasa Indonesia* dan `BI` kedua untuk *Bahasa Inggris*).
   - **Sinkronisasi Database Penuh & Reset Data (`Hapus Data`)**: Menyimpan data master siswa, daftar mata pelajaran, dan rekap nilai ke Google Spreadsheet, menarik isian refleksi terbaru, serta menyediakan tombol **Hapus Data** (dengan modal konfirmasi dan verifikasi password) untuk mengosongkan seluruh data operasional agar database dapat digunakan ulang tanpa menghapus sheet `Pengaturan`.
   - **Generator Paket Word (`.docx`) Siap Cetak**: Menghasilkan satu file `.docx` ukuran A4 berisi **3 halaman per siswa** (Halaman 1: *Profil Capaian Belajar*, Halaman 2: *Kartu Refleksi Diri Siswa*, Halaman 3: *Kartu Refleksi Orang Tua* lengkap dengan centang jawaban, teks refleksi, dan gambar TTD digital dari database).

4. **Antarmuka Responsif Desktop & Mode Mobile + Info Versi**
   - Dilengkapi **Bottom Navigation Bar** mengambang di bagian bawah layar ponsel (*Form Siswa*, *Orang Tua*, *Wali Kelas*) serta **Tab Switcher Mobile** (*Isi Formulir* vs *Pratinjau Dokumen*).
   - Dilengkapi penanda **Versi Aplikasi (`Versi 2.5.0`)** di bagian *footer* (tampil pada mode desktop maupun mobile) yang menampilkan *popup* minimalis berisi rincian fitur saat diklik.

---

## 2. Teknik & Arsitektur Pembuatan Aplikasi

Aplikasi dibangun dengan arsitektur **Single-Page Application (SPA)** tanpa ketergantungan *framework* berat agar mudah di-hosting baik langsung di **Google Apps Script Web App** maupun di **GitHub Pages / hosting statis**:

| Lapisan | Teknologi / Pustaka | Fungsi Teknis |
| :--- | :--- | :--- |
| **Struktur & Styling** | HTML5, Tailwind CSS (CDN), Google Fonts (`Inter`), Lucide Icons | Antarmuka responsif *mobile-first* dengan skema warna institusional biru tua (`#164B70`) dan aksen kuning emas (`#F6C900`). |
| **Parser Excel Leger** | `SheetJS (xlsx.full.min.js)` | Membaca *workbook* Excel di sisi klien, mengurai *merged cells* header 2 tingkat, dan memetakan antrean *FIFO* (`First-In, First-Out`) pada blok `KETERANGAN MAPEL :`. |
| **Generator DOCX** | `docx.js (v8.5.0)` & `FileSaver.js` | Menyusun dokumen Microsoft Word A4 secara programatik (header bergaris tegas, tabel identitas, kotak refleksi, catatan apresiasi otomatis, dan penyisipan gambar PNG TTD digital). |
| **Generator PDF** | `html2pdf.js (v0.10.1)` | Mengonversi tampilan kartu *Profil Capaian Belajar* anak menjadi file PDF yang langsung terunduh pada perangkat orang tua. |
| **TTD Digital** | HTML5 `<canvas>` API | Menangkap goresan *pointer* (`mousedown`/`mousemove` & `touchstart`/`touchmove`) menjadi citra `image/png` Base64 Data URL. |
| **Backend & API** | Google Apps Script (`Code.gs`) | Menyediakan komunikasi ganda: RPC langsung (`google.script.run`) saat diakses dari URL `/exec`, serta REST JSON (`doGet` / `doPost`) untuk akses eksternal. |
| **Database** | Google Spreadsheet (6 Sheet) | Penyimpanan terstruktur untuk konfigurasi, data master siswa, data mapel, rekap nilai leger, dan hasil refleksi siswa/orang tua. |

### Struktur Sheet pada Google Spreadsheet

1. **`Pengaturan`** *(Tetap aman saat tombol Hapus Data dijalankan)*:
   - Sel `A2`: URL Web App Google Apps Script (`.../exec`).
   - Sel `B2`: Password login Panel Wali Kelas (default awal: `admin123`).
2. **`Data_Siswa`**: `NIS`, `NISN`, `Nama Siswa`, `Kelas`.
3. **`Data_Mapel`**: `No`, `Kode Mapel`, `Mata Pelajaran` (nama lengkap), `Kelas`.
4. **`Nilai_Leger`**: `NIS`, `NISN`, `Nama Siswa`, `Kelas`, `Rata-Rata`, `3 Mapel Tertinggi`, `Perlu Ditingkatkan`, diikuti kolom nilai setiap mata pelajaran.
5. **`Refleksi_Siswa`**: `Timestamp`, `NIS`, `NISN`, `Nama Siswa`, `Kelas`, serta jawaban pertanyaan 1–5.
6. **`Refleksi_Orang_Tua`**: `Timestamp`, `NIS`, `NISN`, `Nama Anak`, `Kelas`, `Nama Orang Tua/Wali`, jawaban pertanyaan 1–5, serta kolom ke-12 `TTD Digital Orang Tua` (Base64 PNG).

---

## 3. Alur Kerja Aplikasi (*End-to-End Flow*)

```text
[1. WALI KELAS]
   Login Password (Sheet Pengaturan) ──► (Opsional: Klik "Hapus Data" untuk reset database)
        │
        ▼
   Unggah Excel Leger (.xlsx) ──► Parser Membaca Siswa, Nilai & "KETERANGAN MAPEL :"
        │
        ▼
   Klik "Simpan Data Siswa, Mapel & Nilai ke Database"
        │
        ▼
[2. DATABASE GOOGLE SPREADSHEET] ◄── Terisi: Data_Siswa, Data_Mapel, Nilai_Leger
        │
        ├───────────────────────────────────────────┐
        ▼                                           ▼
[3A. FORM PUBLIK: SISWA]                   [3B. FORM PUBLIK: ORANG TUA]
   Pilih Nama Siswa ──► Isi Refleksi          Pilih Nama Anak ──► Isi Refleksi + TTD Digital
        │                                           │
        ▼                                           ▼
   Simpan ke Sheet "Refleksi_Siswa"           Simpan ke Sheet "Refleksi_Orang_Tua"
                                                    │
                                                    ▼
                                              Auto Tampil & Unduh PDF
                                              "Profil Capaian Belajar Anak"
        │                                           │
        └─────────────────────┬─────────────────────┘
                              ▼
[4. WALI KELAS: CETAK PAKET RAPOR]
   Buka Menu "Wali Kelas / Unduh DOCX" (atau klik "Muat Ulang Database")
        │
        ▼
   Pratinjau A4 Otomatis Memuat Nilai + Refleksi Siswa + Refleksi Ortu + TTD Digital
        │
        ▼
   Klik "Unduh Paket_Refleksi_Rapor_Semester_[Ganjil/Genap].docx" (3 Halaman / Siswa)
```

---

## 4. Cara Penerapan (*Deployment*)

### Langkah A: Menyiapkan Database & Google Apps Script

1. Buka [Google Drive](https://drive.google.com) dan buat sebuah **Google Spreadsheet** baru.
2. Salin **Spreadsheet ID** dari bilah alamat browser Anda:
   `https://docs.google.com/spreadsheets/d/`**`[SPREADSHEET_ID]`**`/edit`
3. Di dalam Google Spreadsheet tersebut, klik menu **Ekstensi (Extensions) > Apps Script**.
4. Pada file **`Code.gs`**, tempelkan seluruh kode `Code.gs` terbaru, lalu pastikan baris paling atas memuat ID Spreadsheet Anda:
   ```javascript
   var SPREADSHEET_ID = 'MASUKKAN_ID_SPREADSHEET_ANDA_DI_SINI';
   ```
5. Pada panel kiri editor Apps Script, klik tanda **`+` (Tambah file) > HTML**, beri nama **`Index`** (akan tersimpan sebagai `Index.html`), lalu tempelkan seluruh kode dari **`index.html`**.
6. Tekan **Ctrl + S** untuk menyimpan semua file.
7. Pada bilah atas editor Apps Script, pilih fungsi **`setupSheets`** lalu klik **Jalankan (Run)**. Lakukan otorisasi izin akses akun Google (*Review Permissions > Lanjutan > Buka proyek > Izinkan*) hingga ke-6 sheet otomatis terbentuk di Spreadsheet.
8. Klik tombol **Terapkan (Deploy) > Deployment baru (New deployment)**:
   - Klik ikon roda gigi di samping *Pilih jenis* $\rightarrow$ pilih **Aplikasi web (Web app)**.
   - **Deskripsi**: `Portal Refleksi Rapor v2.5.0`
   - **Jalankan sebagai (*Execute as*)**: `Saya (Me)`
   - **Yang memiliki akses (*Who has access*)**: `Siapa saja (Anyone)`
   - Klik **Terapkan (Deploy)** dan salin **URL Aplikasi Web (`https://script.google.com/macros/s/.../exec`)**.
9. Buka Google Spreadsheet Anda, masuk ke sheet **`Pengaturan`**:
   - Tempelkan URL `/exec` tersebut pada sel **`A2`**.
   - Ubah password Wali Kelas pada sel **`B2`** sesuai kebutuhan (default: `admin123`).

### Langkah B: Jika Menggunakan Hosting Tambahan (GitHub Pages)

Jika file `index.html` juga dipublikasikan melalui GitHub Pages atau web server statis:
1. Buka file `index.html` dan ubah nilai konstanta `DEFAULT_WEB_APP_URL` menjadi URL `/exec` milik Anda.
2. Alternatif tanpa mengubah kode: buka halaman GitHub Pages dengan menambahkan parameter `?api=URL_EXEC_ANDA` di akhir alamat URL.

### Langkah C: Prosedur Pembaruan Kode (*Update Deployment*)

Setiap kali Anda mengubah isi `Code.gs` atau `Index.html` di Google Apps Script:
1. Simpan perubahan dengan **Ctrl + S**.
2. Klik **Terapkan (Deploy) > Kelola deployment (Manage deployments)**.
3. Klik ikon **Edit (pensil)** pada deployment aktif.
4. Pada dropdown **Versi (*Version*)**, pilih **Versi baru (*New version*)**.
5. Klik **Terapkan (Deploy)**. URL `/exec` tetap sama dan langsung menjalankan kode terbaru.

---

## 5. Panduan Penggunaan Menu Wali Kelas (`Wali Kelas / Unduh DOCX`)

Saat masuk ke menu **Wali Kelas / Unduh DOCX**, perhatikan hal-hal berikut:

1. **Autentikasi Password**
   - Masukkan password yang tercatat pada **Sheet `Pengaturan` sel `B2`**.

2. **Format File Excel Leger yang Diunggah (`.xlsx` / `.xls`)**
   - **Header Tabel Utama**: Memiliki kolom `NIS`, `NISN`, `Nama Siswa` (atau `Nama Peserta Didik`), serta kolom grup **`MATA PELAJARAN`** yang di bawahnya berisi kode-kode mata pelajaran (contoh: `PAHDBP`, `PAIDBP`, `PAKDBP`, `PP`, `BI`, `MLBD`, `S`, `PJODK`, `BI`, `MU`, `KIDK`, `KD`, `SL`, dsb.). Kolom `Ketidakhadiran` (`Sakit`, `Izin`, `Alpha`) dan `Ekstra Kurikuler` akan diabaikan secara otomatis.
   - **Blok `KETERANGAN MAPEL :`**: Di bagian bawah/samping tabel nilai harus terdapat judul **`KETERANGAN MAPEL :`** yang diikuti daftar pasangan `KODE : Nama Lengkap Mata Pelajaran`.
     - *Catatan Kode Ganda*: Jika terdapat kode yang sama lebih dari satu kali (misalnya `BI : Bahasa Indonesia` pada urutan pertama dan `BI : Bahasa Inggris` pada urutan kedua, atau `PAKDBP` untuk Kristen dan Katholik), sistem otomatis memetakannya secara berurutan sesuai kolom tabel dari kiri ke kanan.

3. **Data Metadata yang Dapat Disesuaikan**
   - **Kelas**: Terisi otomatis dari nama file/sheet Excel atau database (contoh: `XI DKV 2`). Dapat diubah manual jika diperlukan.
   - **Semester**: Terisi otomatis (`Genap` untuk Jan–Jun, `Ganjil` untuk Jul–Des), dapat diubah melalui pilihan dropdown.
   - **Tahun Pelajaran**: Terisi otomatis sesuai kalender akademik (contoh: `2026/2027`).

4. **Fungsi Tombol Aksi pada Panel Wali Kelas**
   - **Simpan Data Siswa, Mapel & Nilai ke Database**: Wajib ditekan setelah mengunggah file Excel baru agar daftar nama siswa muncul pada formulir publik dan profil nilai anak tersedia untuk unduhan PDF orang tua.
   - **Muat Ulang Database**: Tekan tombol ini untuk menarik data refleksi siswa dan orang tua terbaru yang baru saja dikirim melalui formulir publik.
   - **Hapus Data**: Mengosongkan seluruh isi data operasional (`Data_Siswa`, `Data_Mapel`, `Nilai_Leger`, `Refleksi_Siswa`, `Refleksi_Orang_Tua`) dengan modal konfirmasi agar database siap digunakan ulang untuk kelas/semester baru. Sheet `Pengaturan` (URL Web App & Password) **tetap aman dan tidak dihapus**.
   - **Unduh `Paket_Refleksi_Rapor_Semester_[Ganjil/Genap].docx`**: Menghasilkan dokumen Word seluruh siswa (3 halaman per siswa) yang siap dicetak.

---

## 6. Prosedur Jika Menggunakan Database (Google Spreadsheet) Baru

Apabila Anda mengganti database ke Google Spreadsheet yang baru (misalnya untuk tahun ajaran baru, kelas berbeda, atau sekolah lain), lakukan langkah-langkah berikut secara berurutan:

1. **Siapkan Spreadsheet Baru**
   - Buat file Google Spreadsheet baru dan salin **Spreadsheet ID** dari URL-nya.
2. **Perbarui `SPREADSHEET_ID` di `Code.gs`**
   - Buka proyek Google Apps Script Anda, ganti nilai `var SPREADSHEET_ID = '...';` di bagian atas `Code.gs` dengan ID Spreadsheet yang baru, lalu tekan **Ctrl + S**.
3. **Inisialisasi Struktur 6 Sheet**
   - Pilih fungsi **`setupSheets`** di editor Apps Script dan klik **Jalankan (Run)** (lakukan otorisasi jika diminta). Pastikan ke-6 sheet (`Pengaturan`, `Refleksi_Siswa`, `Refleksi_Orang_Tua`, `Data_Siswa`, `Data_Mapel`, `Nilai_Leger`) muncul di Spreadsheet baru.
4. **Deploy Ulang & Isi Sheet `Pengaturan`**
   - Klik **Terapkan > Kelola deployment > Edit (pensil) > Versi baru > Terapkan** (atau buat *Deployment baru* jika menggunakan proyek Apps Script baru).
   - Salin URL `/exec` ke sheet **`Pengaturan` sel `A2`** pada Spreadsheet baru, dan isi password Wali Kelas pada sel **`B2`**.
   - *(Jika memakai hosting luar seperti GitHub Pages, perbarui juga `DEFAULT_WEB_APP_URL` di `index.html`).*
5. **Unggah Ulang Data Leger Kelas**
   - Buka aplikasi web, masuk ke menu **Wali Kelas / Unduh DOCX** menggunakan password baru pada sel `B2`.
   - Unggah file Excel leger kelas, periksa daftar siswa dan mata pelajaran yang terdeteksi, lalu klik **Simpan Data Siswa, Mapel & Nilai ke Database**.

---

## 7. Riwayat Pembaruan (*Changelog*)

> **Aturan Pemeliharaan Dokumentasi**: File `Readme.md` ini wajib selalu diperbarui setiap kali terdapat perubahan fitur, struktur sheet database, atau alur kerja pada `Code.gs` maupun `index.html`.

### `v2.5.0` (Final Release)
- **Tombol Hapus Data pada Menu Wali Kelas**: Menambahkan tombol **Hapus Data** lengkap dengan modal konfirmasi dan verifikasi password di sisi server (`Code.gs`) untuk mengosongkan 5 sheet operasional (`Data_Siswa`, `Data_Mapel`, `Nilai_Leger`, `Refleksi_Siswa`, `Refleksi_Orang_Tua`) serta mereset tampilan aplikasi secara menyeluruh tanpa menyentuh sheet `Pengaturan`.
- **Badge Versi di Footer & Popup Minimalis**: Menambahkan indikator `Versi 2.5.0` di bagian *footer* (terlihat baik di mode desktop maupun di atas *bottom navigation bar* pada mode mobile) yang membuka *popup* minimalis daftar fitur ketika diklik.

### `v2.4.0`
- **Mode Mobile & Bottom Navigation Bar**: Penambahan navigasi bawah khusus layar ponsel (*Form Siswa*, *Orang Tua*, *Wali Kelas*), *Mobile Tab Switcher* (*Isi Formulir* vs *Pratinjau Dokumen*), serta meta *viewport* pada respons `HtmlService` Google Apps Script.

### `v2.3.0`
- **TTD Digital Orang Tua & Auto PDF Profil Anak**: Kanvas tanda tangan digital wajib pada form orang tua, penyimpanan ke kolom ke-12 `Refleksi_Orang_Tua`, penyisipan gambar TTD ke Pratinjau A4 dan `.docx`, serta tampilan & unduh otomatis PDF *Profil Capaian Belajar* anak setelah orang tua menyimpan refleksi.

### `v2.2.0`
- **Deteksi Semester Otomatis & Penyempurnaan Parser Excel**: Otomatisasi Semester Genap (Jan–Jun) dan Ganjil (Jul–Des), pembacaan antrean berurutan untuk blok `KETERANGAN MAPEL :` (termasuk kode ganda `BI` ke-1 dan `BI` ke-2), serta keselarasan tata letak `.docx` dengan Pratinjau A4.
