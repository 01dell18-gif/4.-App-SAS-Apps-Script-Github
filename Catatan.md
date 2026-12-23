# CATATAN PENTING ARSITEKTUR & KONFIGURASI SISTEM (WAJIB BACA)

> [!CAUTION]
> **WAJIB DIBACA TERLEBIH DAHULU** sebelum melakukan pembaruan, penambahan fitur, atau deploy ulang aplikasi **Web SAS SMK NEGERI FYJ CHANNEL**.
> Semua pengaturan di bawah ini adalah pedoman utama arsitektur **Dual-Host (Frontend Statis + Backend Google Apps Script)**, konektivitas lintas domain, akses publik anonim, ekspor PDF/ZIP, dan stabilitas database Spreadsheet.

---

## 1. Ringkasan Konfigurasi Proyek Aktif (`v2.1.0 / Build 77`)

- **Arsitektur**: Dual-Host (Frontend HTML/CSS/JS Statis di GitHub Pages / Google Sites / Hosting Luar ↔ Backend REST/JSON di Google Apps Script).
- **Spreadsheet Database ID (`TARGET_SPREADSHEET_ID`)**:
  `1bLVQn2TkwWjfDiFdZGocHjQfgB2YoUJ7Rd9fdYVG8WY`
  URL: `https://docs.google.com/spreadsheets/d/1bLVQn2TkwWjfDiFdZGocHjQfgB2YoUJ7Rd9fdYVG8WY/edit?usp=sharing`
- **Folder Google Drive Upload & Arsip (`TARGET_DRIVE_FOLDER_ID`)**:
  `1eKqF0XxdMAK9_57jTkkkQ_t-553NsRLf`
  URL: `https://drive.google.com/drive/folders/1eKqF0XxdMAK9_57jTkkkQ_t-553NsRLf?usp=sharing`
- **Google Apps Script Project ID (`backend/.clasp.json`)**:
  `1T6gku6y8Lgre5nJlllgJkMULa4yANjdaTCscvFGlv499S7zqT5c9ODxz`
  URL: `https://script.google.com/u/0/home/projects/1T6gku6y8Lgre5nJlllgJkMULa4yANjdaTCscvFGlv499S7zqT5c9ODxz/edit`
- **URL Deploy Resmi Web App (`/exec`)**:
  `https://script.google.com/macros/s/AKfycbxel2aoObpLLQV4f9eeOGg_vLSY5vp1lYq9ecMZp-zaNU-Q2qQpwCj_yj01oDmsQEAO/exec`
- **Aset Logo & Kop Surat Default (Dipertahankan)**:
  - **Logo Sekolah**: `https://drive.google.com/thumbnail?id=1GUfUommgYjV-cnhU0tTB8kRJy8iXagkI&sz=w1600` (`1GUfUommgYjV-cnhU0tTB8kRJy8iXagkI`)
  - **Kop Surat**: `https://drive.google.com/thumbnail?id=1QXtnYwIrCc-pihDUoidjkRW5UVWykOn-&sz=w1600` (`1QXtnYwIrCc-pihDUoidjkRW5UVWykOn-`)

---

## 2. Struktur File & Modul Dual-Host

### A. Frontend Statis (Root `rubah/` — Siap GitHub Pages / Google Sites)
- `.nojekyll`: Mencegah GitHub Pages mengabaikan folder/file tertentu.
- **21 Halaman HTML Modular** (tanpa tag server-side `<?...?>`):
  - Publik: `index.html`, `dhba.html`, `arsip.html`, `pakta-integritas.html`, `login.html`, `preview.html`
  - Admin: `admin-dashboard.html`, `admin-kelas.html`, `admin-siswa.html`, `admin-guru.html`, `admin-mapel.html`, `admin-import.html`, `admin-rekap-kehadiran.html`, `admin-rekap-harian.html`, `admin-arsip-dhba.html`, `admin-template.html`, `admin-arsip-pakta.html`, `admin-template-pakta.html`, `admin-pengaturan.html`, `admin-users.html`, `admin-profil.html`
- **4 Modul Inti di `assets/`**:
  1. `assets/config.js` — Konfigurasi terpusat (*Zero-HTML-Edit*): `APP_VERSION`, `DEFAULT_WEB_APP_URL`, `DEFAULT_SPREADSHEET_ID`, `DEFAULT_DRIVE_FOLDER_ID`, `DEFAULT_SETTINGS` (termasuk Logo & Kop), `PAGE_FILES`, `AUTH_PAGES`, dan `ADMIN_MENU_GROUPS`.
  2. `assets/app-theme.css` — Gabungan sistem desain utama & gaya cetak A4 (`PreviewA4CSS`).
  3. `assets/app-core.js` — Klien API Dual-Mode (`sasApiCall` + shim `google.script.run` via `fetch` `POST text/plain;charset=utf-8` & `GET ?action=...&_t=...`), `AppStore` SWR cache, Auth Guard (`AUTH_PAGES`), perender dinamis Header/Sidebar/Modals (`#appHeaderMount`, `#appSidebarMount`, `#appModalsMount`), dan utilitas UI.
  4. `assets/pdf-engine.js` — Proxy gambar Base64 CORS-free (`getAssetDataUrl`, `getKopBase64`), helper proporsional Kop Surat, blok TTD, dan hyperlink penuh.

### B. Backend Google Apps Script (`rubah/backend/`)
- `backend/Code.gs`:
  - `doGet(e)` & `doPost(e)` dengan `handleApiRequest_()` untuk melayani seluruh endpoint `api*` sebagai JSON (`ContentService.MimeType.JSON`).
  - `withScriptLock_()` (`LockService.getScriptLock().tryLock(20000)` + `SpreadsheetApp.flush()`) pada seluruh operasi tulis/hapus/impor.
  - `DATA_VERSION` (`getDataVersion_()` / `bumpDataVersion_()`) + `CacheService` terintegrasi di `invalidateCaches()`.
  - `TEXT_COLUMNS` (`normalizeSheetTextValue_`) menambahkan prefiks `'` pada `nis`, `nisn`, `nip`, `nip_pengawas_1`, `nip_pengawas_2`, `nik`, `no_wa`, `tanggal_ujian`, `tanggal_pernyataan`, `tahun_ajaran`, `jam_mulai`, `jam_selesai`, `sesi`, `kode_mapel` agar nol di depan & format tanggal/jam tidak berubah otomatis di Sheets.
  - `ensureAllMasterSheetsSeeded()` otomatis memastikan seluruh **12 Sheet** (`Pengaturan`, `Kelas`, `Siswa`, `Guru`, `Mapel`, `TemplateUjian`, `Absensi`, `BeritaAcara`, `Users`, `ActivityLogs`, `PaktaIntegritas`, `TemplatePaktaIntegritas`) terbuat di Spreadsheet target.
  - `apiGetAssetDataUrl(urlOrId)` sebagai proxy gambar Drive Base64 untuk mencegah *CORS tainting* pada PDF.
- `backend/appsscript.json`: Wajib `"executeAs": "USER_DEPLOYING"` dan `"access": "ANYONE_ANONYMOUS"`.
- `backend/.clasp.json` & `backend/.claspignore`: Mengelola push `Code.gs` dan `appsscript.json` ke Apps Script.

---

## 3. Aturan Wajib yang TIDAK BOLEH DIUBAH (Critical Non-Negotiables)

1. **Akses Publik Anonim di `backend/appsscript.json`**:
   - Selalu `"access": "ANYONE_ANONYMOUS"` dan `"executeAs": "USER_DEPLOYING"`.
2. **Komunikasi `POST` Tanpa CORS Preflight (`OPTIONS`)**:
   - Frontend wajib mengirim `POST` dengan `headers: { 'Content-Type': 'text/plain;charset=utf-8' }` dan `redirect: 'follow'` (sudah ditangani otomatis di `assets/app-core.js`).
3. **Zero-HTML-Edit untuk Pembaruan URL/Database**:
   - Saat mengganti URL `/exec`, Spreadsheet ID, atau Drive Folder ID, cukup ubah `assets/config.js` dan `backend/Code.gs` (atau gunakan `push-otomatis.cmd`). Tidak perlu mengedit 21 file `.html`.
4. **Menjaga Logo & Kop Surat**:
   - ID aset default (`1GUfUommgYjV-cnhU0tTB8kRJy8iXagkI` dan `1QXtnYwIrCc-pihDUoidjkRW5UVWykOn-`) tetap dipertahankan pada `DEFAULT_SETTINGS` dan `PROTECTED_DEFAULT_ASSET_IDS`.

---

## 4. Riwayat Pembaruan

- **v2.1.4 / Build 81 (23 Desember 2026)**:
  - **Perbaikan Halaman Login & Footer Fixed (`login.html`, `assets/app-theme.css`)**: Mengatur `flex-direction: column` pada `login.html`, memperbaiki overlap ikon input username/password di mode mobile (`padding-left: 2.5rem !important`), serta membuat `.app-footer` tampil `fixed` di bagian bawah layar pada seluruh menu (desktop di `bottom: 0`, mobile tepat di atas bottom nav) tanpa menutupi isi menu.
  - **Mode Mobile Menu Template (`admin-template.html`, `admin-template-pakta.html`, `assets/app-core.js`)**: Memisahkan panel Formulir Template dan Pratinjau Berita Acara / Kertas A4 menggunakan `.mobile-tabs` (`switchMobileTab('form'/'preview')`) pada layar mobile (`<= 1023px`) seperti pada menu DHBA.
  - **Footer & Modal Riwayat Versi (`assets/config.js`, `assets/app-core.js`, `assets/app-theme.css`)**: Menambahkan footer pada halaman publik & admin dengan tombol versi yang menampilkan minimal 3 riwayat pembaruan versi terbaru dalam bahasa ringkas.
  - **Dropdown Profil Header**: Mengubah chip profil di header admin menjadi menu dropdown cepat (**Profil Akun**, **Keamanan Password**, **Hapus Cache & Segarkan**, dan **Keluar Akun**).
  - **Keselarasan Dokumentasi & GitHub**: Menyelaraskan `push-otomatis.cmd`, `README.md`, `README_DEPLOY.md`, dan `Catatan.md`, serta menghubungkan repository ke GitHub (`https://github.com/01dell18-gif/4.-App-SAS-Apps-Script-Github.git`).
- **v2.1.3 / Build 80 (23 Desember 2026)**:
  - **TTD Digital & Unggah Foto Dokumentasi (`assets/app-core.js`, `dhba.html`, `backend/Code.gs`)**:
    - Memperbaiki `SimpleSignaturePad` agar mendukung `onChange` dan `onEnd` (sebelumnya `dhba.html` memakai `onEnd` sehingga TTD digital tidak tampil di pratinjau) serta `ensureSized()`.
    - Menambahkan `compressImageFile()` di `assets/app-core.js` untuk unggah foto dokumentasi DHBA, dan `saveBase64PhotosToDrive_()` + `hydrateBeritaAcaraPhotosBase64_()` di `backend/Code.gs` agar foto otomatis disimpan ke Folder Google Drive arsip (`1eKqF0XxdMAK9_57jTkkkQ_t-553NsRLf`) dan ter-render bebas CORS saat pratinjau/ZIP.
  - **Auto-Fill Nama Guru di Pakta Integritas (`pakta-integritas.html`)**:
    - Menghubungkan `pakta-integritas.html` ke `AppStore.loadInitialData` + menambahkan dropdown interaktif (`▼`) pencarian guru dari database yang otomatis mengisi `pi_nip` dan memperbarui pratinjau A4.
  - **Sinkronisasi Kop Surat Pengaturan di Semua Dokumen**:
    - `applySettingsToDOM()` kini menyinkronkan Kop Surat (`#previewKopSurat`, `#previewKopSuratDH`, `#previewKopSuratBA1`, `#previewKopSuratBA2`) di `dhba.html`, `pakta-integritas.html`, `admin-template-pakta.html`, `preview.html`, `admin-arsip-dhba.html`, dan data cetak `admin-rekap-harian.html`.
  - **Pratinjau DH/BA & Unduh ZIP PDF (`admin-arsip-dhba.html`, `arsip.html`, `preview.html`)**:
    - Mengarahkan seluruh tombol pratinjau DH & BA ke `buildPageHref('preview', ...)` (`preview.html?type=...&id=...`) dan menyempurnakan `convertImagesToInlineCanvases()` di generator ZIP agar resolusi gambar Base64 lewat `SAS_PDF.getAssetDataUrl()` tetap proporsional.
- **v2.1.2 / Build 79 (23 Desember 2026)**:
  - **Perbaikan Kritis UI/UX & Ikon (`assets/app-theme.css`, `assets/pdf-engine.js`, 21 File HTML)**:
    - Membersihkan blok HTML/JS sisa (`<meta>`, `<link>`, `<script>` guard & `<script>` zoom A4) yang sebelumnya terbawa ke dalam `assets/app-theme.css` dan memutus parsing variabel `:root`, tombol `.btn-primary`, input form, kartu, serta Bootstrap Icons.
    - Memindahkan logika A4 Zoom/Fullscreen ke `assets/pdf-engine.js` dan menyertakan Google Fonts (`Plus Jakarta Sans` + `Inter`), `bootstrap-icons@1.11.3`, serta `xlsx@0.18.5` langsung di `<head>` seluruh 21 file `.html`.
- **v2.1.1 / Build 78 (23 Desember 2026)**:
  - **Audit Kritis & Optimasi Performa Data**: Menambahkan 2-Tier SWR Cache (`localStorage` + `DATA_VERSION` ping validation) di `assets/app-core.js`, deduplikasi request `fetchSlices()`, serta `dataVersion` pada respons `apiGetInitialData`, `apiGetDHBAData`, dan `apiGetDataSlices` di `backend/Code.gs`.
  - **Mobile Bottom Navigation Berbasis Role (`MOBILE_NAV_BY_ROLE`)**: Perbaikan mismatch class `.admin-bottom-nav-item` pada admin, penambahan navigasi bawah dinamis sesuai role (`public`, `operator`, `admin`) di `assets/config.js` & `assets/app-core.js`, serta padding aman mobile & penyembunyian otomatis saat cetak A4.
  - **Minimalist Flat Design & Morph Animation**: Penambahan transisi morph (`--morph-ease`), active pill indicator pada bottom nav, efek hover/press ringan, dan `.skeleton-shimmer` di `assets/app-theme.css`.
- **v2.1.0 / Build 77 (23 Desember 2026)**:
  - Migrasi penuh proyek `rubah/` ke arsitektur **Dual-Host** sesuai `Teknik Pembuatan.md` (21 HTML statis + `assets/` + `backend/`).
  - Pembaruan database ke Spreadsheet `1bLVQn2TkwWjfDiFdZGocHjQfgB2YoUJ7Rd9fdYVG8WY` (auto-create 12 sheet) dan folder upload Drive `1eKqF0XxdMAK9_57jTkkkQ_t-553NsRLf`.
  - Push & deploy backend ke Apps Script `1T6gku6y8Lgre5nJlllgJkMULa4yANjdaTCscvFGlv499S7zqT5c9ODxz` dengan URL `/exec` resmi terpasang di `assets/config.js` dan `backend/Code.gs`.
  - Penambahan `push-otomatis.cmd` untuk sinkronisasi cepat Apps Script & GitHub.
- **v2.0.2 / Build 76 (2 Desember 2026)**:
  - Optimasi cetak A4 Rekap Kehadiran Harian per Tingkat, `apiGetDataSlices()`, dan `AppStore` SWR.
- **v2.0.0 – v2.0.1 / Build 74–75 (2 Desember 2026)**:
  - Penggabungan form & arsip DHBA, dropdown waktu 24 jam, normalisasi status kehadiran, dan pagination cetak A4.
