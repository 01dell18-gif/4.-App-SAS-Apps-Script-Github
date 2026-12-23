# Teknik Pembuatan & Arsitektur Dual-Host (`BioWali` v2.9.9)

Dokumen ini merangkum pola arsitektur dan teknik implementasi yang dipakai pada aplikasi **Portal Biodata Murid, Absensi Harian, Jurnal Mengajar & Kejadian/Bimbingan (`BioWali`)** agar berjalan mulus di **hosting eksternal statis (GitHub Pages / Google Sites)** sekaligus terkoneksi aman dengan **Google Apps Script (`backend/Code.gs`) + Google Spreadsheet (14 Sheet) + Google Drive**.

---

## 1. Arsitektur Modular Multi-Page + Aset Bersama

Berbeda dari purwarupa awal 1 file (`index.html`), proyek produksi dipisah menjadi **21 file HTML** (1 file per menu publik & admin sesuai kebutuhan) yang berbagi 4 modul inti di folder `assets/`:
1. `assets/config.js` — Versi aplikasi (`APP_VERSION`), URL `/exec` default, ID aset Drive default, struktur navigasi Desktop Accordion (`ADMIN_MENU_GROUPS`), dan navigasi bawah Mobile per role (`MOBILE_NAV_BY_ROLE`).
2. `assets/app-theme.css` — Sistem desain *Minimalist Flat Design + Morph Animation*, permukaan kontras tinggi ramah buta warna (`.flat-input`, `.evidence-card`, `.ttd-card`, `.att-pill-*`), tata letak *sticky footer*, responsif Tailwind-compatible (`.md\:block.md\:block` dsb. tanpa `!important` pada `.hidden`), serta `.mobile-bottom-nav`.
3. `assets/app-core.js` — Klien API *Dual-Mode* (`google.script.run` jika dijalankan dari dalam iframe GAS, atau `fetch` REST/JSON jika di-host di GitHub Pages/Domain luar), SWR *cache* `localStorage` + `sessionStorage` berbasis `DATA_VERSION`, penjaga sesi & RBAC (`requireAuthPage`), komponen UI (`renderAdminShell`, `createComboBox`, `createEvidenceManager`), normalisasi `padNisn10()` & gender, serta ekspor/impor Excel (`SheetJS`).
4. `assets/pdf-engine.js` — Mesin PDF vektor berbasis `jsPDF 2.5.1` + `autoTable 3.8.2`:
   - Memuat Kop Surat, Logo, TTD Kepsek & Foto Bukti dari Drive lewat endpoint proxy **`getAssetDataUrl`** agar bebas blokir CORS `canvas`.
   - Merender Kop Surat proporsional via `doc.getImageProperties()` agar tidak melebar pada halaman *Landscape* maupun *Portrait*.
   - Menulis anotasi hyperlink penuh **`doc.link(x, y, w, h, { url })`** pada kolom **Bukti** tabel Rekap Jurnal maupun kartu lampiran agar tautan panjang tidak terpotong baris (mencegah error `404`).
   - Merender blok TTD **Kiri: Kepala Sekolah** (dengan stempel/TTD proporsional) dan **Kanan: Guru / Wali Kelas / BK / Pengajar**, selalu menyertakan baris **`NIP. <nomor>`** atau **`NIP. -`** bila NIP kosong.

---

## 2. Teknik Komunikasi GitHub Pages ↔ Google Apps Script (`Code.gs`)

### A. Menghindari Error CORS Preflight (`OPTIONS`) pada `POST`
Google Apps Script Web App tidak menjawab preflight CORS `OPTIONS`. Browser harus mengirim `POST` sebagai *simple request*:
```javascript
resp = await fetch(baseUrl, {
  method: 'POST',
  headers: { 'Content-Type': 'text/plain;charset=utf-8' },
  redirect: 'follow',
  body: JSON.stringify(bodyPayload),
  signal: controller.signal
});
```
Di sisi `Code.gs`, `doPost(e)` membaca body JSON lewat `JSON.parse(e.postData.contents)`.

### B. Anti-Cache Request `GET` & Cache 2-Tingkat
- Setiap request `GET` menyertakan query timestamp `&_t=${Date.now()}` dan batas timeout `AbortController`.
- Backend (`Code.gs`) memakai `CacheService.getScriptCache()` per versi (`DATA_VERSION` + nama sheet `ROWCACHE_<Sheet>`), di-invalidasi serempak lewat `bumpDataVersion_()` setiap kali terjadi operasi tulis/hapus/impor (`save*`, `upsert*`, `delete*`, `bulkImport*`, `saveSettings`, `reopenBiodata`, `updateProfile`).

---

## 3. Keamanan, Konkurensi & Integritas Database Spreadsheet

1. **Perlindungan Konkurensi (`LockService`) & Header-Mapped Row Builder**:
   - Semua penulisan data memakai `withScriptLock_()` (`tryLock(20000)` + `SpreadsheetApp.flush()`).
   - Penulisan & pembaruan baris memakai `buildRowArray_()` berbasis nama header aktual sheet, mencegah pergeseran kolom saat penambahan kolom baru (seperti `KonteksKegiatan` atau `TtdDataUrl`).
2. **Normalisasi Kolom Teks (`TEXT_COLUMNS` + Prefix `'`)**:
   - Kolom sensitif (`NISN`, `NIS`, `NIP`, `NIK`, `NoWA`, `Tanggal`, `TahunAjaran`, `JamKe`, `PertemuanKe`) otomatis diprefiks `'` saat ditulis ke Google Sheets agar angka `0` di depan (`0092240484`) atau format seperti `2026/2027` dan `1-12` tidak diubah otomatis menjadi angka/tanggal oleh Sheets.
3. **RBAC & Penguncian Role (`Wali Kelas` & `GuruWali`)**:
   - Token sesi (`Sessions` + `CacheService`) dan hash password `salted SHA-256` divalidasi di server (`requireAuth_`, `requireRole_`, `assertKelasAllowed_`, `assertBiodataAccessAllowed_`).
   - Role `Wali Kelas` otomatis dikunci ke kelas binaannya baik di frontend maupun backend, kecuali saat akun tersebut diaktifkan sebagai **Guru Wali (`GuruWali = 'YA'`)** di `Manajemen Pengguna` untuk menampilkan/mengelola biodata murid perwalian lintas kelasnya dari `Data_Guru_Wali` di `Rekap Biodata Murid` (bila `TIDAK`, data perwalian Guru Wali tidak ditampilkan).
4. **Manajemen Aset Google Drive Rekursif**:
   - File foto bukti absensi, kejadian, jurnal, kegiatan guru wali, maupun pas foto murid yang dihapus dari UI akan otomatis dibuang ke Trash Drive melalui pencarian/traversing folder rekursif `deleteFileFromDrive` hingga subfolder terdalam agar kuota Drive tetap bersih.
5. **Kompresi Gambar & Kanvas TTD Digital**:
   - Foto unggahan dan kanvas tanda tangan (`360x130` / maks `420px`) dikompresi di klien menjadi Data URL (< 50.000 karakter batas sel Spreadsheet) dan TTD disimpan di `TtdDataUrl` (`Users`, `Biodata_Murid`, `Jurnal_Mengajar`, `Kegiatan_Guru_Wali`).

---

## 4. Deployment & Sinkronisasi Otomatis (`push-otomatis.cmd`)

- **Apps Script (`backend/`)**: Dikelola menggunakan `@google/clasp` (`backend/.clasp.json` & `backend/appsscript.json`). Setiap perubahan backend dipush via `clasp push --force` dan dibuatkan versi deployment aktif via `clasp deploy -i <DEPLOY_ID>`.
- **GitHub Pages (`main`)**: Menggunakan file `.nojekyll` dan `index.html` huruf kecil di root repositori.
- **Konfigurasi Terpusat (`Zero-HTML-Edit`)**: Seluruh 21 file `.html` membaca ID Spreadsheet, Folder Drive, Web App `/exec`, dan aset default dari **`assets/config.js`**. Saat berpindah ke database baru, tidak ada file `.html` yang perlu diubah—cukup sesuaikan `backend/Code.gs`, `assets/config.js`, dan `backend/.clasp.json`.
- Gunakan **`push-otomatis.cmd`** di root proyek untuk memperbarui URL proyek Apps Script, URL Web App `/exec`, dan remote GitHub secara interaktif serta menjalankan push ke Apps Script dan GitHub dalam satu langkah.
