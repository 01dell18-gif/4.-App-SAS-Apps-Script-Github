# Sistem Administrasi Ujian (SAS) — Dual-Host Edition (`v2.1.4 / Build 81`)

Aplikasi manajemen administrasi ujian sekolah (**SMK NEGERI FYJ CHANNEL**) berbasis arsitektur **Dual-Host**:
- **Frontend Statis**: 21 halaman HTML modular + 4 modul `assets/` (`config.js`, `app-theme.css`, `app-core.js`, `pdf-engine.js`) yang dapat di-host di **GitHub Pages**, **Google Sites**, maupun hosting eksternal lainnya.
- **Backend API**: Google Apps Script (`backend/Code.gs`) dengan database **Google Spreadsheet (12 Sheet)** dan penyimpanan aset/dokumentasi **Google Drive**.

---

## Fitur Utama

1. **Formulir Terpadu DHBA (`dhba.html`)**: Pengisian Daftar Hadir & Berita Acara dalam 1 alur, tanda tangan digital pengawas (canvas), unggah maks 4 foto dokumentasi ke Google Drive, dan pratinjau cetak A4 *real-time*.
2. **Formulir Pakta Integritas (`pakta-integritas.html`)**: Pilihan peran (Pengawas Ruang / Panitia Pelaksana), pencarian otomatis nama guru & NIP dari database, tanda tangan digital, dan arsip PDF ke Google Drive.
3. **Panel Admin & Laporan (`admin-*.html`)**:
   - Manajemen Data Master (Kelas, Siswa, Guru, Mapel, Impor/Ekspor Excel `SheetJS`).
   - Rekap Kehadiran & Rekap Kehadiran Harian per Tingkat (Portrait/Landscape A4).
   - Arsip Terpadu DHBA (`admin-arsip-dhba.html`) dengan **Auto-Refresh 15d**, pratinjau DH/BA, dan **Unduh Sekaligus File ZIP (PDF A4)**.
   - Pengaturan Kop Surat, Logo, Folder Drive, & URL `/exec`.
4. **UI/UX Modern & Mobile Ready**: Minimalist Flat Design dengan animasi morph, menu dropdown profil di header, navigasi bawah mobile per role (`MOBILE_NAV_BY_ROLE`), dan footer riwayat versi interaktif.

---

## Konfigurasi Aktif

- **Spreadsheet Database ID**: `1bLVQn2TkwWjfDiFdZGocHjQfgB2YoUJ7Rd9fdYVG8WY`
- **Google Drive Folder ID**: `1eKqF0XxdMAK9_57jTkkkQ_t-553NsRLf`
- **Apps Script Project ID**: `1T6gku6y8Lgre5nJlllgJkMULa4yANjdaTCscvFGlv499S7zqT5c9ODxz`
- **Web App `/exec` URL**: `https://script.google.com/macros/s/AKfycbxel2aoObpLLQV4f9eeOGg_vLSY5vp1lYq9ecMZp-zaNU-Q2qQpwCj_yj01oDmsQEAO/exec`
- **GitHub Repository**: `https://github.com/01dell18-gif/4.-App-SAS-Apps-Script-Github.git`
