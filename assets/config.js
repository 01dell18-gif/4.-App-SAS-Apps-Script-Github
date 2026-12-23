/**
 * Konfigurasi Terpusat Aplikasi SAS (Dual-Host: GitHub Pages / Google Sites + Google Apps Script)
 * Mengikuti pola Zero-HTML-Edit: seluruh halaman HTML membaca konfigurasi dari file ini.
 */
(function (global) {
  'use strict';

  var DEFAULT_WEB_APP_URL = 'https://script.google.com/macros/s/AKfycbxel2aoObpLLQV4f9eeOGg_vLSY5vp1lYq9ecMZp-zaNU-Q2qQpwCj_yj01oDmsQEAO/exec';
  var DEFAULT_SPREADSHEET_ID = '1bLVQn2TkwWjfDiFdZGocHjQfgB2YoUJ7Rd9fdYVG8WY';
  var DEFAULT_DRIVE_FOLDER_ID = '1eKqF0XxdMAK9_57jTkkkQ_t-553NsRLf';

  var APP_VERSION = {
    version: 'v2.1.4',
    build: 'Build 81',
    releaseDate: '23 Desember 2026',
    platform: 'Dual-Host (Static Frontend + Google Apps Script API)',
    appName: 'Sistem Administrasi Ujian (SAS)'
  };

  var VERSION_HISTORY = [
    {
      version: 'v2.1.4',
      date: '23 Desember 2026',
      changes: [
        'Penambahan footer web dengan tombol riwayat pembaruan versi aplikasi.',
        'Penambahan menu dropdown pada ikon profil di header (Profil, Keamanan Password, & Keluar).',
        'Pembaruan tampilan mobile responsif agar selaras dengan fitur terbaru.'
      ]
    },
    {
      version: 'v2.1.3',
      date: '23 Desember 2026',
      changes: [
        'Perbaikan tanda tangan digital agar langsung tampil di pratinjau DHBA & Pakta Integritas.',
        'Unggah foto dokumentasi otomatis tersimpan ke Google Drive arsip.',
        'Pencarian otomatis nama guru di Pakta Integritas & sinkronisasi Kop Surat Pengaturan.',
        'Perbaikan pratinjau DH/BA serta unduh massal file ZIP PDF.'
      ]
    },
    {
      version: 'v2.1.2',
      date: '23 Desember 2026',
      changes: [
        'Penerapan desain Minimalist Flat Design dengan animasi morph & ikon lengkap.',
        'Optimasi loading cepat dengan cache lokal dan sinkronisasi data otomatis.'
      ]
    }
  ];

  var DEFAULT_SETTINGS = {
    kop_mode: 'image',
    kop_header: 'https://drive.google.com/thumbnail?id=1QXtnYwIrCc-pihDUoidjkRW5UVWykOn-&sz=w1600',
    kop_baris_1: 'PEMERINTAH PROVINSI FYJ',
    kop_baris_2: 'DINAS PENDIDIKAN KEPEMUDAAN DAN OLAHRAGA',
    kop_baris_3: 'SMK NEGERI FYJ CHANNEL',
    kop_telepon: 'Telp. (0300) 2002 | Email: smkn@yahoo.com',
    kop_website: 'Website: smkn.sch.id',
    school_logo: 'https://drive.google.com/thumbnail?id=1GUfUommgYjV-cnhU0tTB8kRJy8iXagkI&sz=w1600',
    nama_sekolah: 'SMK NEGERI FYJ CHANNEL',
    alamat_sekolah: 'Jl. Merpati No. 1',
    google_drive_folder_url: 'https://drive.google.com/drive/folders/' + DEFAULT_DRIVE_FOLDER_ID,
    google_drive_folder_id: DEFAULT_DRIVE_FOLDER_ID,
    web_app_url: DEFAULT_WEB_APP_URL,
    tahun_ajaran_aktif: '2026/2027',
    semester_aktif: 'Ganjil',
    daftar_tahun_ajaran: JSON.stringify(['2026/2027', '2027/2028']),
    kepala_sekolah: 'Drs. I Ketut Suardana, M.Pd.',
    nip_kepala_sekolah: '19680315 199412 1 002',
    tempat_cetak: 'Denpasar',
    format_tanggal_cetak: 'd MMMM yyyy'
  };

  var PAGE_FILES = {
    '': 'index.html',
    'index': 'index.html',
    'landing': 'index.html',
    'home': 'index.html',
    'dhba': 'dhba.html',
    'absensi': 'dhba.html',
    'berita-acara': 'dhba.html',
    'arsip': 'arsip.html',
    'pakta-integritas': 'pakta-integritas.html',
    'login': 'login.html',
    'preview': 'preview.html',
    'dashboard': 'admin-dashboard.html',
    'database': 'admin-dashboard.html',
    'kelas': 'admin-kelas.html',
    'admin-kelas': 'admin-kelas.html',
    'siswa': 'admin-siswa.html',
    'admin-siswa': 'admin-siswa.html',
    'guru': 'admin-guru.html',
    'admin-guru': 'admin-guru.html',
    'mapel': 'admin-mapel.html',
    'admin-mapel': 'admin-mapel.html',
    'import': 'admin-import.html',
    'admin-import': 'admin-import.html',
    'rekap-kehadiran': 'admin-rekap-kehadiran.html',
    'rekap-harian': 'admin-rekap-harian.html',
    'rekap-harian-tingkat': 'admin-rekap-harian.html',
    'arsip-dhba': 'admin-arsip-dhba.html',
    'admin-arsip': 'admin-arsip-dhba.html',
    'admin-absensi': 'admin-arsip-dhba.html',
    'admin-berita-acara': 'admin-arsip-dhba.html',
    'rekonsiliasi': 'admin-arsip-dhba.html',
    'template': 'admin-template.html',
    'admin-template': 'admin-template.html',
    'arsip-pakta-integritas': 'admin-arsip-pakta.html',
    'admin-pakta-integritas': 'admin-arsip-pakta.html',
    'template-pakta-integritas': 'admin-template-pakta.html',
    'admin-template-pakta': 'admin-template-pakta.html',
    'template-pakta': 'admin-template-pakta.html',
    'pengaturan': 'admin-pengaturan.html',
    'admin-pengaturan': 'admin-pengaturan.html',
    'users': 'admin-users.html',
    'admin-users': 'admin-users.html',
    'profil': 'admin-profil.html',
    'admin-profil': 'admin-profil.html'
  };

  var AUTH_PAGES = [
    'dashboard', 'kelas', 'siswa', 'guru', 'mapel', 'import',
    'rekap-kehadiran', 'rekap-harian', 'rekap-harian-tingkat',
    'arsip-dhba', 'arsip-pakta-integritas', 'template-pakta-integritas',
    'admin-template-pakta', 'template', 'pengaturan', 'users', 'profil'
  ];

  var ADMIN_MENU_GROUPS = [
    {
      id: 'groupMaster',
      title: 'Data Master',
      icon: 'bi-buildings',
      items: [
        { page: 'kelas', label: 'Data Kelas' },
        { page: 'siswa', label: 'Kelola Data Siswa' },
        { page: 'guru', label: 'Data Guru & Pengawas' },
        { page: 'mapel', label: 'Data Mapel' },
        { page: 'import', label: 'Impor Data Excel' }
      ]
    },
    {
      id: 'groupRekap',
      title: 'Rekap dan Laporan',
      icon: 'bi-bar-chart-line',
      items: [
        { page: 'rekap-kehadiran', label: 'Rekap Kehadiran' },
        { page: 'rekap-harian', label: 'Rekap Kehadiran Harian per Tingkat' },
        { page: 'arsip-dhba', label: 'Arsip Daftar Hadir dan Berita Acara' },
        { page: 'template', label: 'Template Ujian & Redaksi Berita Acara', adminOnly: true }
      ]
    },
    {
      id: 'groupPaktaIntegritas',
      title: 'Pakta Integritas',
      icon: 'bi-shield-check',
      items: [
        { page: 'pakta-integritas', label: 'Formulir Pakta Integritas' },
        { page: 'arsip-pakta-integritas', label: 'Arsip Pakta Integritas' },
        { page: 'template-pakta-integritas', label: 'Template Pakta Integritas' }
      ]
    },
    {
      id: 'groupPengaturan',
      title: 'Pengaturan',
      icon: 'bi-sliders',
      items: [
        { page: 'pengaturan', label: 'Pengaturan Kop & Drive', adminOnly: true },
        { page: 'users', label: 'Manajemen User', adminOnly: true },
        { page: 'profil', label: 'Profil' }
      ]
    }
  ];

  var MOBILE_NAV_BY_ROLE = {
    public: [
      { page: 'index', label: 'Beranda', icon: 'bi-house-door' },
      { page: 'dhba', label: 'Form DHBA', icon: 'bi-clipboard2-check' },
      { page: 'arsip', label: 'Arsip', icon: 'bi-folder2-open' },
      { page: 'pakta-integritas', label: 'Pakta', icon: 'bi-shield-check' },
      { page: 'login', label: 'Portal', icon: 'bi-person-lock' }
    ],
    operator: [
      { page: 'dashboard', label: 'Home', icon: 'bi-speedometer2' },
      { page: 'rekap-kehadiran', label: 'Rekap', icon: 'bi-bar-chart-line' },
      { page: 'arsip-dhba', label: 'Arsip', icon: 'bi-archive' },
      { page: 'profil', label: 'Profil', icon: 'bi-person-circle' },
      { action: 'menu', label: 'Menu', icon: 'bi-grid' }
    ],
    admin: [
      { page: 'dashboard', label: 'Home', icon: 'bi-speedometer2' },
      { page: 'rekap-kehadiran', label: 'Rekap', icon: 'bi-bar-chart-line' },
      { page: 'arsip-dhba', label: 'Arsip', icon: 'bi-archive' },
      { page: 'pengaturan', label: 'Setting', icon: 'bi-sliders' },
      { action: 'menu', label: 'Menu', icon: 'bi-grid' }
    ]
  };

  global.SAS_CONFIG = {
    DEFAULT_WEB_APP_URL: DEFAULT_WEB_APP_URL,
    DEFAULT_SPREADSHEET_ID: DEFAULT_SPREADSHEET_ID,
    DEFAULT_DRIVE_FOLDER_ID: DEFAULT_DRIVE_FOLDER_ID,
    APP_VERSION: APP_VERSION,
    VERSION_HISTORY: VERSION_HISTORY,
    DEFAULT_SETTINGS: DEFAULT_SETTINGS,
    PAGE_FILES: PAGE_FILES,
    AUTH_PAGES: AUTH_PAGES,
    ADMIN_MENU_GROUPS: ADMIN_MENU_GROUPS,
    MOBILE_NAV_BY_ROLE: MOBILE_NAV_BY_ROLE
  };
})(window);
