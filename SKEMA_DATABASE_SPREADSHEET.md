# SKEMA BASIS DATA GOOGLE SPREADSHEET (DATABASE SAS)

Dokumentasi struktur **12 Sheet / Tabel Relasional** di Google Sheets untuk aplikasi **Sistem Administrasi Ujian (SAS)** — **SMK NEGERI FYJ CHANNEL** (`v2.1.4 / Build 81`).

**Target Spreadsheet Bawaan (`TARGET_SPREADSHEET_ID` di `backend/Code.gs`):**
- **URL**: `https://docs.google.com/spreadsheets/d/1bLVQn2TkwWjfDiFdZGocHjQfgB2YoUJ7Rd9fdYVG8WY/edit`
- **Spreadsheet ID**: `1bLVQn2TkwWjfDiFdZGocHjQfgB2YoUJ7Rd9fdYVG8WY`
- **Ganti Database Tanpa Edit Kode**: Dapat diganti kapan saja melalui **Menu Pengaturan > Bagian 5** (tersimpan di `ScriptProperties` key `CUSTOM_SPREADSHEET_ID`).

---

## 🗄️ 1. Gambaran Umum Arsitektur Basis Data

Google Spreadsheet difungsikan sebagai basis data relasional serverless:

- **Sheet sebagai Tabel**: Setiap sheet merepresentasikan 1 entitas/tabel.
- **Baris 1 sebagai Header Kolom**, **Baris 2+ sebagai Data (Records)**.
- **Auto-Initialization**: Fungsi `setupSpreadsheetDatabase()` dan `ensureAllMasterSheetsSeeded()` di [Code.gs](Code.gs) otomatis membuat sheet yang belum ada beserta header tebal (*bold*) dan data awal bawaan.
- **Lapis Akses Cepat & Caching**:
  - `CacheService.getScriptCache()` (termasuk *chunked caching* `getLargeScriptCacheJson` / `putLargeScriptCacheJson` untuk payload > 90 KB seperti `sas_initial_data_bundle`, `sas_kop_base64`, dan `sas_logo_base64`).
  - `_requestTableCache` untuk memoization bacaan tabel per request.
  - `apiGetInitialData()` menyatukan pembacaan data utama aplikasi dalam 1 kali panggilan server (dengan format ringan tanpa Base64 TTD/foto), `apiGetDataSlices(slices, forceFresh)` menyediakan pengambilan tabel selektif/fleksibel, sedangkan `apiGetDHBAData(forceFresh)`, `apiGetBulkDocumentsForZip()`, dan `apiGetPaktaIntegritasArchives()` mendukung *Auto-Refresh 15d*, **Rekap Harian per Tingkat**, dan **Unduh Massal ZIP**.
  - Penyimpanan terpadu **DHBA** melalui `apiSaveDHBA(payload)` menulis secara sinkron ke sheet `Absensi` dan `BeritaAcara` sekaligus.

```mermaid
erDiagram
    Kelas ||--o{ Siswa : "class_id"
    Kelas ||--o{ Absensi : "class_id / nama_kelas"
    Kelas ||--o{ BeritaAcara : "class_id / nama_kelas"
    TemplateUjian ||--o{ BeritaAcara : "template_id"
    Guru ||--o{ Absensi : "pengawas_1 / pengawas_2"
    Guru ||--o{ BeritaAcara : "pengawas_1 / pengawas_2"
    Guru ||--o{ PaktaIntegritas : "nama_lengkap / nip"

    Pengaturan {
        string setting_key PK
        string setting_value
    }

    Kelas {
        int id PK
        string nama_kelas
        string tingkat
        string program_keahlian
        int aktif
    }

    Siswa {
        int id PK
        int class_id FK
        string nama_kelas
        string nis
        string nisn
        string nama
        string program_keahlian
        int aktif
    }

    Guru {
        int id PK
        string nama
        string nip
        string jabatan
        int aktif
    }

    Mapel {
        int id PK
        string kode_mapel
        string nama_mapel
        string kelompok
        int aktif
    }

    TemplateUjian {
        int id PK
        string nama_ujian
        string tahun_ajaran
        string judul_berita_acara
        string redaksi_isi
        int aktif
    }

    Absensi {
        int id PK
        int class_id FK
        string nama_kelas
        string mata_pelajaran
        string tanggal_ujian
        int peserta_hadir
        int total_peserta
        string data_siswa
    }

    BeritaAcara {
        int id PK
        int template_id FK
        int class_id FK
        string nama_kelas
        string mata_pelajaran
        string tanggal_ujian
        int peserta_hadir
        string foto_dokumentasi
    }

    PaktaIntegritas {
        int id PK
        string jenis_pakta
        string nama_lengkap
        string nip
        string jabatan
        string tanggal_pernyataan
        string drive_file_id
        string drive_file_url
        string ttd_digital
    }

    TemplatePaktaIntegritas {
        int id PK
        string jenis_pakta
        string nama_template
        string judul
        string subjudul
        string poin_ikrar
    }

    Users {
        int id PK
        string username
        string password
        string nama_lengkap
        string role
    }

    ActivityLogs {
        int id PK
        string waktu
        string aktivitas
        string keterangan
        string ip_address
    }
```

---

## 📋 2. Rincian Lengkap 12 Sheet Database (`SHEET_NAMES` di `Code.gs`)

### 1. Sheet `Pengaturan` (`SHEET_NAMES.SETTINGS`)

Menyimpan konfigurasi sekolah, aset kop surat & logo, link deploy `/exec`, daftar tahun ajaran, folder Google Drive, serta pejabat penandatangan dalam pasangan key-value tunggal.

| Kolom | Tipe Data | Keterangan |
| :--- | :--- | :--- |
| `setting_key` | String (PK) | Kunci konfigurasi tunggal |
| `setting_value` | String / JSON | Nilai konfigurasi, URL Google Drive/Web App, atau JSON array |

**Daftar 19 Kunci Standar (`getDefaultSettingsRows()` di `Code.gs`):**

1. **Kop Surat Resmi A4**:
   - `kop_mode`: `'image'` atau `'text'`
   - `kop_header`: URL thumbnail Google Drive banner kop surat A4
   - `kop_baris_1`, `kop_baris_2`, `kop_baris_3`: Baris kop teks resmi sekolah
   - `kop_telepon`, `kop_website`: Kontak & website sekolah
2. **Logo Sekolah**:
   - `school_logo`: URL thumbnail Google Drive logo sekolah
3. **Identitas Sekolah, Link Deploy & Google Drive**:
   - `nama_sekolah`, `alamat_sekolah`
   - `google_drive_folder_url`: URL folder Google Drive penyimpanan upload aset & PDF Pakta Integritas
   - `web_app_url`: URL Web App resmi berakhiran `/exec` *(juga disinkronkan ke `ScriptProperties` `WEB_APP_URL`; nilai `/dev` ditolak saat simpan)*
4. **Master Tahun Ajaran & Semester**:
   - `tahun_ajaran_aktif` (contoh: `2026/2027`)
   - `semester_aktif` (`Ganjil` / `Genap`)
   - `daftar_tahun_ajaran`: JSON string array daftar tahun ajaran (contoh: `["2026/2027","2027/2028"]`)
5. **Pejabat Penandatangan & Format Cetak**:
   - `kepala_sekolah`, `nip_kepala_sekolah`, `tempat_cetak`, `format_tanggal_cetak`

---

### 2. Sheet `Kelas` (`SHEET_NAMES.CLASSES`)

| Kolom | Tipe Data | Keterangan |
| :--- | :--- | :--- |
| `id` | Integer (PK) | ID unik kelas |
| `nama_kelas` | String | Nama kelas resmi (contoh: `XII TKJ`, `XII DKV`) |
| `tingkat` | String | Tingkat kelas (`X`, `XI`, `XII`) |
| `program_keahlian` | String | Program / kompetensi keahlian |
| `aktif` | Integer | Status aktif (`1` = Aktif, `0` = Nonaktif) |
| `created_at` | String | Timestamp pembuatan (`Asia/Makassar`) |
| `updated_at` | String | Timestamp pembaruan |

---

### 3. Sheet `Siswa` (`SHEET_NAMES.STUDENTS`)

| Kolom | Tipe Data | Keterangan |
| :--- | :--- | :--- |
| `id` | Integer (PK) | ID unik siswa |
| `class_id` | Integer (FK) | Referensi `id` di sheet `Kelas` |
| `nama_kelas` | String | Nama kelas siswa |
| `nis` | String | Nomor Induk Siswa |
| `nisn` | String | Nomor Induk Siswa Nasional (opsional) |
| `nama` | String | Nama lengkap peserta didik |
| `program_keahlian` | String | Program keahlian |
| `aktif` | Integer | Status aktif (`1` = Aktif) |
| `created_at` | String | Timestamp pembuatan |
| `updated_at` | String | Timestamp pembaruan |

---

### 4. Sheet `Guru` (`SHEET_NAMES.TEACHERS`)

| Kolom | Tipe Data | Keterangan |
| :--- | :--- | :--- |
| `id` | Integer (PK) | ID unik guru / pengawas |
| `nama` | String | Nama lengkap & gelar |
| `nip` | String | NIP / NUPTK |
| `jabatan` | String | Jabatan (contoh: `Guru Madya / Pengawas`) |
| `aktif` | Integer | Status aktif (`1` = Aktif) |
| `created_at` | String | Timestamp pembuatan |
| `updated_at` | String | Timestamp pembaruan |

---

### 5. Sheet `Mapel` (`SHEET_NAMES.MAPEL`)

| Kolom | Tipe Data | Keterangan |
| :--- | :--- | :--- |
| `id` | Integer (PK) | ID unik mata pelajaran |
| `kode_mapel` | String | Kode mapel (contoh: `MP-001`) |
| `nama_mapel` | String | Nama mata pelajaran |
| `kelompok` | String | Kelompok mapel (`Kejuruan` / `Umum`) |
| `aktif` | Integer | Status aktif (`1` = Aktif) |
| `created_at` | String | Timestamp pembuatan |
| `updated_at` | String | Timestamp pembaruan |

---

### 6. Sheet `TemplateUjian` (`SHEET_NAMES.TEMPLATES`)

| Kolom | Tipe Data | Keterangan |
| :--- | :--- | :--- |
| `id` | Integer (PK) | ID template berita acara |
| `nama_ujian` | String | Nama ujian (contoh: `Sumatif Akhir Semester (SAS) Ganjil`) |
| `tahun_ajaran` | String | Periode tahun ajaran |
| `judul_berita_acara` | String | Judul dokumen berita acara |
| `redaksi_isi` | String (HTML) | Redaksi isi lengkap dengan placeholder variabel (`[hari]`, `[tanggal]`, `[kelas]`, dll.) |
| `redaksi_pembuka` | String | Teks kalimat pembuka |
| `redaksi_poin_1` | String | Teks butir pelaksanaan ujian |
| `redaksi_poin_2` | String | Teks butir pengisian blangko |
| `label_catatan` | String | Label catatan pelaksanaan ujian |
| `aktif` | Integer | Template aktif (`1` = Aktif, `0` = Tidak) |
| `created_at` | String | Timestamp pembuatan |
| `updated_at` | String | Timestamp pembaruan |

---

### 7. Sheet `Absensi` (`SHEET_NAMES.ABSENSI`)

Menyimpan arsip Daftar Hadir Ujian beserta rekap status siswa dan tanda tangan pengawas.

| Kolom | Tipe Data | Keterangan |
| :--- | :--- | :--- |
| `id` | Integer/String (PK) | ID unik arsip daftar hadir |
| `nama_ujian`, `tahun_ajaran`, `semester` | String | Identitas periode ujian |
| `class_id`, `nama_kelas`, `tingkat` | Integer / String | Identitas kelas peserta |
| `mata_pelajaran`, `sesi`, `ruang` | String | Mata pelajaran, sesi, & ruang ujian |
| `tanggal_ujian`, `jam_mulai`, `jam_selesai` | String | Jadwal pelaksanaan ujian |
| `peserta_hadir`, `peserta_dispensasi`, `peserta_izin`, `peserta_sakit`, `peserta_tidak_hadir`, `total_peserta` | Integer | Rekap jumlah kehadiran peserta |
| `nama_pengawas_1`, `nip_pengawas_1`, `nama_pengawas_2`, `nip_pengawas_2` | String | Identitas Pengawas Ruang I & II |
| `signature_mode` | String | Mode tanda tangan (`digital` / `manual`) |
| `ttd_pengawas_1`, `ttd_pengawas_2` | String (Base64) | Data gambar tanda tangan digital pengawas |
| `data_siswa` | String (JSON) | Array JSON daftar siswa beserta status kehadiran per siswa |
| `created_at`, `updated_at` | String | Timestamp pencatatan |

---

### 8. Sheet `BeritaAcara` (`SHEET_NAMES.BERITA_ACARA`)

Menyimpan arsip Berita Acara Ujian 2 halaman beserta foto bukti pengawasan.

| Kolom | Tipe Data | Keterangan |
| :--- | :--- | :--- |
| `id` | Integer/String (PK) | ID unik arsip berita acara |
| `template_id` | Integer (FK) | Referensi ke `TemplateUjian.id` |
| `nama_ujian`, `tahun_ajaran`, `semester` | String | Identitas periode ujian |
| `class_id`, `nama_kelas`, `tingkat` | Integer / String | Identitas kelas peserta |
| `mata_pelajaran`, `tanggal_ujian`, `jam_mulai`, `jam_selesai`, `ruang` | String | Jadwal & ruang pelaksanaan |
| `peserta_seharusnya`, `peserta_hadir`, `peserta_tidak_hadir` | Integer | Rekap jumlah peserta |
| `blangko_berita_acara`, `blangko_daftar_hadir` | Integer / String | Jumlah eksemplar blangko |
| `catatan_pelaksanaan` | String | Catatan kejadian khusus selama ujian |
| `nama_pengawas_1`, `nip_pengawas_1`, `nama_pengawas_2`, `nip_pengawas_2` | String | Identitas Pengawas Ruang I & II |
| `signature_mode` | String | Mode tanda tangan (`digital` / `manual`) |
| `ttd_pengawas_1`, `ttd_pengawas_2` | String (Base64) | Data gambar tanda tangan digital |
| `foto_dokumentasi` | String (JSON) | Array JSON foto dokumentasi terkompresi |
| `created_at`, `updated_at` | String | Timestamp pencatatan |

---

### 9. Sheet `PaktaIntegritas` (`SHEET_NAMES.PAKTA_INTEGRITAS`)

Menyimpan arsip Pakta Integritas Pengawas Ruang & Panitia Pelaksana beserta tautan berkas PDF di Google Drive.

| Kolom | Tipe Data | Keterangan |
| :--- | :--- | :--- |
| `id` | Integer (PK) | ID unik pakta integritas |
| `jenis_pakta` | String | `'pengawas'` atau `'panitia'` |
| `nama_lengkap` | String | Nama lengkap penanda tangan |
| `nip` | String | NIP / NUPTK |
| `jabatan` | String | Jabatan (contoh: `Guru Pengawas`, `Ketua`, `Anggota`) |
| `tahun_ajaran`, `semester` | String | Periode SAS |
| `tempat_cetak`, `tanggal_pernyataan` | String | Kota & tanggal surat pernyataan |
| `drive_file_id` | String | ID file PDF Pakta Integritas di Google Drive |
| `drive_file_url` | String | URL pratinjau/unduh file PDF di Google Drive |
| `ttd_digital` | String (Base64) | Gambar tanda tangan digital |
| `created_at`, `updated_at` | String | Timestamp pencatatan |

---

### 10. Sheet `TemplatePaktaIntegritas` (`SHEET_NAMES.TEMPLATE_PAKTA`)

Menyimpan format redaksi dinamis Pakta Integritas untuk peran `pengawas` dan `panitia`.

| Kolom | Tipe Data | Keterangan |
| :--- | :--- | :--- |
| `id` | Integer (PK) | ID template pakta (`1` = pengawas, `2` = panitia) |
| `jenis_pakta` | String | `'pengawas'` atau `'panitia'` |
| `nama_template` | String | Nama tampilan template |
| `judul`, `subjudul` | String | Judul & subjudul resmi dokumen A4 |
| `teks_pembuka` | String | Paragraf pembuka pernyataan |
| `poin_ikrar` | String (HTML) | Daftar poin komitmen (`<ol><li>...</li></ol>`) |
| `teks_penutup` | String | Paragraf penutup sanksi/kesanggupan |
| `tempat_cetak`, `tanggal_surat`, `label_ttd` | String | Konfigurasi blok tanda tangan |
| `created_at`, `updated_at` | String | Timestamp pencatatan |

---

### 11. Sheet `Users` (`SHEET_NAMES.USERS`)

| Kolom | Tipe Data | Keterangan |
| :--- | :--- | :--- |
| `id` | Integer (PK) | ID pengguna |
| `username` | String (Unique) | Username login (`admin`, `operator`, dll.) |
| `password` | String | Kata sandi |
| `password_plain` | String | Salinan kata sandi untuk manajemen admin |
| `nama_lengkap` | String | Nama lengkap pengguna |
| `role` | String | Hak akses: `'admin'` atau `'operator'` |
| `foto` | String | Foto profil (opsional) |
| `created_at`, `updated_at` | String | Timestamp pencatatan |

---

### 12. Sheet `ActivityLogs` (`SHEET_NAMES.LOGS`)

| Kolom | Tipe Data | Keterangan |
| :--- | :--- | :--- |
| `id` | Integer (PK) | ID log aktivitas |
| `waktu` | String | Waktu kejadian (`yyyy-MM-dd HH:mm:ss` WITA) |
| `aktivitas` | String | Kode aksi (contoh: `SYSTEM_INIT`, `UPDATE_SETTINGS`, `SAVE_PAKTA`, `CLEAR_LOGS`) |
| `keterangan` | String | Ringkasan detail aktivitas |
| `ip_address` | String | Konteks / identitas pencatat |

---

## 🔄 3. Mekanisme Integritas & Pemeliharaan Data

1. **Auto-Register Kelas Baru**: Saat impor Excel atau tambah siswa dengan kelas baru, sistem otomatis menambahkan baris di sheet `Kelas` jika belum ada.
2. **Proteksi & Sinkronisasi Drive**:
   - Penghapusan satu arsip Pakta Integritas di `AdminArsipPaktaIntegritas` otomatis memindahkan berkas PDF terkait di Google Drive ke folder sampah (`setTrashed(true)`).
   - Penggantian logo/kop di `AdminPengaturan` otomatis menghapus file upload lama di Drive dengan melindungi aset bawaan default (`PROTECTED_DEFAULT_ASSET_IDS`).
3. **Invalidasi Cache Terpusat**: Setiap operasi simpan/hapus memanggil `invalidateCaches()` (atau `invalidateLogsCache()` untuk pembersihan log) sehingga data pada **Dashboard**, **Rekap Harian per Tingkat**, maupun **Arsip Daftar Hadir & Berita Acara** selalu sinkron.
4. **Role-Based Access Control (RBAC)**: Menu *Template Ujian*, *Pengaturan Kop & Drive*, dan *Manajemen User* dikhususkan untuk role `admin`, sedangkan `operator` tetap dapat mengelola data ujian, rekap, dan arsip operasional.
