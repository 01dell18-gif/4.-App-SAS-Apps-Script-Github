# Panduan Deployment Dual-Host (GitHub Pages + Google Apps Script)

## 1. Deployment Backend (`backend/`)
1. Pastikan Anda sudah login `clasp` (`npx @google/clasp login`).
2. Pastikan `backend/.clasp.json` mengarah ke Script ID:
   `1T6gku6y8Lgre5nJlllgJkMULa4yANjdaTCscvFGlv499S7zqT5c9ODxz`
3. Pastikan `backend/appsscript.json` menggunakan:
   ```json
   "webapp": {
     "executeAs": "USER_DEPLOYING",
     "access": "ANYONE_ANONYMOUS"
   }
   ```
4. Jalankan `push-otomatis.cmd` (atau jalankan `npx @google/clasp push --force` lalu `npx @google/clasp deploy` dari folder `backend/`).
5. **Otorisasi Awal**: Buka editor Google Apps Script sekali dan jalankan fungsi `ensureAllMasterSheetsSeeded` atau `doGet` untuk menyetujui izin akses `SpreadsheetApp` & `DriveApp`.

## 2. Deployment Frontend (GitHub Pages / Hosting Luar)
1. Pastikan URL `/exec` terbaru terpasang di `DEFAULT_WEB_APP_URL` pada `assets/config.js` dan `backend/Code.gs`.
2. Push seluruh file root (`index.html`, 20 file `.html` lainnya, `assets/`, `.nojekyll`) ke branch `main` repository GitHub:
   `https://github.com/01dell18-gif/4.-App-SAS-Apps-Script-Github.git`
3. Aktifkan **Settings -> Pages -> Deploy from a branch (`main` / `/ (root)`)** di GitHub.
