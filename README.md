# Maintenance Daily Tracker (GitHub Pages + Google Apps Script)

Web app responsif untuk pelaporan pekerjaan pemeliharaan dengan arsitektur terpisah: **Frontend statis di GitHub Pages** (`docs/`) dan **Backend JSON API + Database Google Sheets/Drive di Google Apps Script** (`backend/`).

## Struktur Folder

- `docs/` — Frontend statis (`index.html`, `styles.css`, `config.js`, `app.js`) untuk GitHub Pages.
- `backend/` — Backend GAS (`Code.gs`, `Auth.gs`, `Tasks.gs`, `Admin.gs`, `appsscript.json`, `.clasp.json`, `.claspignore`).
- `local-server.js` & `local-store.py` — Server uji coba lokal menggunakan workbook dummy `Maintenance_Tracker_Dummy.xlsx` dan folder `uploads/`.

## Deploy & Konfigurasi Produksi

### 1. Backend & Database (Google Apps Script)
1. Masuk ke folder `backend/` dan pastikan `.clasp.json` mengarah ke `scriptId` proyek GAS Anda, lalu jalankan `clasp push --force`.
2. Buka Apps Script Editor (`clasp open`), jalankan fungsi `setupDatabase()` sekali, lalu izinkan akses Google Sheets dan Google Drive. Fungsi ini membuat spreadsheet (atau memakai yang terhubung), folder foto `FOTO_UPDATE_MTC_VSC`, tiga sheet (`Master_Tim`, `Master_Pekerjaan`, `Log_Harian`), serta akun awal (PIN `1234`; manager sebaiknya mengganti PIN sesudah login).
3. Klik **Deploy → New deployment → Web app**:
   - **Execute as:** `Me`
   - **Who has access:** `Anyone`
4. Salin Web App URL (`/exec`) hasil deployment.
5. *Saat update kode backend di kemudian hari:* jalankan `clasp push --force`, lalu perbarui lewat **Deploy → Manage deployments → Edit (ikon pensil) → Version: New version → Deploy** agar URL `/exec` tidak berubah.

### 2. Frontend (GitHub Pages)
1. Masukkan Web App URL (`/exec`) pada `GAS_API_URL` di `docs/config.js`.
2. Commit dan push ke branch `main` repository GitHub.
3. Di GitHub repo, buka **Settings → Pages → Build and deployment**:
   - **Source:** `Deploy from a branch`
   - **Branch:** `main`, folder **`/docs`** → **Save**.
4. Akses aplikasi melalui URL GitHub Pages Anda.

## Mode Percobaan Localhost

1. Kosongkan `GAS_API_URL` (`''`) di `docs/config.js` jika ingin menguji menggunakan database lokal `/api` (jika terisi URL `/exec`, frontend akan langsung menembak backend GAS).
2. Jalankan `npm start`, lalu buka `http://localhost:4173`.
3. Workbook demo `Maintenance_Tracker_Dummy.xlsx` otomatis dibuat dengan sheet `Master_Tim`, `Master_Pekerjaan`, dan `Log_Harian` beserta data contoh.
4. Foto yang diunggah disimpan di folder `uploads/` dan alamat file-nya dicatat di workbook. Data dan foto tetap tersedia setelah server direstart.
5. Mode ini memerlukan Python dan `openpyxl` (`python -m pip install openpyxl`). Login demo menggunakan akun di workbook, PIN awal `1234`.

Workbook lokal terpisah dari spreadsheet GAS dan tidak disinkronkan ke Google Sheets.

## Catatan Teknis

- Komunikasi `docs/` → GAS menggunakan `fetch()` `POST` dengan `Content-Type: text/plain;charset=utf-8` (format `{ fn, args }`) agar tidak memicu preflight CORS `OPTIONS` pada Google Apps Script.
- Sesi login disimpan di `localStorage` dan diverifikasi ulang oleh server pada setiap endpoint lewat `validateSession_()`.
- Ekspor XLSX memuat SheetJS secara on-demand dari jsDelivr; fungsi aplikasi selain ekspor tidak bergantung pada CDN.
- `setupDatabase()` bersifat idempoten. `SPREADSHEET_ID`, `ROOT_FOLDER_ID`, dan `SESSION_SECRET` disimpan di Script Properties GAS.
