# Maintenance Daily Tracker (Google Apps Script)

Web app responsif untuk pelaporan pekerjaan pemeliharaan menggunakan Google Sheets dan Google Drive.

## Deploy

1. Buat proyek di [script.google.com](https://script.google.com) dan unggah file `.gs`, `.html`, serta `appsscript.json` pada folder ini (Apps Script editor mengenali file `Index`, `Styles`, dan `App` sebagai file HTML).
2. Jalankan `setupDatabase()` dari editor, lalu izinkan akses Sheets dan Drive. Fungsi ini membuat spreadsheet, folder foto, tiga sheet, dan akun awal. Salin URL spreadsheet dari hasil eksekusi bila dibutuhkan.
3. Deploy > New deployment > Web app. Jalankan sebagai pemilik deployment. Atur akses sesuai kebijakan organisasi; PRD meminta akses anonim.
4. Buka URL deployment. Akun awal memakai PIN `1234`; manager sebaiknya mengganti PIN sesudah login.

File GAS disusun modular: `Code.gs`, `Auth.gs`, `Tasks.gs`, `Admin.gs`, `Index.html`, `Styles.html`, dan `App.html`. Tidak diperlukan build step.

## Mode percobaan localhost

1. Jalankan `npm start`, lalu buka `http://localhost:4173`.
2. Workbook demo `Maintenance_Tracker_Dummy.xlsx` otomatis dibuat dengan sheet `Master_Tim`, `Master_Pekerjaan`, dan `Log_Harian` beserta data contoh.
3. Foto yang diunggah disimpan di folder `uploads` dan alamat file-nya dicatat di workbook. Data dan foto tetap tersedia setelah server direstart.
4. Mode ini memerlukan Python dan `openpyxl` (`python -m pip install openpyxl`). Login demo menggunakan akun di workbook, PIN awal `1234`.

Workbook adalah salinan data lokal untuk percobaan. File ini terpisah dari spreadsheet GAS dan tidak disinkronkan ke Google Sheets.

## Catatan konfigurasi

- Apps Script Web App URL/history dan browser storage dapat berperilaku berbeda di browser tertanam. Sesi juga diverifikasi di setiap endpoint server.
- Ekspor XLSX memuat SheetJS secara on-demand dari jsDelivr; fungsi aplikasi selain ekspor tidak bergantung pada CDN.
- `setupDatabase()` idempoten terhadap data sheet. Spreadsheet ID dan folder ID disimpan di Script Properties.
