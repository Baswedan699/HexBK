# SIP-BK — Sistem Informasi Guru Bimbingan Konseling

Aplikasi manajemen Bimbingan Konseling (BK) sekolah berbasis **React 18 (Statis/CDN)** dengan **Google Sheets + Google Apps Script** sebagai backend database API, siap tayang gratis di **GitHub Pages** tanpa server atau proses build Node.js.

## Struktur Repositori

```text
sip-bk/
├── .nojekyll           # Menonaktifkan pemrosesan Jekyll di GitHub Pages
├── index.html          # Frontend SPA (React 18 UMD, Tailwind, SheetJS, jsPDF, JsBarcode)
├── README.md           # Panduan instalasi & deployment
└── backend/
    └── Code.gs         # Backend REST API Google Apps Script