# Sipaling BK

Sistem informasi guru Bimbingan Konseling: GitHub Pages + Google Apps Script + Google Sheets.

```
sipaling-bk/
├── index.html
├── config.js
├── backend/Code.gs
└── README.md
```

## 1. Backend
1. Buat Google Sheets baru, buka **Extensions > Apps Script**, tempel isi `backend/Code.gs`.
2. **Project Settings > Script Properties**: tambah `API_KEY` berisi kata sandi panjang dan acak.
3. Jalankan fungsi `setup` sekali dan beri izin.
4. **Deploy > New deployment > Web app**. Execute as: **Me**. Who has access: **Anyone**.
5. Salin URL `/exec` ke `config.js`.

Setelah mengubah `Code.gs`: **Manage deployments > Edit > New version**.

## 2. GitHub Pages
1. Buat repositori, unggah semua file dengan struktur di atas.
2. **Settings > Pages > Deploy from a branch > main / (root)**.
3. Buka `https://USERNAME.github.io/NAMA-REPO/`, masuk dengan nilai `API_KEY`.
4. Isi menu **Pengaturan** (kop surat dan nama penanda tangan).

## Impor siswa
Kolom: `nis, nama, kelas, jk, wali, telepon`. NIS yang sama akan diperbarui.

## Keamanan data siswa
- Jangan commit data siswa atau `API_KEY` ke repositori.
- Jangan bagikan Google Sheets secara publik.
- Satu kunci dipakai bersama. Untuk banyak pengguna atau hak akses berbeda, tambahkan login per akun.
- Ganti `API_KEY` bila bocor atau ada pergantian petugas.

## Catatan
Ambang pantauan: 25 poin atau 3 alpa (pembinaan), 75 poin atau 5 alpa (panggil orang tua). Sesuaikan di fungsi `summary` pada `index.html`.
