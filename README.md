# OLBC Integrity Monitoring

Dashboard pemantauan kondisi struktur space frame berbasis hasil inspeksi dan
scoring (Frame, Roof, Grating, Railing, Ball Joint). Dibangun dengan React +
Vite, bisa diperbarui langsung dari browser dengan mengunggah file `.xlsx`
atau `.csv` baru — tidak perlu deploy ulang setiap ada data inspeksi baru.

## Menjalankan secara lokal

```bash
npm install
npm run dev
```

Buka `http://localhost:5173`.

## Deploy ke Vercel (paling cepat)

**Cara 1 — lewat Vercel CLI**

```bash
npm install -g vercel
vercel
```

Ikuti instruksi di terminal (login, pilih scope, konfirmasi folder project).
Setelah selesai, Vercel akan memberi URL publik seperti
`https://olbc-integrity-monitoring.vercel.app`.

**Cara 2 — lewat GitHub (disarankan untuk update jangka panjang)**

1. Buat repository baru di GitHub, lalu push folder project ini:
   ```bash
   git init
   git add .
   git commit -m "Initial commit: OLBC Integrity Monitoring dashboard"
   git branch -M main
   git remote add origin <URL_REPO_GITHUB_ANDA>
   git push -u origin main
   ```
2. Buka [vercel.com](https://vercel.com) → **Add New Project** → pilih
   repository tersebut.
3. Vercel otomatis mendeteksi framework Vite. Biarkan pengaturan default:
   - Build Command: `npm run build`
   - Output Directory: `dist`
4. Klik **Deploy**. Setelah selesai, Anda mendapat URL publik yang bisa
   dibagikan ke siapa saja.
5. Setiap kali Anda `git push` perubahan ke branch `main`, Vercel otomatis
   build ulang dan mempublikasikan versi terbaru.

## Cara memperbarui data

Dashboard yang sudah online tetap bisa menerima data baru **tanpa perlu
deploy ulang**:

1. Buka dashboard di browser.
2. Klik tombol **"Update Data (.xlsx / .csv)"** di kanan atas, atau seret
   file langsung ke kotak drop-zone.
3. Format yang dikenali otomatis (nama kolom, tidak case-sensitive):
   - `Bridge Frame` (nomor/ID segmen)
   - `Frame Score`, `Roof Score`, `Grating Score`, `Railing Score`,
     `Ball Joint Score`
   - `Healthy Index` (opsional — jika kosong, dihitung otomatis dari
     rata-rata skor komponen)
   - `Condition` (opsional — jika kosong, ditentukan otomatis dari
     Healthy Index sesuai skala pada sheet MATRIX)
4. Jika file Excel punya banyak sheet, dashboard akan mencari sheet bernama
   `All Scoring` terlebih dahulu; jika tidak ada, sheet pertama yang dipakai.

> Catatan: pembaruan data ini bersifat lokal di browser masing-masing orang
> yang membuka dashboard (belum tersinkron otomatis ke semua pengunjung).
> Jika Anda butuh satu sumber data yang sama untuk semua orang yang
> mengakses link, langkah berikutnya adalah menghubungkan dashboard ke
> sumber data bersama (misalnya Google Sheets API atau database sederhana) —
> beri tahu jika ingin dibantu menyiapkan itu.

## Struktur project

```
olbc-dashboard/
├── index.html
├── package.json
├── vite.config.js
├── vercel.json
└── src/
    ├── main.jsx      # entry point React
    └── App.jsx       # seluruh komponen dashboard (KPI, chart, tabel, upload)
```

## Palet warna

| Nama            | Hex       | Penggunaan                        |
|-----------------|-----------|------------------------------------|
| Cinnabar        | `#D64933` | Kondisi Critical / peringatan      |
| Corn            | `#F8E750` | Kondisi Poor / perhatian           |
| Pearly Purple   | `#B5628B` | Aksen sekunder                     |
| Middle Blue     | `#92DCE5` | Kondisi Fair / informasi           |
| Violet Blue     | `#7E78D2` | Warna utama / Excellent-Good       |
