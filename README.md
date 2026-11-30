# Jaya Warna e-POS (YUDA e-POS)

Aplikasi kasir, stok cat, dan colourant tinting untuk toko cat.
Frontend statis (HTML) di GitHub Pages, database di Google Sheet, backend Google Apps Script.

```
Browser (index.html)  →  Google Apps Script (Web App)  →  Google Sheet
```

## Isi repositori

| Path | Fungsi |
|---|---|
| `index.html` | Aplikasi utama: kasir, stok, tinting, pengaturan |
| `laporan.html` | Laporan penjualan dan laba kotor (Admin/Owner) |
| `audit.html` | Log aktivitas sistem (Owner) |
| `backend/Code.gs` | Kode Google Apps Script (`doGet` / `doPost`) |
| `backend/appsscript.json` | Manifest Apps Script (zona waktu Asia/Jakarta, akses Web App) |
| `database/*.xlsx` | Template database Google Sheet (rumus, header di baris 4) |
| `.nojekyll` | Supaya GitHub Pages menyajikan file apa adanya |

## Cara pasang

### 1. Database (Google Sheet)
1. Buka Google Drive → **Baru → Upload file** → pilih file `.xlsx` di folder `database/`.
2. Buka file itu → **File → Simpan sebagai Google Spreadsheet**.
3. Jangan mengubah nama sheet dan urutan kolom. Header berada di **baris 4**.

### 2. Backend (Apps Script)
1. Di Google Sheet: **Ekstensi → Apps Script**.
2. Hapus isi `Code.gs` bawaan, tempel isi `backend/Code.gs`, lalu **Simpan**.
3. **Terapkan → Deployment baru → Jenis: Aplikasi web**
   - Jalankan sebagai: **Saya**
   - Yang memiliki akses: **Siapa saja**
4. Izinkan akses saat diminta, lalu salin **URL Web App** (berakhiran `/exec`).
5. Tes di browser: `URL_WEB_APP?action=ping` → harus muncul `"status":"ok"`.

> Setiap kali `Code.gs` diubah, buat **Deployment baru / kelola deployment → versi baru**.
> Jika tidak, aplikasi masih memakai kode lama dan input kasir tidak masuk ke Sheet.

### 3. Frontend (GitHub Pages)
1. Upload semua file di repositori ini ke GitHub.
2. **Settings → Pages → Source: Deploy from a branch → `main` / `(root)`**.
3. Buka `https://USERNAME.github.io/NAMA-REPO/`.
4. Di aplikasi, buka **Pengaturan**, tempel URL Web App, simpan.

## Pemecahan masalah

| Gejala | Penyebab umum | Solusi |
|---|---|---|
| Input kasir tidak masuk Sheet | Deployment belum diperbarui, atau akses bukan "Siapa saja" | Deploy ulang (versi baru), cek `?action=ping` |
| `Sheet tidak ditemukan` | Nama sheet diubah | Kembalikan nama sheet persis seperti template |
| `Kolom kunci tidak ditemukan` | Header baris 4 diubah | Kembalikan nama header |
| Halaman laporan/audit "Akses ditolak" | Belum login dari `index.html` | Login dulu sebagai Admin/Owner |
| Data tidak berubah setelah update kode | Cache browser | Muat ulang paksa (Ctrl+Shift+R) |

## Backup
Unduh Google Sheet secara berkala: **File → Unduh → Microsoft Excel (.xlsx)**.
Jangan commit file ekspor berisi data transaksi asli ke repositori publik.

## Catatan keamanan
Baca bagian "Keamanan" sebelum repositori dibuat **publik**: URL Web App dan data
login tidak boleh terbuka untuk umum. Disarankan repositori **Private**.
