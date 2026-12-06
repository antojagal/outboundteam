# Dasboard Outbound Team B (GitHub Pages + Apps Script API)

Konfigurasi ini membuat tampilan (`index.html`) berjalan super cepat dan ringkas di **GitHub Pages** (dan **Median.co**), sementara seluruh data tetap tersimpan aman di **Google Spreadsheet** lewat `Code.gs`.

## Langkah Setup (Sekali Saja)
1. **Deploy `Code.gs` di Google Apps Script**:
   - Buka proyek Apps Script Anda, tempel isi `Code.gs`.
   - Klik **Terapkan (Deploy) → Deployment baru → Aplikasi Web**.
   - Pilih **Jalankan sebagai: Saya** dan **Yang memiliki akses: Siapa saja**.
   - Salin **URL Web App** yang berakhiran `/exec`.
2. **Hubungkan `index.html` ke URL `/exec`**:
   - Buka `index.html`, cari baris `const GAS_WEBAPP_URL = '';` lalu isi dengan URL `/exec` Anda (contoh: `const GAS_WEBAPP_URL = 'https://script.google.com/macros/s/AKfycb.../exec';`).
3. **Push ke GitHub & Aktifkan GitHub Pages**:
   - Push `index.html` (huruf `i` kecil), `Code.gs`, dan `README.md` ke repositori GitHub Anda.
   - Di GitHub → **Settings → Pages**, pilih branch `main` (folder `/ (root)`).
   - Link ringkas `https://username.github.io/nama-repo/` langsung aktif dan siap dimasukkan ke **Median.co**!
