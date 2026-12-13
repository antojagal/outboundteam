# Dashboard Outbound Team B (Medan DC) v5.0 — GitHub Pages + Firebase

Paket produksi bersih tanpa data dummy, tanpa auto-login, dan tanpa kredensial pribadi di dalam kode.

## Cara Setup (5 Menit)
1. **Aktifkan GitHub Pages:**
   - Upload `index.html`, `apps-script/`, dan `README.md` ke repository GitHub Anda (`main` branch).
   - Buka **Settings → Pages → Source: Deploy from a branch → Branch: `main` / `(root)` → Save**.
2. **Setup Awal Saat Database Kosong:**
   - Buka URL GitHub Pages Anda. Halaman selalu berhenti di layar **Masuk Dashboard**.
   - Karena data masih kosong, tombol **Setup Awal / Import JSON (Database Kosong)** otomatis muncul di layar Login.
   - Klik tombol tersebut untuk langsung masuk ke **Pengaturan → Hak Akses & Sistem**, lalu:
     - Isi **Firebase Realtime Database URL** & **Gemini API Key** (disarankan batasi HTTP Referrer API key di Google AI Studio ke domain `*.github.io`).
     - Lakukan **Import Backup JSON** (atau tambahkan akun Team Lead pertama di menu **Data Anggota**).
3. **Aktifkan Draft Gmail Perusahaan (Opsi 1):**
   - Pasang `apps-script/Code.gs` di `script.google.com`, isi `FIREBASE_DB_URL` & `FIREBASE_DB_SECRET` di **Project Settings → Script Properties**, lalu jalankan `installOneMinuteTrigger()` satu kali.
