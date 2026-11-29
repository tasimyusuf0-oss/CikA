# CikA (Cikali Admin)

E-Surat dan arsip digital UPTD SPF SD Inpres Bira 1.

## Isi repositori

| Berkas | Fungsi |
|---|---|
| `index.html` | Aplikasi (halaman utama GitHub Pages) |
| `manifest.webmanifest`, `icon-*.png` (termasuk versi maskable) | Agar bisa dipasang di layar utama HP |
| `.nojekyll` | Mematikan pemrosesan Jekyll |
| `backend/Code.gs` | Backend Apps Script (tempel ke proyek Apps Script, bukan ke GitHub Pages) |

## Pasang di GitHub Pages

1. Buat repositori baru di GitHub, unggah semua isi folder ini.
2. Settings > Pages > Build and deployment > Source: **Deploy from a branch**, Branch: `main`, folder `/ (root)` > Save.
3. Tunggu 1-2 menit. Alamat: `https://NAMA-AKUN.github.io/NAMA-REPO/`

Tanpa langkah berikutnya, aplikasi berjalan **mode lokal**: data tersimpan di browser perangkat masing-masing.

## Hubungkan ke server (Apps Script + Supabase)

1. Ikuti petunjuk di bagian atas `backend/Code.gs` (Supabase, Script Properties, `setupDatabase`).
2. Apps Script: **Deploy > Deployment baru > Aplikasi web**
   - Jalankan sebagai: **Saya**
   - Yang memiliki akses: **Siapa saja** (wajib agar bisa dipanggil dari GitHub Pages)
3. Salin URL berakhiran `/exec`.
4. Di `index.html`, cari `var API_URL = '';` lalu isi dengan URL tadi. Commit.
5. Setiap mengubah `Code.gs`: Deploy > Kelola deployment > Edit > **Versi baru** (URL tetap sama).

## Catatan keamanan

- Siapa pun yang tahu URL `/exec` dapat memanggil fungsi API yang diizinkan. Jangan sebarkan URL tersebut.
- Jangan pernah menaruh `SUPABASE_KEY` (service_role) di `index.html` atau di GitHub. Kunci itu hanya boleh di Script Properties.
- Kunci admin pada tampilan hanya pengaman di sisi browser, bukan perlindungan data di server.
