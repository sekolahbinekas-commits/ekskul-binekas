# Ekskul SD Binekas (halaman web)

Halaman statis untuk GitHub Pages. Backend ada di Google Apps Script (lihat "Panduan Apps Script.md").

1. Deploy Apps Script sebagai Aplikasi web, salin URL `/exec`.
2. Isi `config.js`: `window.API_URL='URL-exec-Anda';`
3. Di Properti skrip Apps Script, isi `SITE_URL` dengan alamat halaman ini (contoh `https://sekolahbinekas-commits.github.io/ekskul-binekas/`), supaya setelah membayar orang tua kembali ke halaman ini.
4. Halaman orang tua: `index.html`. Halaman admin: `admin.html` (tidak ada tautannya dari halaman orang tua, dan selalu minta kata sandi).

Jangan menaruh Server Key Midtrans atau kata sandi admin di repo ini. Keduanya hanya ada di Properti skrip.
