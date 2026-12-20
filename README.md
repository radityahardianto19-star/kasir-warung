# Kasir Warung

Aplikasi kasir (POS) sederhana untuk warung kelontong, mudah dipakai orang tua. Dipakai lewat HP.

- **Kasir**: cari barang atau scan barcode langsung dengan kamera, bayar Tunai (ada kembalian) atau QRIS.
- **Stok**: scan barcode, foto nama barang (OCR), isi qty, harga modal, harga jual. Mendukung barang curah (kg, liter).
- **Closing**: total penjualan, keuntungan, tunai/QRIS, barang terjual, dan barang yang hampir habis (stok < 5) lengkap dengan pengingat belanja.

## Arsitektur

| Bagian | Tempat | Fungsi |
|---|---|---|
| `index.html` | GitHub Pages | Tampilan aplikasi. Kamera barcode butuh halaman HTTPS biasa, tidak bisa di dalam Apps Script |
| `apps-script/Code.gs` | Google Apps Script | API JSON ber-PIN dan penyimpanan data di Google Sheets "Data Warung" |

## Pasang sendiri

1. Buat project di https://script.google.com , tempel isi `apps-script/Code.gs`.
2. **Deploy > Deployment baru > Aplikasi web**: jalankan sebagai *Saya*, akses *Siapa saja*. Izinkan akses Sheets dan Drive. Salin URL `/exec`.
3. Ganti nilai `API_URL` di `index.html` dengan URL tersebut.
4. Aktifkan GitHub Pages: **Settings > Pages > Deploy from a branch > main / root**.
5. Buka alamat GitHub Pages di HP, buat PIN, lalu *Tambahkan ke layar utama*.

## Keamanan

Endpoint Apps Script terbuka untuk umum, jadi semua aksi dikunci dengan **PIN** (disimpan sebagai hash SHA-256, dibatasi 10 kali salah per 10 menit). Jangan bagikan PIN. Data tersimpan di Drive pemilik akun, bukan di repo ini.

## Catatan

- Perlu internet.
- QRIS memakai foto QRIS statis toko yang diunggah di menu pengaturan. Konfirmasi pembayaran dilakukan manual oleh kasir.
- Pengingat belanja membuka Google Maps (grosir/agen sembako terdekat, lihat rating di sana).
