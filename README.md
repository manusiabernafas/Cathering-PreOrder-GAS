# Katering Pre-Order (Google Apps Script)

Website katering harian: landing page menu, pesan H-1 dengan kuota porsi, keranjang multi-tanggal, cek pesanan, dan panel dapur (rekap porsi, rute antar, label kotak, laporan). Berjalan di Google Apps Script + Google Sheets, tanpa hosting.

## File
- `Code.gs`: logika server (menu, kuota, pesanan, dapur, laporan)
- `Index.html`: landing page + menu + keranjang + cek pesanan
- `Admin.html`: panel dapur (`?page=admin`)
- `Css.html`: gaya papan kapur, ikon, coretan SVG, fungsi bersama
- `appsscript.json`: manifest

## Instalasi
1. Buat spreadsheet baru (https://sheets.new) lalu buka **Ekstensi > Apps Script**.
2. Tempel `Code.gs`. Buat file HTML `Index`, `Admin`, `Css` lalu tempel isinya.
3. Di Project Settings centang *Show "appsscript.json"* dan ganti isinya dengan file dari ZIP.
4. Jalankan fungsi `setup` dan berikan izin.
5. (Opsional) Jalankan `buatDataContoh` untuk melihat menu sebulan dan pesanan contoh.
6. **Deploy > New deployment > Web app**: Execute as *Me*, Who has access *Anyone*.

## Sheet
- **Pengaturan**: nama usaha, tagline, kota, `wa_admin`, `jam_tutup` (batas pesan H-1), `maks_hari`, `jam_antar`, `rekening`, `minimal_porsi`, `password_admin` (wajib diganti).
- **Area**: Kode, Nama Area, Ongkir, Aktif. Ongkir dihitung sekali per tanggal antar.
- **Menu**: Tanggal, Kode, Nama Menu, Kategori, Harga, Kuota, Deskripsi, Tag, Aktif. Kategori `Nasi Kotak` tampil sebagai menu utama.
- **Pesanan**: terisi otomatis. Kolom Item berisi JSON, jangan diedit manual.

## Alur harian dapur
1. Pagi: buka **Rekap dapur**, pilih tanggal hari ini, lihat total porsi per menu.
2. Cetak label kotak (tombol **Cetak label**, 2 kolom per halaman A4).
3. Kurir mengikuti **Rute antar** per area, tombol **Kabari** mengirim pesan WhatsApp ke pelanggan.
4. Tandai pesanan **Lunas** dari tab Pesanan setelah bukti transfer masuk.

## Catatan keamanan
- Harga, ongkir, kuota, dan batas waktu selalu dihitung ulang di server.
- Pengecekan kuota dan penulisan pesanan memakai LockService.
- Halaman publik tidak mengirim nama, nomor HP, atau alamat pelanggan.
- Cek pesanan wajib kode + 4 digit HP dan dibatasi percobaannya.
- Mengganti password admin di sheet langsung membatalkan sesi lama.
- Ekspor CSV memberi tanda `'` pada sel yang diawali `= + - @`.
