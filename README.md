# Perpustakaan Sekolah (Google Apps Script)

Katalog buku online, kartu anggota digital, meja sirkulasi pinjam-kembali, denda otomatis, pesan buku, dan laporan. Berjalan di Google Apps Script + Google Sheets, tanpa hosting.

## File
- `Code.gs`: logika server (katalog, anggota, sirkulasi, denda, pesanan, laporan)
- `Index.html`: katalog publik + kartu anggota (NIS + PIN) + tata tertib
- `Admin.html`: meja sirkulasi petugas (`?page=admin`)
- `Css.html`: gaya, ikon, dan fungsi bersama
- `appsscript.json`: manifest

## Instalasi
1. Buat spreadsheet baru (https://sheets.new) lalu buka **Ekstensi > Apps Script**.
2. Tempel `Code.gs`. Buat file HTML `Index`, `Admin`, `Css` lalu tempel isinya.
3. Di Project Settings centang *Show "appsscript.json"* dan ganti isinya dengan file dari ZIP.
4. Jalankan fungsi `setup` dan berikan izin.
5. (Opsional) Jalankan `buatDataContoh` untuk melihat 22 buku, 26 anggota (PIN contoh `1234`), dan riwayat peminjaman.
6. **Deploy > New deployment > Web app**: Execute as *Me*, Who has access *Anyone*.

## Sheet
- **Pengaturan**: nama perpustakaan & sekolah, jam layanan, `lama_pinjam`, `maks_pinjam`, `denda_per_hari`, `denda_maks`, `maks_pesan`, `password_admin` (wajib diganti).
- **Buku**: Kode, ISBN, Judul, Penulis, Penerbit, Tahun, Kategori, Rak, Eksemplar, Sinopsis, Ditambahkan, Aktif (YA/TIDAK).
- **Anggota**: NIS/NIP, Nama, Kelas, Jenis (Siswa/Guru), No HP, PIN (hash, diisi dari panel), Aktif.
- **Peminjaman** dan **Pesanan**: terisi otomatis.

## Alur petugas
1. **Sirkulasi**: ketik NIS, tekan Cek. Kartu menunjukkan boleh pinjam atau alasannya (terlambat, denda, kuota penuh).
2. Tambahkan kode buku (bisa beberapa), tekan **Catat peminjaman**.
3. Pengembalian dan perpanjangan dilakukan dari kartu anggota yang sama.
4. **Sedang dipinjam**: lihat semua pinjaman, saring yang terlambat, kirim pengingat WhatsApp.
5. **Pesanan**: buku yang sudah kembali ditandai *Siap diambil* untuk pemesan pertama.

## Catatan keamanan
- Stok, kuota, denda, dan antrean dicek di server dalam LockService.
- Katalog publik tidak mengirim nama peminjam atau nomor HP.
- PIN anggota disimpan sebagai hash HMAC; mengganti PIN mengeluarkan sesi lama.
- Percobaan PIN dan password dibatasi.
- Mengganti password admin di sheet langsung membatalkan sesi petugas.
- Ekspor CSV memberi tanda `'` pada sel yang diawali `= + - @`.
