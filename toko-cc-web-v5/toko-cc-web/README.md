# Sistem Pencatatan Stok dan Penjualan Toko CC (versi 4)

Situs web lokal untuk mencatat barang, barang masuk dan keluar, dan riwayat penjualan.
Dibuat berdasarkan business rule hasil wawancara dengan Pak Joseph. Situs **tidak** dipublikasikan ke internet:
hanya bisa dibuka dari perangkat yang diberi izin, dan semua pengguna harus masuk dengan kata sandi.

Teknologi: Python, Flask, SQLite (satu berkas `data/toko.db`). Tidak perlu memasang server database,
tidak memakai CDN, dan tetap jalan tanpa internet.

## Menjalankan

**Windows:** klik dua kali `jalankan-toko.bat`. Pertama kali, berkas ini menyiapkan semuanya sendiri
(butuh Python terpasang), membuat database, dan menampilkan kata sandi awal (pemilik: `centralcompucell`, manajer: `compucellmanajer`). Segera ganti lewat menu Akun saya. Selanjutnya
cukup klik dua kali lagi, lalu buka alamat yang tertera (biasanya http://127.0.0.1:5000) di browser.

**macOS atau Linux:** `./jalankan-toko.sh`

**Manual:**
```
pip install -r requirements.txt
python app.py init      # sekali saja: membuat database dan akun pemilik dan manajer
python app.py demo      # opsional: isi data contoh untuk mencoba
python app.py           # jalankan situs
```

## Dibuka dari HP atau laptop lain

Perangkat apa pun yang punya browser bisa dipakai. Database hanya diakses oleh komputer toko, jadi tidak ada
yang perlu dipasang di HP atau laptop lain. Syaratnya perangkat itu tersambung ke Wi-Fi yang sama dengan komputer toko.

1. Di `pengaturan.txt`, hapus tanda `#` pada `TOKO_HOST=0.0.0.0` dan `TOKO_IZIN_IP=...` lalu isi rentang jaringan toko,
   misalnya `127.0.0.1,::1,192.168.1.0/24`.
2. Jalankan ulang situs. Dari HP, buka `http://ALAMAT-IP-KOMPUTER-TOKO:5000`.
3. Alamat IP HP bisa berubah-ubah. Karena itu lebih mudah mengizinkan rentang jaringan toko daripada satu per satu.
   Perangkat tambahan juga bisa diizinkan dari menu **Perangkat berizin** di dalam situs.
4. Pastikan Wi-Fi toko memakai kata sandi, karena semua perangkat di Wi-Fi itu bisa mencoba membuka halaman masuk.

Alamat publik (internet) ditolak oleh situs, sesuai BR-14.

## Peran

| Peran | Bisa |
|---|---|
| Manajer | Pekerjaan harian: input dan ubah barang, barang masuk dan keluar, penjualan, pembatalan penjualan, impor Excel. Melihat stok, laporan, dan daftar cadangan. Mengganti kata sandi sendiri |
| Pemilik usaha | Semua hak manajer, ditambah hak pengelolaan yang hanya dimiliki pemilik: **perangkat berizin**, **kelola akun** (reset kata sandi), **cadangan manual**, **memulihkan database dari cadangan**, dan **jejak audit** |

Menu Perangkat berizin, Kelola akun, dan Jejak audit tidak tampil untuk manajer, dan alamatnya ditolak (403) bila dibuka langsung.

## Fitur

- **Data barang:** nama, merek, kategori, harga, kode barang atau barcode (opsional), stok minimum (opsional).
  Merek dan kategori disimpan di tabel sendiri, jadi `mouse` dan `Mouse` tidak menjadi dua kategori.
  Setiap perubahan harga tercatat (siapa dan kapan). Barang yang tidak bermerek dicentang **Barang ini tidak bermerek**
  dan dicatat dengan merek `Tanpa merek` (merek tetap wajib, jadi tidak ada barang tanpa merek di database).
- **Barang masuk dan keluar:** dicatat manual, dengan waktu kejadian yang bisa diisi untuk memindahkan catatan karyawan.
  Barang yang terjual otomatis tercatat keluar.
- **Penjualan:** kasir multi-barang, pembayaran Tunai, QRIS, atau Transfer. Harga disimpan per transaksi.
  Kode barang bisa diketik atau dipindai di kolom pencarian.
- **Pembatalan penjualan:** untuk koreksi salah input. Penjualan tidak dihapus, statusnya menjadi Batal dan barangnya
  dicatat masuk kembali, lengkap dengan alasan. Ini bukan refund: toko tidak menerima pengembalian barang (BR-12).
- **Laporan:** total, per metode pembayaran, per kategori, barang terlaris, dan per hari untuk periode pilihan.
  Grafik 7 hari di Beranda. Unduh Excel (.xlsx) untuk penjualan, stok, serta barang masuk dan keluar. Setiap isian berada di kolomnya sendiri, jadi langsung rapi di Excel tanpa pengaturan pemisah.
- **Impor Excel:** isi template `.xlsx` (satu kolom satu isian), lalu unggah. Barang baru, merek baru, dan kategori baru ditambahkan otomatis; barang yang sudah ada diperbarui. CSV lama tetap bisa dibaca. Unggah daftar barang dan stok awal sekaligus. Seluruh berkas diperiksa dulu, jika ada satu baris yang
  salah maka tidak ada yang disimpan. Kolom `merek` wajib terisi: untuk barang tidak bermerek tulis `Tanpa merek`
  (atau `No brand`). Kolom merek yang kosong dianggap salah, supaya baris yang terlewat tidak lolos begitu saja.
  Template: tombol Unduh template Excel di halaman Impor, atau berkas `contoh-barang.xlsx`.
- **Sisa stok:** BR-19 menyatakan jumlah stok dilengkapi pada tahap berikutnya, jadi secara bawaan tabel Stok hanya
  menampilkan total masuk dan keluar. Setelah stok awal semua barang diinput (misalnya lewat impor Excel), ubah
  `TOKO_HITUNG_SISA_STOK=1` di `pengaturan.txt`. Setelah itu muncul kolom Sisa stok, peringatan stok menipis,
  dan penjualan atau barang keluar yang melebihi sisa stok ditolak.
- **Cadangan:** otomatis sekali sehari saat pengguna pertama masuk (60 terakhir disimpan), bisa diunduh dari menu
  Cadangan data, dan bisa disalin otomatis ke flashdisk lewat `TOKO_CADANGAN_KE`. Tombol **Cadangkan sekarang** hanya
  untuk pemilik.
- **Akun:** pengguna mengganti kata sandi sendiri di menu Akun saya. Kolom kata sandi punya tombol Lihat/Tutup dan
  peringatan bila Caps Lock aktif.
- **Kelola akun (pemilik):** memilih akun yang ingin direset lalu mengisi kata sandi baru. Pemilik harus memasukkan
  kata sandinya sendiri sebagai konfirmasi. Setelah direset, sesi akun itu langsung berakhir dan penggunanya harus
  masuk lagi dengan kata sandi baru.
- **Perangkat berizin (pemilik):** menambah dan mencabut alamat perangkat yang boleh membuka situs.
- **Jejak audit (pemilik):** catatan siapa melakukan apa, kapan, dan dari alamat mana. Mencakup masuk (berhasil dan
  gagal), tambah, ubah, dan nonaktifkan barang, impor, barang masuk dan keluar, penjualan dan pembatalannya, izin
  perangkat, ganti dan reset kata sandi, cadangan manual, dan pemulihan. Bisa difilter per tanggal, pengguna, dan
  jenis aksi. Kata sandi tidak pernah dicatat, dan situs tidak menyediakan cara mengubah atau menghapus catatannya.
- **Detail kenyamanan:** tombol Ke atas di halaman
  panjang, dan isyarat (bunyi pendek, baris berkedip, teks status) saat barang ditambahkan di kasir. Bunyi bisa
  dimatikan lewat kotak centang di halaman Catat penjualan.

## Memulihkan cadangan

**Dari situs (pemilik):** menu Cadangan data, bagian Memulihkan data. Pilih berkas cadangan, isi kata sandi pemilik,
lalu konfirmasi. Data saat ini disimpan lebih dulu sebagai `sebelum-pulih-...db` di folder cadangan, jadi pemulihan
bisa dibatalkan. Setelah selesai semua pengguna keluar dan harus masuk lagi. Lakukan saat tidak ada yang sedang
mencatat transaksi.

Yang ikut kembali ke kondisi cadangan: barang, penjualan, **akun dan kata sandi**, dan **daftar perangkat berizin**.

**Dari terminal:** tutup situs, lalu di folder aplikasi jalankan `python app.py pulihkan` untuk melihat daftar dan
`python app.py pulihkan NAMA_BERKAS` untuk memulihkan. Cara ini juga jalur darurat bila pemilik lupa kata sandi
(`python app.py atur-sandi pemilik`).

## Pemetaan business rule

| Business rule | Wujud di sistem |
|---|---|
| BR-04 | `sales.metode` hanya Tunai, QRIS, Transfer |
| BR-05, BR-06 | Manajer memasukkan catatan manual ke sistem, waktu kejadian bisa diisi manual |
| BR-09 | `items` dengan nama, `brands`, `categories`, harga |
| BR-10 sampai BR-12 | Tidak ada fitur garansi atau refund. Pembatalan hanya koreksi salah input |
| BR-13, BR-14 | Pembatasan alamat IP (pengaturan dan menu Perangkat berizin), alamat publik ditolak |
| BR-15, BR-16, BR-17 | Dua peran. Manajer menginput data harian. Pemilik bisa semua pekerjaan manajer dan memegang pengelolaan (perangkat, akun, pemulihan, audit). Setiap catatan menyimpan siapa pelakunya |
| BR-18 | Seluruh data tersimpan terstruktur di SQLite dengan kunci asing dan batasan |
| BR-19 | Sisa stok diaktifkan lewat `TOKO_HITUNG_SISA_STOK` |

## Skema database

```mermaid
erDiagram
    USERS ||--o{ SALES : mencatat
    USERS ||--o{ MOVEMENTS : mencatat
    USERS ||--o{ PRICE_LOG : mengubah
    BRANDS ||--o{ ITEMS : bermerek
    CATEGORIES ||--o{ ITEMS : berkategori
    ITEMS ||--o{ SALE_ITEMS : terjual_di
    SALES ||--|{ SALE_ITEMS : berisi
    ITEMS ||--o{ MOVEMENTS : bergerak
    SALES |o--o{ MOVEMENTS : menghasilkan
    ITEMS ||--o{ PRICE_LOG : riwayat_harga
    USERS { int id PK  text username  text nama  text role  text password_hash }
    BRANDS { int id PK  text nama }
    CATEGORIES { int id PK  text nama }
    ITEMS { int id PK  text kode  text nama  int brand_id FK  int category_id FK  int harga  int stok_minimum  int aktif }
    SALES { int id PK  text waktu  text metode  int total  text status  int dicatat_oleh FK }
    SALE_ITEMS { int id PK  int sale_id FK  int item_id FK  int jumlah  int harga }
    MOVEMENTS { int id PK  text waktu  int item_id FK  text jenis  int jumlah  text keterangan  int sale_id FK }
    PRICE_LOG { int id PK  int item_id FK  int harga_lama  int harga_baru  int diubah_oleh FK }
```

Tabel `computers` (daftar perangkat berizin) berdiri sendiri dan tidak berelasi dengan tabel lain.

Tabel `audit_log` (jejak audit) baru ada di versi 4: `id`, `waktu`, `user_id` (kunci asing ke `users`, kosong untuk
percobaan masuk yang gagal), `aksi`, `rincian`, `ip`. Diagram di atas belum memuatnya.

## Memperbarui dari versi 3 ke versi 4

Ganti berkas aplikasi lalu jalankan seperti biasa. Tabel `audit_log` dan merek `Tanpa merek` dibuat otomatis,
data lama tidak berubah. Semua pengguna harus masuk lagi satu kali. Mulai versi ini manajer tidak lagi bisa mengelola
perangkat berizin, memulihkan database, atau membuat cadangan manual, dan pemilik bisa mengerjakan pekerjaan harian.
Catatan sebelum versi 4 tidak ada di jejak audit (hanya aksi sesudahnya yang tercatat). Data penjualan, barang masuk,
dan perubahan harga lama tetap punya pencatatnya sendiri di tabelnya.

## Memperbarui dari versi 2

Fitur supplier sudah dihapus (skema versi 3). Database lama otomatis dinaikkan saat situs dijalankan: tabel
`suppliers` dibuang dan nama supplier lama dipindahkan ke kolom keterangan catatan barang masuk, jadi riwayat tidak
hilang. Salinan pengaman dibuat di `data/toko-sebelum-v3.db`.

## Memperbarui dari versi 1

Cukup ganti berkas aplikasi lalu jalankan seperti biasa. Database lama otomatis dinaikkan ke skema baru saat situs
dijalankan, dan salinan pengaman dibuat di `data/toko-sebelum-v2.db`. Kategori, merek, dan sumber barang yang tadinya
teks diubah menjadi tabel sendiri tanpa mengubah jumlah atau riwayat.

## Batasan yang perlu diketahui

- Pembatasan alamat IP bukan autentikasi perangkat yang kuat. Di jaringan Wi-Fi yang sama, alamat IP bisa dipalsukan.
  Karena itu kata sandi tetap wajib, dan Wi-Fi toko perlu memakai kata sandi.
- Situs berjalan di HTTP biasa. Cocok untuk jaringan toko, tetapi jangan dibuka lewat jaringan yang tidak dipercaya.
- Penjualan dan catatan barang masuk atau keluar tidak bisa diedit atau dihapus, supaya riwayat utuh. Koreksi lewat
  pembatalan atau catatan baru.
- Jangan simpan folder `data/` di flashdisk atau folder jaringan, karena SQLite mode WAL butuh disk lokal.
  Simpan salinan saja (cadangan) di sana.
- Satu penginput pada satu waktu sudah lebih dari cukup. Banyak penginput bersamaan belum diuji.
- Jejak audit tidak bisa diubah lewat situs, tetapi orang yang bisa membuka berkas `data/toko.db` langsung dengan
  program database tetap bisa mengubahnya. Jaga komputer toko dan cadangannya.
- Memulihkan database mengembalikan juga akun dan kata sandi ke kondisi cadangan. Bila setelah itu ada yang lupa
  kata sandinya, reset lewat menu Kelola akun atau perintah `atur-sandi`.
