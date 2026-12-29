# Peminjaman Aset IT — Badan Komunikasi Pemerintah RI

Aplikasi web internal untuk mengelola peminjaman aset IT (laptop, kamera, dan perangkat lain) di lingkungan Badan Komunikasi Pemerintah Republik Indonesia. Aplikasi ini menggantikan pencatatan manual dengan sistem digital: pegawai dapat melihat ketersediaan aset, meminjam dengan memindai barcode label aset, dan admin dapat memantau seluruh riwayat peminjaman secara real-time.

Aplikasi dibangun di atas **Google Apps Script** dengan **Google Sheets** sebagai basis data, sehingga tidak membutuhkan server berbayar dan seluruh data berada di akun Google instansi.

**Author:** Naufal Daffa Erlangga
**Copyright:** © 2026 Naufal Daffa Erlangga

## Tampilan Aplikasi

![Halaman login dengan Google](docs/login.jpg)

![Dashboard inventaris](docs/dashboard.jpg)

![Log aktivitas peminjaman](docs/log-aktivitas.jpg)

![Manajemen barang dan stok unit](docs/manajemen-barang.jpg)

| Tambah unit dari barang yang sudah ada | Tambah jenis barang baru |
|---|---|
| ![Tambah unit barang ada](docs/tambah-unit-barang-ada.jpg) | ![Tambah unit barang baru](docs/tambah-unit-barang-baru.jpg) |

![Cetak label QR code unit](docs/label-qr.jpg)

![Manajemen pengguna](docs/manajemen-pengguna.jpg)

## Latar Belakang

Pencatatan peminjaman aset IT sebelumnya dilakukan manual sehingga sulit mengetahui aset mana yang sedang dipinjam, siapa peminjamnya, dan kapan harus kembali. Aplikasi ini menyelesaikan masalah tersebut dengan satu pintu digital: katalog aset per unit, alur pinjam–kembali yang tercatat, label barcode untuk identifikasi cepat, dan login terbatas domain instansi agar hanya pegawai yang dapat mengakses.

## Fitur Utama

- **Login Google terbatas domain instansi** — hanya akun `@gca.go.id` yang diterima dan diverifikasi di sisi server; pengguna anonim hanya melihat halaman login.
- **Katalog aset per unit** — setiap unit memiliki lokasi, foto, dan nomor BMN sendiri, bukan sekadar nama barang.
- **Scan barcode** — pindai label aset, login dengan email, dan peminjam otomatis tercatat sebagai akun yang sedang login.
- **Alur peminjaman & pengembalian** — status aset berubah mengikuti transaksi, lengkap dengan riwayat dan audit log.
- **Cetak label barcode** — termasuk cetak semua label sekaligus untuk ditempel pada aset.
- **Manajemen pengguna & peran** — admin terakhir dilindungi agar tidak terhapus; penghapusan data diarsipkan, bukan hilang permanen.
- **Sesi persisten ter-hash** — login tetap aman tanpa menyimpan kredensial mentah.

## Teknologi

| Bagian | Teknologi |
|---|---|
| Backend | Google Apps Script (`Code.gs`) |
| Frontend | HTML, CSS, JavaScript satu halaman (`Index.html`) |
| Basis data | Google Sheets (sheet `Barang`, `Unit`, `Peminjaman`, `Users`, `AuditLog`) |
| Autentikasi | Google Identity Services (OAuth 2.0) |

## Cara Instalasi

Instalasi dilakukan sekali oleh admin instansi. Siapkan akun Google instansi, lalu ikuti langkah berikut secara berurutan.

### 1. Buat spreadsheet basis data

1. Buka [Google Sheets](https://sheets.google.com) dan buat spreadsheet baru, misalnya bernama `Stok Barang IT`.
2. Buat lima sheet dengan nama persis: `Barang`, `Unit`, `Peminjaman`, `Users`, dan `AuditLog`.
3. Isi baris pertama (header) masing-masing sheet:
   - `Barang`: `kode`, `nama`, `foto`
   - `Unit`: `id`, `kode`, `status`, `keterangan`, `bmn`
   - `Peminjaman`: `id`, `kode_unik`, `nama_barang`, `email`, `nama_peminjam`, `tgl_pinjam`, `status`, `tgl_kembali`
   - `Users`: `email`, `nama`, `divisi`, `role`, `terdaftar`, `password_hash`
   - `AuditLog`: `waktu`, `actor_email`, `aksi`, `target`, `detail`

### 2. Pasang kode Apps Script

1. Di spreadsheet tersebut, buka menu **Extensions → Apps Script**.
2. Hapus isi file `Code.gs` bawaan, lalu tempel seluruh isi `Code.gs` dari repositori ini.
3. Tambahkan file HTML baru bernama persis `Index`, lalu tempel seluruh isi `Index.html` dari repositori ini.
4. Simpan proyek (ikon disket atau `Ctrl+S`).

### 3. Buat kredensial login Google (OAuth)

1. Buka [Google Cloud Console](https://console.cloud.google.com), buat proyek baru.
2. Buka **APIs & Services → OAuth consent screen**, isi nama aplikasi dan email instansi.
3. Buka **APIs & Services → Credentials → Create Credentials → OAuth client ID**, pilih tipe **Web application**.
4. Salin **Client ID** dan **Client Secret** yang dihasilkan. Client Secret bersifat rahasia: jangan ditulis di kode, jangan dibagikan.

### 4. Isi konfigurasi di Script Properties

Di editor Apps Script, buka **Project Settings → Script Properties → Add script property**, lalu tambahkan:

| Property | Isi |
|---|---|
| `GOOGLE_CLIENT_ID` | Client ID dari langkah 3 |
| `GOOGLE_CLIENT_SECRET` | Client Secret dari langkah 3 |
| `ALLOWED_SUFFIX` | Domain email yang diizinkan, contoh `@gca.go.id` |
| `DEV_EMAILS` | Email admin/pengembang yang dikecualikan, dipisah koma |
| `VALID_DIVISI` | Daftar divisi, contoh `Deputi 1,Deputi 2,Deputi 3,Deputi 4,Sekretariat` |
| `WEB_APP_EXEC_URL` | URL web app hasil deploy pada langkah 5 (diisi setelah deploy pertama) |

Konfigurasi instansi hanya disimpan di Script Properties, tidak pernah ditulis di dalam kode.

### 5. Deploy sebagai web app

1. Di editor Apps Script, klik **Deploy → New deployment**.
2. Pilih tipe **Web app**.
3. Atur **Execute as: Me** dan **Who has access: Anyone** (pembatasan domain tetap dijaga server lewat `ALLOWED_SUFFIX`).
4. Klik **Deploy**, setujui izin akses yang diminta Google.
5. Salin URL web app yang berakhiran `/exec`, lalu isi ke Script Property `WEB_APP_EXEC_URL`. URL inilah alamat aplikasi untuk pegawai.
6. Setiap kali kode diubah, buat deployment versi baru lewat **Deploy → Manage deployments → Edit → New version** agar perubahan tampil di URL yang sama.

### 6. Pemakaian pertama

1. Buka URL web app, login dengan akun Google berdomain instansi. Akun baru otomatis terdaftar sebagai pegawai.
2. Admin mengisi data master aset pada sheet `Barang` dan unitnya pada sheet `Unit`, atau lewat antarmuka admin di aplikasi.
3. Cetak label barcode dari aplikasi dan tempel pada setiap unit aset.
4. Pegawai meminjam dengan memindai barcode atau memilih aset dari katalog; pengembalian dicatat dari aplikasi yang sama.

## Keamanan

- Verifikasi token Google dilakukan di server untuk mencegah pemalsuan email domain instansi dari sisi client.
- Client Secret hanya berada di Script Properties.
- Repositori ini hanya berisi kode sumber; data aset dan pengguna asli tidak disertakan.

## Struktur Repositori

```
Code.gs      # backend Apps Script: autentikasi, data, transaksi
Index.html   # frontend web app satu halaman
README.md    # dokumentasi ini
```

## Catatan Portfolio

Proyek ini dikembangkan selama magang/PKL di Sekretariat Badan Komunikasi Pemerintah RI sebagai solusi digitalisasi pencatatan peminjaman aset IT yang sebelumnya manual.
