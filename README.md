# Sistem Peminjaman Arsip Digital

Sistem sederhana untuk mencatat peminjaman arsip memakai **Google Sheets, Google Form, dan Google Apps Script**.
Pengajuan peminjaman dicatat otomatis, status arsip diperbarui, dan keterlambatan diingatkan lewat email,
sehingga pencatatan tidak perlu dilakukan manual satu per satu.

> Proyek portofolio. Semua data di dalamnya fiktif dan dibuat untuk demo.

## Latar belakang
Peminjaman arsip yang dicatat manual rawan masalah: arsip yang sama bisa dipinjam dua orang,
status tidak selalu diperbarui, dan keterlambatan baru ketahuan belakangan.
Proyek ini mencoba menyelesaikan tiga hal itu dengan alat yang sudah umum dipakai di kantor (Google Workspace),
tanpa server atau aplikasi tambahan.

## Fitur
- **Form peminjaman:** peminjam memilih arsip dari daftar dan mengisi nama, unit, email, dan batas pengembalian.
- **Pilihan arsip selalu mutakhir:** hanya arsip berstatus *Tersedia* yang muncul di form.
- **Validasi ketersediaan:** pengajuan untuk arsip yang tidak tersedia ditolak dan dicatat. Pemrosesan memakai lock
  agar dua pengajuan bersamaan tidak meminjam arsip yang sama.
- **Pencatatan otomatis:** setiap pengajuan masuk ke sheet *Peminjaman* dan status arsip berubah menjadi *Dipinjam*.
- **Email konfirmasi** ke peminjam (dan email penolakan bila arsip tidak tersedia).
- **Menu khusus di Sheets** (menu *Arsip*): tandai dikembalikan, perbarui pilihan form, kirim pengingat, buat rekap.
- **Pengingat keterlambatan:** trigger harian jam 08.00 mengirim email ke peminjam yang melewati batas,
  serta ringkasan ke admin.
- **Rekap otomatis:** jumlah arsip per status dan jumlah peminjaman per unit.

## Alur kerja
```
Peminjam isi Google Form
        |
        v
onFormSubmit (Apps Script)
  - cek arsip tersedia? (dengan lock)
  - tidak  -> catat "Ditolak" + email penolakan
  - ya     -> catat di sheet Peminjaman
              ubah status arsip jadi "Dipinjam"
              perbarui pilihan form
              kirim email konfirmasi
        |
        v
Admin: menu Arsip > Tandai dikembalikan
  -> status arsip kembali "Tersedia"

Setiap hari 08.00: cek peminjaman melewati batas -> email pengingat
```

## Struktur data
**Sheet `Daftar Arsip`:** Kode Arsip, Judul / Uraian, Kategori, Tahun, Lokasi Box, Status.

**Sheet `Peminjaman`:** ID, Waktu Pengajuan, Kode Arsip, Judul, Nama Peminjam, Unit, Email,
Batas Kembali, Tanggal Kembali, Status (*Dipinjam / Dikembalikan / Ditolak*).

## Teknologi
- Google Sheets (penyimpanan data)
- Google Form (antarmuka pengajuan)
- Google Apps Script / JavaScript (otomasi: trigger form, validasi, email, menu, rekap)

## Isi repositori
```
.
├── Code.gs            # seluruh logika Apps Script
├── README.md          # dokumen ini
├── README_Setup.md    # panduan setup rinci dan cara uji
└── docs/              # screenshot dan demo
```

## Cara menjalankan
1. Buat Google Spreadsheet baru, buka **Extensions > Apps Script**.
2. Tempel isi `Code.gs`, simpan.
3. Jalankan fungsi `setup()` satu kali dan beri izin akses yang diminta.
4. Setup membuat sheet, 15 data arsip contoh, Google Form, dan trigger. Link form muncul di dialog.
5. Muat ulang spreadsheet agar menu **Arsip** muncul.

Panduan lengkap, cara menguji, dan penanganan error ada di [`README_Setup.md`](README_Setup.md).

## Demo
Coba langsung: [Form peminjaman](https://docs.google.com/forms/d/e/1FAIpQLScss87h8RYHHtB9Hp7lmUF0NWRI8a9YOs7jknHTgF5zYkCFeQ/viewform) · [Spreadsheet (lihat saja)](https://docs.google.com/spreadsheets/d/1o3onxudL8xY3QUZwrAMbF4TKXrjCMNzpN1xsVSUrrD0/edit?usp=sharing)

<!-- Ganti dengan screenshot dan GIF milikmu setelah sistem berjalan -->
| Form peminjaman | Sheet Peminjaman |
|---|---|
| ![Form](docs/form.png) | ![Peminjaman](docs/peminjaman.png) |

| Daftar Arsip (status berubah jadi Dipinjam) |
|---|
| ![Daftar Arsip](docs/daftar-arsip.png) |

<!-- Tambahkan docs/email.png (email konfirmasi) dan docs/rekap.png setelah kamu ambil sendiri -->
![Demo](docs/demo.gif)

## Keterbatasan dan rencana pengembangan
- Pengembalian masih dicatat admin lewat menu, belum lewat form terpisah.
- Satu arsip hanya bisa dipinjam satu orang pada satu waktu (belum ada antrean).
- Belum ada perpanjangan peminjaman.
- Rencana: form pengembalian untuk peminjam, notifikasi H-1 sebelum jatuh tempo, dan dashboard rekap yang lebih lengkap.

## Catatan pembelajaran
Proyek ini saya buat untuk mempelajari Google Apps Script dan mengotomatiskan alur kerja pengarsipan.
<!-- Tambahkan 2-3 kalimat milikmu sendiri: kendala terbesar apa, bagaimana kamu memperbaikinya, apa yang kamu ubah dari kerangka awal. -->

## Penulis
Cindy Revalia, Mahasiswa Rekayasa Perangkat Lunak, Departemen Teknik Informatika, ITS.
