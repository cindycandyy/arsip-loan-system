# Panduan Setup dan Uji

## Setup
1. Buat Google Spreadsheet kosong.
2. **Extensions > Apps Script**, hapus isi default, tempel isi `Code.gs`, simpan.
3. Pilih fungsi `setup`, klik **Run**. Setujui izin (Sheets, Forms, Gmail/MailApp, trigger).
   Jika muncul "Google hasn't verified this app": **Advanced > Go to project (unsafe)**. Aman, ini script milikmu sendiri.
4. Link Google Form tercatat di **Execution log** (panel bawah editor Apps Script, baris `Form URL: ...`). Salin dan simpan link itu. Di spreadsheet hanya muncul notifikasi singkat "Inisialisasi selesai".
5. Muat ulang spreadsheet, menu **Arsip** muncul.

`setup()` aman dijalankan ulang: sheet, form (via `FORM_ID` di Script Properties), dan trigger tidak diduplikasi.

## Cara uji
| Skenario | Langkah | Hasil yang diharapkan |
|---|---|---|
| Pinjam normal | Isi form dengan arsip tersedia dan email sendiri | Baris baru di *Peminjaman* berstatus Dipinjam, status arsip jadi Dipinjam, arsip hilang dari dropdown form, email konfirmasi masuk |
| Pinjam bentrok | Kirim form dua kali cepat untuk arsip sama (atau ubah status arsip jadi Dipinjam lalu kirim dari tab form lama) | Pengajuan kedua berstatus Ditolak, email penolakan terkirim |
| Pengembalian | Menu **Arsip > Tandai dikembalikan**, masukkan kode arsip | Status jadi Dikembalikan, tanggal kembali terisi, arsip muncul lagi di form |
| Keterlambatan | Ubah *Batas Kembali* suatu peminjaman aktif ke tanggal lampau, jalankan **Arsip > Kirim pengingat sekarang** | Email pengingat ke peminjam, ringkasan ke admin |
| Rekap | **Arsip > Buat rekap** | Sheet *Rekap* berisi jumlah per status dan per unit |
| Label box | **Arsip > Buat label box** | Sheet *Label Box* berisi satu label per box (15 arsip contoh = 3 label), siap cetak |

## Penanganan error
- **`Cannot read properties of undefined (reading 'response')`:** `onFormSubmit` dijalankan manual dari editor. Fungsi ini hanya jalan lewat kiriman form.
- **Form tidak memicu apa pun:** buka **Triggers** (ikon jam), pastikan ada trigger `onFormSubmit` bertipe *From form*. Jalankan `setup()` ulang bila hilang.
- **Dropdown form tidak berubah:** jalankan **Arsip > Perbarui pilihan form**.
- **Email tidak terkirim:** cek **Executions** untuk log error. Kuota MailApp akun gratis sekitar 100 email/hari.
- **Jam pengingat meleset:** atur zona waktu di **Project Settings** (mis. `Asia/Jakarta`).
- **Ingin mulai dari nol:** hapus sheet, form, dan properti `FORM_ID` (Project Settings > Script Properties), lalu jalankan `setup()`.
