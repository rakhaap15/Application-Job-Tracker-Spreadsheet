# Job Application Tracker

Google Apps Script untuk melacak lamaran kerja dari Gmail ke Google Sheets. Script mencari email terkirim yang cocok dengan kata kunci lamaran, mencatatnya di spreadsheet, memeriksa balasan, dan menyiapkan draft email tindak lanjut.

## Fitur

- Membuat spreadsheet tracker dengan menu **Job Tracker**
- Mengimpor email lamaran lama secara bertahap
- Menyinkronkan lamaran dari email terkirim 30 hari terakhir
- Memeriksa balasan pada thread lamaran
- Membuat draft follow-up pertama dan kedua
- Mendukung persetujuan manual sebelum draft dikirim
- Menjalankan automasi harian pada hari kerja, sekitar pukul 09.15 WIB

> Script dapat mengirim email jika draft sudah berstatus `Approved` dan automasi aktif. Periksa draft dan data tracker sebelum mengaktifkan automasi.

## Kolom spreadsheet

Tracker utama menggunakan kolom:

- Applied Date
- Company
- Position
- Recipient Email
- Email Subject
- Status
- Follow-up 1 Due
- Follow-up 1 Draft ID
- Follow-up 2 Due
- Follow-up 2 Draft ID
- Reply Date
- Gmail Thread ID
- Notes

Fungsi `upgradeApprovalColumns()` menambahkan kolom persetujuan dan tanggal pengiriman.

## Persyaratan

- Akun Google dengan Gmail dan Google Sheets
- Google Apps Script dengan akses ke Gmail dan spreadsheet
- Zona waktu spreadsheet/script disetel sesuai kebutuhan; konfigurasi awal menggunakan `Asia/Jakarta`

## Instalasi

1. Buat Google Spreadsheet baru.
2. Buka **Extensions → Apps Script**.
3. Salin isi `apps-script/Code.gs` ke editor.
4. Simpan proyek, lalu muat ulang spreadsheet.
5. Dari menu **Job Tracker**, pilih **Setup Tracker**.
6. Pilih **Import Historical Applications** berulang kali sampai proses impor selesai.
7. Jalankan `upgradeApprovalColumns()` sekali dari editor Apps Script untuk menambahkan kolom persetujuan.
8. Tinjau data hasil impor dan draft yang dibuat sebelum mengaktifkan automasi.

## Penggunaan

- **Sync Recent Applications**: mencari email terkirim dalam 30 hari terakhir.
- **Check Replies & Create Drafts**: memeriksa balasan dan membuat draft follow-up yang sudah jatuh tempo.
- **Enable Daily Automation**: mengaktifkan pemeriksaan otomatis pada hari kerja.
- **Disable Daily Automation**: menonaktifkan trigger automasi.

Persetujuan follow-up dilakukan dengan mengisi kolom approval menjadi `Approved`. Nilai yang didukung adalah `Pending`, `Approved`, dan `Rejected`.

## Catatan penting

- `Setup Tracker` menjalankan `sh.clear()`. Jangan jalankan ulang pada spreadsheet yang berisi data yang ingin dipertahankan.
- Fungsi `sendApprovedDrafts()` mengirim draft yang telah disetujui ketika automasi berjalan. Jika tidak ingin pengiriman otomatis, hapus pemanggilan `sendApprovedDrafts()` dari `dailyAutomation()`.
- Hasil tebakan nama perusahaan dan posisi perlu diperiksa secara manual.
- Script meminta izin Google untuk membaca email dan mengelola draft. Tinjau izin sebelum menyetujuinya.
- Nama dan isi email follow-up pada script perlu disesuaikan dengan identitas pengguna.

## Lisensi

MIT. Lihat file `LICENSE`.
