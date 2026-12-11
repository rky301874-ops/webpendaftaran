METRONICS - SISTEM PENDAFTARAN + BANK NILAI
=================================================

FITUR
- Login administrator dengan password hash.
- Dashboard animatif, kartu statistik, pencarian, filter status.
- Form Kelas Prakerin dan Kelas Khusus Pelatihan/Kursus.
- Pilihan kelas khusus: Reguler, Privat, Jaminan Kerja, Wirausaha,
  Program Bantuan Pemerintah (dropdown).
- Pasfoto JPG/JPEG/PNG/WEBP, validasi isi gambar, maksimum 5 MB; disimpan privat di instance/uploads dan hanya disajikan setelah login.
- Simpan, edit, hapus, ubah status, tambah keterangan laporan.
- Formulir pendaftaran siap cetak A4 satu halaman portrait, dengan pasfoto, seluruh kolom data, status, keterangan, tanggal cetak, dan tanda tangan.
- Impor/ekspor Excel (.xlsx) data pendaftaran.
- Bank Nilai: kumpulan nilai peserta dan ekspor Excel.
- Proteksi CSRF, session cookie HttpOnly/SameSite, password hash,
  query parameterized, validasi unggahan, header keamanan.
- Default server hanya localhost (127.0.0.1), tidak terbuka ke internet.

CARA MENJALANKAN DI WINDOWS + XAMPP
1. Ekstrak ZIP ke folder, misalnya C:\Metronics.
2. Buka XAMPP Control Panel, klik Start pada MySQL.
   Apache tidak wajib karena aplikasi berjalan dengan Flask.
3. Buka file .env.example, salin menjadi .env.
4. Edit .env:
   - APP_SECRET_KEY: isi string acak panjang minimal 32 karakter.
   - DB_USER / DB_PASSWORD: sesuaikan dengan akun MySQL XAMPP.
   - ADMIN_USERNAME: username admin awal.
   - ADMIN_PASSWORD: password awal minimal 12 karakter.
5. Simpan .env.
6. Klik dua kali JALANKAN_METRONICS.bat.
7. Buka browser: http://127.0.0.1:5000
8. Login menggunakan ADMIN_USERNAME dan ADMIN_PASSWORD di .env.

CATATAN KEAMANAN
- Ubah APP_SECRET_KEY dan ADMIN_PASSWORD sebelum penggunaan.
- Jangan unggah file .env ke GitHub. .gitignore sudah mengecualikannya.
- Jangan membuka port aplikasi ke internet. Untuk server lokal, pertahankan
  FLASK_HOST=127.0.0.1.
- Jika ingin diakses dari komputer lain dalam LAN, ubah FLASK_HOST=0.0.0.0,
  atur firewall hanya untuk jaringan privat, dan gunakan password kuat.
  Jangan port-forward router / expose ke internet.
- Untuk penggunaan multi-admin/produksi, pasang HTTPS, backup database,
  dan buat akun MySQL khusus dengan hak akses terbatas.

CATATAN EXCEL
- Ekspor Pendaftaran menghasilkan file .xlsx dengan sheet Pendaftaran.
- Impor dirancang untuk membaca format ekspor aplikasi ini (kolom Data Lengkap JSON).
- Foto tidak ikut diekspor/impor dalam workbook; pasfoto tetap dikelola sebagai file.
- Bank Nilai dapat diekspor ke workbook terpisah.

DATABASE
- Nama database default: metronics_pendaftaran_v2 (database baru agar tidak bentrok dengan versi aplikasi lama).
- Database dan tabel dibuat otomatis saat aplikasi pertama dijalankan.
- Tabel utama: registrations, bank_nilai, admin_users, activity_logs.
- Bank Nilai adalah kumpulan rekaman nilai peserta, kompetensi, predikat,
  tanggal, dan keterangan.

GITHUB
- Boleh simpan source code di repository GitHub PRIVATE.
- Jangan commit .env, data database, atau foto peserta.
- Data pribadi dan pasfoto sebaiknya hanya tersimpan di server lokal.

PERBAIKAN CETAK A4
- Tata letak cetak dirapikan dalam satu halaman A4 portrait.
- Pasfoto ditempatkan di kanan atas.
- Seluruh kolom data tetap ditampilkan dalam dua kolom.
- Status, keterangan, tanggal cetak, dan area tanda tangan tetap tersedia.
- Saat mencetak, pilih kertas A4, orientasi Portrait, skala 100%, dan nonaktifkan Headers and footers.
- Hasil dapat sedikit berbeda antar-browser/printer. Periksa Print Preview sebelum mencetak.
