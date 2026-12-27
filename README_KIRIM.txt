DASHBOARD IP ASN KEMENKES
Panduan cepat Windows - EPPS versi 1.4

1. Klik kanan ZIP, pilih Extract All atau Ekstrak Semua. Simpan di folder
   yang bisa ditulis, misalnya Documents. Jangan jalankan dari dalam ZIP.
2. Gunakan Python 3.11 sampai 3.14 64-bit. Jika belum terpasang, unduh dari
   https://www.python.org/downloads/windows/ dan centang Add Python to PATH.
3. Klik dua kali "Jalankan Dashboard IP ASN.bat". Saat pertama kali dibuka,
   biarkan internet tersambung untuk memasang pustaka. Setelah itu dashboard
   dapat dibuka tanpa internet. Biarkan jendela perintah tetap terbuka.
4. Jika peramban belum terbuka, buka http://127.0.0.1:8501
   Menu pertama tetap Dashboard IP ASN. Report Editor tetap tersedia.
   Untuk membuat pintasan, gunakan "Buat Shortcut Desktop.bat".
5. Untuk mengakhiri, tekan Ctrl+C pada jendela perintah.

PEMBARUAN DARI VERSI LAMA

Tutup dashboard lama dengan Ctrl+C. Jalankan berkas BAT di folder baru.
Bila memakai akun Windows yang sama, riwayat lokal tetap terbaca. Tidak
perlu impor ulang jika data sudah ada. Periksa tulisan Versi 1.4 di menu
EPPS. Jika menggunakan pintasan, buat ulang dari folder ini.

SKORING TES EPPS

1. Pilih Skoring Tes EPPS di sebelah kiri. Pilih acuan 225 nomor unik
   (bawaan) atau Rumus PRPN asli. Pilihan terakhir tersimpan di komputer.
2. Buka Impor data Excel, unggah ekspor Google Forms, pilih satu lembar
   respons dan periksa pratinjau. Klik Impor data. Untuk contoh berkas
   lama, pilih lembar Form Responses 1. Jangan gunakan workbook kunci
   skoring sebagai berkas respons.
3. Pada Skoring per peserta, buka Pilih peserta dan periksa nama dan
   waktu tes. Di bagian Jenis kelamin, klik Laki-laki atau Perempuan.
   Pilihan tersimpan untuk tes itu saja. Jika sudah ada di formulir,
   nilainya terpilih otomatis dan dapat diperbaiki di dashboard.
   Tidak perlu mengklik baris tabel atau mengisi data peserta lain.
4. Periksa nama, waktu tes, acuan, norma dan hasil. Klik Ekspor Excel.
   Setiap unduhan hanya berisi satu lembar hasil peserta terpilih.
5. Jika tes belum lengkap, perbaiki jawaban di sumber, simpan dan impor
   lagi. Jika muncul konflik, periksa versi dan pilih jawaban yang benar.
   Jangan mengisi jawaban yang tidak diketahui.

Contoh fiktif di tests/Contoh_Anonim.xlsx dapat digunakan untuk latihan.
Simulasi Satu adalah contoh lengkap. Tes terbaru Simulasi Dua kosong
pada Soal 3. Lembar Respons lama untuk latihan pemilihan jenis kelamin.
Percobaan impor juga tersimpan. Jangan menghapus seluruh riwayat bila
sudah ada data peserta sebenarnya.

Riwayat disimpan di %USERPROFILE%\.dashboard_ip_asn\epps.sqlite3 pada
akun Windows yang menjalankan aplikasi. Salin berkas tersebut saat
dashboard sudah ditutup jika perlu cadangan. Simpan data peserta secara
pribadi. Jangan unggah folder riwayat atau hasil ekspor ke GitHub.
Paket kirim hanya menyertakan kode, templat kosong, dan contoh uji.
