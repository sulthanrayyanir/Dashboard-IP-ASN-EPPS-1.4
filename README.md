# Dashboard IP ASN Kemenkes — Skoring Tes EPPS 1.4

Dashboard Streamlit dengan menu **Dashboard IP ASN**, **Report Editor**, dan **Skoring Tes EPPS**. Jalankan secara lokal pada komputer operator. Paket ini tidak memerlukan akun atau layanan daring tambahan.

## Menjalankan dashboard

Di Windows, ekstrak seluruh paket dan klik dua kali **Jalankan Dashboard IP ASN.bat**. Gunakan Python 3.11–3.14 64-bit dan sambungkan internet pada pemasangan awal. Akses lokal ada di http://127.0.0.1:8501. Panduan operator ada di README_KIRIM.txt.

Untuk pemasangan manual, gunakan lingkungan Python baru dan jalankan perintah berikut dari folder proyek.

    python -m pip install -r requirements.txt
    python -m streamlit run app.py --server.address 127.0.0.1 --browser.gatherUsageStats false

## Menu Skoring Tes EPPS

1. Pilih acuan di panel kiri. Pilihan awal **225 nomor unik**. Pilihan terakhir tersimpan di perangkat. Saat diganti, tampilan dan unduhan berikutnya dihitung dengan acuan aktif. Berkas yang sudah diunduh tidak berubah.
2. Unggah Excel hasil Google Forms dan pilih lembar respons. Pada berkas contoh lama gunakan **Form Responses 1**. Jika suatu soal muncul dua kali, bandingkan judul dan periksa sumber sebelum memilih satu kolom. Tidak ada pilihan otomatis untuk kasus ini.
3. Periksa pratinjau, kemudian pilih **Impor data**. Salinan yang identik pada sumber yang sama dilewati. Kolom CONTOH, Unit Kerja dan baris penomoran 1–225 diabaikan. Nomor soal boleh berpindah kolom.
4. Di bagian **Skoring per peserta**, pilih nama dan waktu tes melalui **Pilih peserta**. Baris pertama tampil saat menu dibuka. Periksa identitas sebelum memilih **Laki-laki** atau **Perempuan**. Jika formulir sudah berisi jenis kelamin, pilihan tersebut tampil otomatis dan dapat dikoreksi untuk tes itu. Skor dan Excel diperbarui langsung. Koreksi tersimpan secara lokal tanpa mengedit berkas asli. Bila identitas lengkap berubah, daftar akan kembali mengikuti aturan tes terbaru. Nama dan Timestamp diperlukan. Tanggal lahir dan pendidikan yang belum ada dibiarkan kosong. Aplikasi tidak menyimpulkan jenis kelamin dari nama.
5. Jika jawaban belum lengkap, periksa peringatan dan nomor soal, perbaiki sumber lalu impor ulang. Untuk konflik pada identitas dan waktu yang sama, pilih versi setelah memeriksa perbedaan. Sistem tidak mengganti tes terbaru dengan tes lama.
6. Pilih **Ekspor Excel**. Satu unduhan memuat satu lembar Poltek dengan nilai hasil, tanpa rumus eksternal dan tanpa data peserta lain. Acuan yang digunakan tertera di baris 24.

## Format dan riwayat

Format baru menggunakan Timestamp, Nama Lengkap, Tanggal Lahir, Jenis Kelamin, Pendidikan Terakhir, dan Soal 1 sampai Soal 225. Jawaban harus 1 atau 2. Gunakan sel tanggal Excel asli atau format hari/bulan/tahun dan jam, menit, detik. Teks dengan garis miring dibaca dengan hari di depan jika ambigu. Format Excel lama .xls didukung dengan xlrd.

Satu identitas lengkap memerlukan kecocokan keempat kolom identitas. Perbedaan kapital dan spasi berlebih diabaikan. Urutan waktu memakai Timestamp. Untuk respons yang identitasnya belum lengkap, sistem menggunakan berkas, lembar, baris, nama, waktu serta identitas yang tersedia. Hindari memindahkan baris atau mengganti nama sumber lama saat memperbaiki jawaban. Perubahan tersebut dapat menciptakan entri terpisah.

Riwayat tersimpan lintas sesi di ~/.dashboard_ip_asn/epps.sqlite3 dan dapat dialihkan lewat variabel lingkungan EPPS_DATA_DIR. Gunakan perangkat pribadi Ibu. Pengguna lain pada akun komputer yang sama dapat membuka data. Jangan menjalankan aplikasi ini sebagai situs publik. Salin basis data saat aplikasi ditutup untuk mencadangkan riwayat. Menu Penyimpanan dan acuan menyediakan penghapusan seluruh riwayat EPPS lokal dengan konfirmasi.

## Catatan implementasi

Basis kode kerja adalah ZIP Dashboard-IP-ASN yang menyertakan Report Editor. Navigasi berada di app.py. report_editor.py dipertahankan utuh. Folder epps berisi pembaca, penyimpanan SQLite, antarmuka, aturan numerik Poltek, dan templat tampilan yang sudah dibersihkan. Jangan mengganti lembar.xlsx dengan workbook yang memuat identitas peserta asli.

- **225 nomor unik** mengikuti nomor matriks lembar manual dan 19 lembar peserta.
- **Rumus PRPN asli** mengikuti 33 rujukan berbeda pada kolom jawaban V, X, Z, AB, AD baris 13–17 serta L19–L23 dan N19–N21. Terdapat 216 nomor unik. Semua 225 jawaban tetap diperiksa. Kedua acuan dapat memberikan hasil berbeda.
- Untuk kedua acuan, r dan c menghitung pilihan a dan b di luar diagonal. Sum adalah r + c. Konsistensi mengikuti 15 perbandingan baris 25. Kategori berdasarkan kolom AV hingga AY untuk setiap nilai Sum dan jenis kelamin. Simbol kategori dipertahankan. Aplikasi tidak memberi interpretasi atau rekomendasi psikologis.
- Pengujian kesesuaian memeriksa rumus acuan yang dihitung ulang di LibreOffice Calc. Hasil ini tidak menetapkan validitas psikometris norma. Pastikan acuan yang digunakan sesuai kebutuhan pemeriksa.

## Pengujian

    python -m unittest discover -s tests -v

Contoh fiktif tersedia pada tests/Contoh_Anonim.xlsx. Pembanding anonim untuk 56 kasus terdiri atas 14 pola jawaban × 2 acuan × 2 jenis kelamin. Pengujian membandingkan r, c, Sum, Inter dan Intra di 15 skala serta con. Pemeriksaan tambahan saat pengemasan mencakup 1.740 nilai kategori untuk rentang skor 0–28 dan pengujian antarmuka melalui Streamlit AppTest. Pengujian kode menggunakan Python 3.12, Streamlit 1.62, pandas 2.2, dan openpyxl 3.1. Berkas batch ditujukan untuk Windows.

## Distribusi

Paket kirim menyertakan kode, templat kosong, contoh anonim, dan skrip peluncur. Jangan menaruh berkas peserta di folder epps atau tests. Jangan unggah basis data, respons, atau hasil tes ke GitHub.
