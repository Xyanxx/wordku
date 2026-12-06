WORDKU V4.1 — DOCX OFFLINE

ISI VERSI INI
- Mempertahankan editor dan modul DOCX yang sudah ada.
- Tidak memakai CDN atau library eksternal saat runtime.
- DOCX dibaca/ditulis secara lokal melalui zip.js, docx-read.js, dan docx-write.js.
- Dokumen kerja otomatis disimpan di IndexedDB browser/perangkat.
- Service Worker menyimpan shell aplikasi untuk dibuka kembali tanpa internet.
- Status koneksi ditampilkan di bagian bawah aplikasi.
- Cache versi baru dipasang secara atomik; cache lama Wordku dibersihkan saat aktivasi.

CARA MEMASANG DI GITHUB
1. Buat atau buka repository GitHub milikmu.
2. Unggah semua isi folder ini ke root repository (index.html harus berada di root).
3. Buka Settings → Pages.
4. Pada Build and deployment, pilih Deploy from a branch.
5. Pilih branch main dan folder /(root), lalu Save.
6. Buka URL GitHub Pages saat masih online dan tunggu sampai aplikasi selesai dimuat.
7. Buka ulang sekali. Setelah Service Worker aktif dan cache terisi, aplikasi dapat dibuka tanpa internet.
8. Di Android Chrome, pilih menu ⋮ → Tambahkan ke layar utama / Install app.

PENTING TENTANG OFFLINE
- GitHub Pages membutuhkan internet untuk kunjungan pertama dan pembaruan kode.
- Setelah shell aplikasi berhasil di-cache, editor dan modul DOCX dapat dijalankan offline.
- Jangan hapus data situs/browser jika ingin mempertahankan dokumen IndexedDB.
- Ekspor DOCX secara berkala sebagai cadangan ke folder Download.
- File yang disimpan dalam IndexedDB berada di profil browser/perangkat itu, bukan otomatis menjadi file DOCX di folder Download.
- Untuk membuka file DOCX dari perangkat, gunakan tombol Buka DOCX dan pilih file dari penyimpanan HP.
- Service Worker hanya bekerja pada HTTPS/localhost, bukan saat index.html dibuka langsung dari file manager.

BATASAN FITUR DOCX
Mesin baca/tulis DOCX yang ada memiliki batasan format tertentu. Persamaan OMML, komentar, endnote,
SmartArt, chart, EMF/WMF, TOC dinamis, beberapa variasi header/footer, dan posisi objek mengambang
kompleks belum sepenuhnya dipertahankan. Tampilan halaman di editor juga dapat berbeda dari Word,
karena pagination akhir tetap diproses oleh Microsoft Word/LibreOffice.

PENYIMPANAN
Dokumen kerja aktif otomatis disimpan di IndexedDB. Browser dapat menghapus data situs ketika
pengguna membersihkan penyimpanan. Gunakan Ekspor → Word (.docx) untuk membuat salinan file.

SUPABASE
Tidak digunakan. Untuk kebutuhan offline dan penyimpanan lokal satu perangkat, Supabase tidak diperlukan.
