# Social Pulse
Dashboard HTML/CSS/JavaScript dengan data.json dari sheet bersih.
## GitHub Pages
Buat repository, unggah index.html dan data.json ke root. Settings > Pages > Deploy from a branch > main / (root) > Save. Buka URL Pages yang ditampilkan.
## Lokal
Di folder ini jalankan `python -m http.server 8000`, lalu buka http://localhost:8000.
Jangan membuka index.html dengan file:// karena fetch JSON memerlukan server.
## Data
6.759 komentar dari sheet bersih. 1.731 komentar Facebook tidak memiliki tanggal; tetap dihitung dalam statistik tanpa filter tanggal. Tren bulanan memakai WIB dari timestamp UTC yang tersedia. Username tidak diekspor; pola nomor telepon, email dan @akun disamarkan secara otomatis, tetapi periksa teks komentar secara manual sebelum publikasi karena penyamaran otomatis tidak menjamin semua informasi pribadi terhapus. Jangan unggah file sumber Excel ke repo publik. Data label sentimen mengikuti dataset, bukan hasil klasifikasi baru.
