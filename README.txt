REKAP RUANG & SESI — UT BANDUNG
1. Ekstrak ZIP. Buka index.html di browser atau unggah seluruh folder ke server statis/GitHub Pages.
2. Pastikan internet tersedia untuk memuat SheetJS dari CDN. Tidak diperlukan Firebase, PHP, database atau instalasi.
3. Pilih file Excel hasil ekspor. Header wajib: jenis_ujian, ruang, tgl_ujian, kode_sesi. Posisi kolom bebas; aplikasi memakai sheet pertama yang memiliki semua header.
4. Pilih tanggal atau Semua tanggal. Jenis ujian 2 dihitung per baris, bukan NIM unik. Sesi 1–5 selalu ada, sesi tambahan dan ruang mengikuti data.
5. Unduh Excel: jika semua tanggal dipilih, workbook berisi rekap gabungan dan sheet masing-masing tanggal. Jika tanggal tertentu dipilih, hanya rekap tanggal itu.
6. Data hanya diproses dalam memori browser, tidak disimpan permanen. Refresh menghapus data. Jangan unggah file peserta ke repository publik.
