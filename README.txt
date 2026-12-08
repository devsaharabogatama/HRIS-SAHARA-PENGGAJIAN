PAYROLL WEBAPP — PROJECT BARU

1. Buat standalone project di script.google.com. Jangan pakai project absensi lama.
2. Buat file Code.gs, Config.gs, Payroll.gs, Calculation.gs, Export.gs; salin isi masing-masing.
3. Buat HTML Index, Style, Script; salin isi file HTML masing-masing.
4. Project Settings > Show appsscript.json manifest file. Salin manifest. Aktifkan Google Drive API pada Google Cloud project terkait bila export mengembalikan SERVICE_DISABLED.
5. Akun deploy harus punya akses ke tiga spreadsheet sumber pada Config.gs. Deploy > New deployment > Web app > Execute as Me. Untuk pengujian gunakan Only myself (default manifest). Tidak ada login internal. Jangan pilih akses anonim untuk data gaji asli; jika menguji akses terbuka, gunakan sumber dummy. 
6. Buka URL deployment, Load Data, cek warnings, edit nominal manual, Export Excel. Hasil 3 tab LOG, ADMIN, PRODUKSI + total per tab. Export semua row, bukan filter. Input tidak disimpan.

MAPPING / CATATAN
- ID sumber dan kolom mengikuti template mapping revisi. Tiga header tanpa sumber dikeluarkan. PPH 21 dan Payment nol, Uang Makan Lembur masih manual.
- REKAP ABSEN: nama B, clock E/F, kehadiran G. Kolom ID belum disebutkan; auto-deteksi header Employee ID/NIK dan variasi yang ada di Payroll.gs. Jika nama header lain, isi PAYROLL.attendance.idColumn dengan huruf kolom yang benar. Security fallback nama hanya jika ID absensi kosong/tidak tersedia dan nama master unik. Transport/makan tetap berdasarkan nama sesuai mapping.
- Semua sheet sumber diasumsikan sudah berisi periode yang benar; tidak ada filter tanggal tambahan. Overtime diasumsikan approved. Potongan dinormalisasi negatif. THP dibulatkan per karyawan; total THP menjumlah hasil yang sudah dibulatkan.
- Data sumber harus berupa angka asli untuk nominal; bukan teks Rp. Clock dapat berupa waktu Sheets atau HH:mm[:ss]. Data jam tidak valid memblokir load agar tidak salah hitung. Tidak ada pengurangan istirahat. Tidak ada overtime reguler Security.
- Export membuat spreadsheet sementara di Drive akun eksekutor, ekspor XLSX menggunakan Drive API dan memindahkannya ke trash. Tidak mengubah spreadsheet sumber. Tidak menyimpan input manual secara permanen; file sementara di trash dapat tetap ada sampai dihapus permanen. Drive API export memiliki batas 10 MB.
- Belum diuji pada Apps Script live atau spreadsheet sumber asli. Jalankan uji dengan data dummy dan cocokkan nominal dengan payroll manual sebelum produksi.
