# Rekap Kehadiran

Microsoft 365 personal tab sederhana untuk membuat daftar kehadiran dan mengunduhnya sebagai CSV.

## Menggunakan aplikasi

1. Buka `appPackage/attendance.html` di browser, atau host halaman tersebut di alamat HTTPS.
2. Isi nama kegiatan dan tanggal, lalu masukkan nama peserta satu per baris.
3. Pilih status setiap peserta: Hadir, Izin, atau Alpa. Status awal adalah Belum ditandai.
4. Pilih **Unduh CSV** untuk menyimpan rekap yang dapat dibuka di Excel.

Data hanya disimpan sementara di halaman browser dan tidak dikirim ke server.

## Menjalankan sebagai tab Microsoft 365

Manifest saat ini menunjuk ke `https://localhost:53000/attendance.html`. Repository ini belum menyertakan hosting web. Agar tab dapat dibuka di Teams atau Microsoft 365, host `appPackage/attendance.html` pada URL HTTPS yang dapat diakses pengguna, lalu ganti `contentUrl`, `websiteUrl`, dan `validDomains` di `appPackage/manifest.json` sesuai alamat tersebut sebelum membuat paket aplikasi.

Paket aplikasi tetap dibuat melalui alur Microsoft 365 Agents Toolkit yang ada di `m365agents.yml`.

## File utama

- `appPackage/attendance.html` — antarmuka dan logika generator kehadiran.
- `appPackage/manifest.json` — metadata dan tab personal aplikasi Teams.
- `m365agents.yml` — alur provisioning dan publikasi Microsoft 365 Agents Toolkit.
