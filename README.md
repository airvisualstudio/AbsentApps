# Rekap Kehadiran — Excel Add-in

Excel task pane add-in untuk membuat daftar kehadiran, mengubah status peserta, menyimpan rekap sebagai tabel ke workbook aktif, atau mengunduh CSV.

## Prasyarat

- Node.js versi Active LTS.
- Akun Microsoft 365 yang dapat menggunakan Excel untuk web atau Excel desktop.
- Workbook Excel untuk pengujian di Excel untuk web sebaiknya disimpan di OneDrive atau SharePoint.

## Menjalankan dan menguji add-in

1. Buka terminal di folder proyek dan jalankan `npm install`.
2. Jalankan `npm start`. Yeoman/Office Add-in tooling akan menjalankan server HTTPS lokal dan memulai sideload ke Excel desktop. Setujui pemasangan sertifikat localhost jika diminta.
3. Jika ingin menguji di Excel untuk web, buat atau buka workbook di OneDrive/SharePoint, lalu jalankan:

   ```powershell
   npm run start -- web --document "URL_WORKBOOK_EXCEL"
   ```

4. Di Excel, buka **Home > Buka Rekap Kehadiran** untuk menampilkan task pane.
5. Isi kegiatan dan nama peserta, ubah status, lalu pilih **Simpan ke Excel** atau **Unduh CSV**.
6. Untuk menghentikan sesi sideload, jalankan `npm run stop`.

Alternatif sideload manual: di Excel pilih **Insert > Add-ins > My Add-ins > Upload My Add-in**, lalu pilih `manifest.xml`. Organisasi dapat membatasi sideload; jika opsi ini tidak tersedia, minta administrator Microsoft 365 mengaktifkan atau mendistribusikan add-in pengembangan.

## Yeoman dan jenis manifest

Scaffold proyek ini dibuat menggunakan Yeoman Office Add-in Generator dengan pilihan:

- Project: Excel task pane.
- Bahasa: TypeScript.
- Manifest: XML add-in-only.

Untuk membuat scaffold baru, instal generator dan jalankan dari folder baru:

```powershell
npm install -g yo generator-office
yo office taskpane "Rekap Kehadiran" excel xml --ts
```

Jangan jalankan perintah generator tersebut di folder proyek ini karena akan membuat scaffold lain di atas berkas yang sudah ada.

## Pengembangan

```powershell
npm run build:dev
npm run typecheck
npm run lint
npm run validate
```

- `src/taskpane/taskpane.html` dan `src/taskpane/taskpane.css` — tampilan task pane.
- `src/taskpane/taskpane.ts` — antarmuka, daftar peserta, dan ekspor CSV.
- `src/taskpane/excel.ts` — penulisan rekap ke workbook melalui Excel JavaScript API.
- `manifest.xml` — manifest Excel Add-in add-in-only.
- `webpack.config.js` — bundling, server HTTPS pengembangan, dan alamat produksi.
- `appPackage/manifest.json` serta `appPackage/attendance.html` — tab personal Teams/Microsoft 365 yang terpisah dari add-in Excel.

Sebelum distribusi produksi, host hasil build pada HTTPS publik dan ganti alamat `https://example.com/` di `webpack.config.js` dengan alamat hosting Anda. Validasi dan uji add-in pada platform Excel yang akan digunakan.

## Pemecahan masalah

- **Sertifikat localhost tidak dipercaya:** jalankan `npx office-addin-dev-certs install`, lalu ulangi `npm start`. Sertifikat pengembangan hanya untuk localhost.
- **Port 3000 sudah digunakan:** hentikan server lain yang memakai port tersebut, lalu jalankan ulang.
- **Add-in tidak muncul di Excel untuk web:** pastikan URL workbook dapat diakses akun yang sama, server masih berjalan, dan organisasi mengizinkan sideload. Coba unggah `manifest.xml` secara manual.
- **TypeScript atau bundling gagal:** jalankan kembali `npm install`, lalu `npm run typecheck` dan `npm run build:dev`.
