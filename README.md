# Studio Pdf by Ardiggs

Alat konversi dokumen ke PDF yang menjaga isi, tata letak, font, tabel, dan posisi slide pada file Word, PowerPoint, dan Excel tetap sama seperti aslinya. Tampilannya otomatis menyesuaikan saat dibuka di Mac/Windows maupun di iOS/Android.

## Cara membuka di Mac / Windows (Lokal)

### Windows
1. Ekstrak seluruh isi folder ini ke komputer.
2. Klik dua kali `start_windows.bat`.
3. Browser akan terbuka otomatis di komputer.

### macOS dan Linux
1. Ekstrak seluruh isi folder ini.
2. Buka Terminal di dalam folder ini, lalu jalankan:
   ```bash
   chmod +x start_mac_linux.sh
   ./start_mac_linux.sh
   ```

## Cara mengakses dari iOS dan Android tanpa alamat angka

### Opsi 1: Gratis lewat Wi-Fi lokal (`studiopdf.local`)
1. Jalankan aplikasi di Windows atau Mac seperti biasa.
2. Aplikasi otomatis menyiarkan alamat huruf `http://studiopdf.local:8765` di jaringan Wi-Fi lokal (memakai `zeroconf`).
3. Buka `http://studiopdf.local:8765` di Safari (iOS) atau Chrome (Android) selama HP berada di Wi-Fi yang sama.
4. Jika jaringan Wi-Fi kantor/router tertentu memblokir `.local`, gunakan alamat IP cadangan yang tampil tepat di bawahnya.

### Opsi 2: Gratis jadi website publik HTTPS (Render.com)
Jika ingin alamat huruf tanpa nomor port yang bisa dibuka dari mana saja lewat data seluler (contoh: `https://studio-pdf-by-ardiggs.onrender.com`):
1. Buat repositori baru di [GitHub](https://github.com) lalu unggah seluruh isi folder `StudioPdf_by_Ardiggs` ke sana.
2. Daftar atau masuk gratis di [Render.com](https://render.com) menggunakan akun GitHub.
3. Pilih **New +** > **Blueprint**, lalu pilih repositori tersebut. Render otomatis membaca `render.yaml` dan `Dockerfile` (sudah termasuk LibreOffice).
4. Setelah selesai build, buka link `https://studio-pdf-by-ardiggs.onrender.com` di iOS, Android, Mac, atau Windows.

## Mesin konversi
- Windows dengan Microsoft Office: Microsoft Word, PowerPoint, dan Excel langsung via COM.
- LibreOffice (Windows tanpa Office, macOS, Linux, dan server Docker): LibreOffice headless.
- Gambar (JPG, PNG, WEBP, BMP, TIFF): `img2pdf` lossless atau `Pillow` dengan perbaikan orientasi EXIF.
- Penggabungan PDF: `pypdf` tanpa merender ulang halaman.
