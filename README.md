# RuangBaca — Document Reader Android

RuangBaca adalah aplikasi pembaca dokumen berbasis web yang juga dapat dikemas menjadi aplikasi Android (APK) menggunakan Capacitor. Pemrosesan isi file dilakukan secara lokal di perangkat; dokumen tidak dikirim ke server.

## Format yang dapat dibaca

- PDF (teks digital; PDF hasil scan/gambar belum memiliki OCR)
- Word DOCX
- Excel XLSX dan XLS
- PowerPoint PPTX
- TXT, Markdown, CSV, HTML, RTF
- OpenDocument: ODT, ODS, ODP

Format Word `.doc` dan PowerPoint `.ppt` lama belum didukung langsung. Simpan ulang ke `.docx` atau `.pptx` terlebih dahulu.

## Cara mendapatkan APK lewat GitHub Actions

1. Buat repository GitHub baru, misalnya `ruangbaca`.
2. Ekstrak ZIP proyek ini.
3. Dari terminal di dalam folder `document-reader-action`, jalankan perintah berikut (ganti URL repository dengan milikmu):

   ```bash
   git init
   git branch -M main
   git remote add origin https://github.com/USERNAME/ruangbaca.git
   git add .
   git commit -m "Add RuangBaca Android app"
   git push -u origin main
   ```

   Cara ini memastikan folder workflow tersembunyi `.github/workflows` ikut terunggah.
4. Buka tab **Actions** pada repository. Pilih workflow **Build RuangBaca Android APK** lalu klik **Run workflow** bila belum berjalan otomatis. Workflow juga berjalan setiap ada push ke `main`.
5. Setelah proses selesai dengan status hijau, buka detail run tersebut dan cari bagian **Artifacts**.
6. Unduh `RuangBaca-Android-APK` dan ekstrak ZIP artifact-nya. Di dalamnya ada file `RuangBaca.apk`.
7. Kirim APK ke ponsel Android, buka file tersebut, lalu izinkan instalasi dari sumber yang digunakan bila Android memintanya.

Workflow membangun APK debug yang sudah ditandatangani otomatis dengan debug key. APK ini cocok untuk instalasi dan pengujian pribadi, bukan untuk distribusi Play Store. Jika kamu membuat tag seperti `v1.0.0` dan push tag tersebut, workflow juga akan melampirkan APK ke GitHub Release.

## Cara menggunakan di Android

- Buka aplikasi RuangBaca.
- Tekan **Tambah dokumen** atau **Pilih dokumen**. Android akan menampilkan pemilih file sistem.
- Pilih file PDF/DOCX/XLSX/PPTX dan format lain yang didukung.
- Gunakan kolom pencarian untuk menemukan kata di dokumen.
- Tombol **Unduh teks** dan **MD** akan membuka menu berbagi Android. Pilih aplikasi file manager/Drive atau tujuan penyimpanan yang tersedia untuk menyimpan hasil ekspor.

## Build lokal (opsional)

Persyaratan: Node.js 22+, JDK 21, Android SDK API 36, dan Android Studio.

```bash
npm install
npm run build
npx cap add android   # hanya pertama kali
npx cap sync android
npx cap open android
```

Untuk membuat APK debug dari terminal:

```bash
cd android
./gradlew assembleDebug
```

Hasilnya ada di `android/app/build/outputs/apk/debug/app-debug.apk`.

## Catatan

- APK dibangun otomatis oleh GitHub Actions; kamu tidak perlu memasang Android Studio di komputer sendiri untuk mendapatkan APK.
- Setiap build Actions menghasilkan artifact yang disimpan selama 30 hari.
- Batas ukuran file dan performa mengikuti kemampuan perangkat Android. Dokumen yang sangat besar dapat membutuhkan RAM lebih banyak.
- Tidak ada OCR untuk PDF yang isinya hanya gambar hasil pemindaian.
