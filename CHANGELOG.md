# Changelog

Semua perubahan penting pada **DocDiff** dicatat di berkas ini mengikuti format [Keep a Changelog](https://keepachangelog.com/id/1.1.0/) dan [Semantic Versioning](https://semver.org/).

## [Unreleased]

### Ditambahkan
- Overlay informasi versi di bilah navigasi atas dan modal **Catatan Perubahan** di dalam aplikasi yang menampilkan versi dari `package.json` serta isi `CHANGELOG.md` secara 100% offline.
- Rilis desktop **Windows Portable (`.zip` berisi `DocDiff.exe`)** berbasis Tauri v2 yang berjalan 100% offline tanpa instalasi.
- Integrasi dialog simpan native Windows (*Save As*) saat mengekspor laporan PDF maupun mengunduh sampel `.docx` di aplikasi desktop.
- Workflow GitHub Actions untuk rilis Windows otomatis via tag versi (`vX.Y.Z`) maupun pemicu manual (*Run workflow*) lengkap dengan checksum `SHA256SUMS.txt` dan gabungan release notes.
- Opsi **Abaikan soft-hyphen** agar pemenggalan kata tak terlihat (`U+00AD`) tidak mengganggu perbandingan maupun tampilan teks.
- Dukungan tampilan font dokumen asli dan ekstraksi embedded font `.odttf` (termasuk font notasi kustom seperti *Parnumation*, run teks campuran, dan gaya per sel tabel) pada mode **Teks, Gaya & Gambar**.

### Diperbaiki
- Indikator loading paralel pada kartu unggah **Dokumen Asli (A)** dan **Dokumen Revisi (B)** kini bekerja independen saat kedua dokumen diunggah bersamaan.
- Pemuatan embedded font menggunakan CSS `@font-face` berbasis Blob URL dengan prioritas font lokal perangkat agar font bawaan sistem tidak tertimpa subset `.odttf`.
- Konfigurasi deployment GitHub Pages untuk subpath repositori dan aset PWA.
