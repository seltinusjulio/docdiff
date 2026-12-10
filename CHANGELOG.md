# Changelog

Semua perubahan penting pada **DocDiff** dicatat di berkas ini mengikuti format [Keep a Changelog](https://keepachangelog.com/id/1.1.0/) dan [Semantic Versioning](https://semver.org/).

## [0.13.0] - 2026-12-10

### Ditambahkan
- **pdf**: Add pin-aware LRU cache and robust timeout handling. (`a6caae0`)

## [0.12.0] - 2026-12-09

### Ditambahkan
- **navigation**: Improve page navigation and filtering utils. (`e690861`)

## [0.11.0] - 2026-12-09

### Ditambahkan
- **docx**: Enhance layout rendering and formatting support. (`6796e9d`)

### Diubah
- Optimize rendering transitions and layout stability. (`23570f5`)

## [0.10.0] - 2026-12-09

### Ditambahkan
- **docx**: Add print layout and pagination engine for accurate previews. (`d9e31b6`)

## [0.9.0] - 2026-12-09

### Ditambahkan
- **diff**: Add Web Worker support for PDF visual diffs. (`c798e0d`)

## [0.8.3] - 2026-12-09

### Diubah
- **ui**: Improve sidebar layout and pdf visual diff toolbar styling. (`9dda757`)

## [0.8.2] - 2026-12-09

### Diubah
- **assets**: Add AI Studio reference images. (`23e85ac`)

## [0.8.1] - 2026-12-08

### Diubah
- **engine**: Extract and test diff alignment logic. (`a53692f`)

## [0.8.0] - 2026-12-06

### Ditambahkan
- Add PDF-to-PDF visual comparison support. (`35fe02d`)

## [0.7.0] - 2026-12-04

### Ditambahkan
- Add collapsible sidebar and enhance sample UI. (`dfb6afc`)

## [0.6.0] - 2026-12-04

### Ditambahkan
- **engine**: Implement detailed table content and style diffing. (`89e53df`)

## [0.5.0] - 2026-12-04

### Ditambahkan
- Add whitespace diff annotations to UI. (`a5c43a6`)

## [0.4.0] - 2026-12-04

### Ditambahkan
- Improve no-changes state and refine diff engine. (`6ea2102`)

## [0.3.0] - 2026-11-28

### Ditambahkan
- **ui**: Add error feedback banner. (`ea3c473`)

## [0.2.0] - 2026-11-28

### Ditambahkan
- Overlay informasi versi di bilah navigasi atas dan modal **Catatan Perubahan** di dalam aplikasi yang menampilkan versi dari `package.json` serta isi `CHANGELOG.md` secara 100% offline.
- Rilis desktop **Windows Portable (`.zip` berisi `DocDiff.exe`)** berbasis Tauri v2 yang berjalan 100% offline tanpa instalasi.
- Integrasi dialog simpan native Windows (*Save As*) saat mengekspor laporan PDF maupun mengunduh sampel `.docx` di aplikasi desktop.
- Workflow GitHub Actions untuk rilis Windows otomatis via tag versi (`vX.Y.Z`) maupun pemicu manual (*Run workflow*) lengkap dengan checksum `SHA256SUMS.txt` dan gabungan release notes.
- Opsi **Abaikan soft-hyphen** agar pemenggalan kata tak terlihat (`U+00AD`) tidak mengganggu perbandingan maupun tampilan teks.
- Dukungan tampilan font dokumen asli dan ekstraksi embedded font `.odttf` (termasuk font notasi kustom seperti *Parnumation*, run teks campuran, dan gaya per sel tabel) pada mode **Teks, Gaya & Gambar**.
- **ci**: Automate CHANGELOG.md generation. (`b6b3de4`)
- Persist scroll position across view changes. (`96ef1de`)
- Add Tauri desktop support and environment parity. (`795e68d`)
- Support embedded fonts and improve soft hyphen handling. (`eb07393`)
- Add ignoreSoftHyphen option for comparison. (`1e7adde`)
- Initialize DocDiff application structure. (`4af6dbf`)
- **version**: Add automated SemVer calculation. (`dba9797`)

### Diperbaiki
- Indikator loading paralel pada kartu unggah **Dokumen Asli (A)** dan **Dokumen Revisi (B)** kini bekerja independen saat kedua dokumen diunggah bersamaan.
- Pemuatan embedded font menggunakan CSS `@font-face` berbasis Blob URL dengan prioritas font lokal perangkat agar font bawaan sistem tidak tertimpa subset `.odttf`.
- Konfigurasi deployment GitHub Pages untuk subpath repositori dan aset PWA.

### Diubah
- Track loading states per-component. (`531535f`)
- Upgrade esbuild to v0.28.0. (`1ef6f33`)
- Add support for GitHub Pages deployment. (`bfc293e`)
- Initial commit. (`9fc0363`)
