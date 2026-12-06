import { jsPDF } from 'jspdf';
import type { DiffOptions, DocumentFormat } from '../types/diff';
import { buildDocxBuffer, type DocxBuildBlock } from './docxParser';

export type SamplePresetId =
  | 'pks'
  | 'pdf-kontrak'
  | 'whitespace'
  | 'style-only'
  | 'sop'
  | 'identical'
  | 'large';

export interface SamplePresetMeta {
  id: SamplePresetId;
  format?: DocumentFormat;
  title: string;
  subtitle: string;
  originalName: string;
  revisedName: string;
  scaleLabel: string;
  featureSummary: string;
  recommendedOptions: Partial<DiffOptions>;
}

export const SAMPLE_PRESETS: SamplePresetMeta[] = [
  {
    id: 'pks',
    format: 'docx',
    title: 'Perjanjian Kerja Sama (PKS) Layanan Cloud — Uji Menyeluruh',
    subtitle:
      'Skenario lengkap: edit pasal, baris/sel/gaya/tab dalam tabel, format sebagian teks, tab awal paragraf, dan diagram arsitektur.',
    originalName: 'PKS-Infrastruktur-Rev1.docx',
    revisedName: 'PKS-Infrastruktur-Rev2.docx',
    scaleLabel: '28 bagian · Semua fitur',
    featureSummary: 'Teks, tabel (baris/sel/gaya/tab), format parsial, spasi/tab & gambar',
    recommendedOptions: {
      mode: 'full',
      ignoreWhitespace: false,
      ignoreCase: false,
      ignoreSoftHyphen: false,
    },
  },
  {
    id: 'pdf-kontrak',
    format: 'pdf',
    title: 'Perbandingan Berkas PDF — Addendum Kontrak Pengadaan',
    subtitle:
      'Pasangan berkas .pdf asli 2 halaman lengkap dengan judul, paragraf, daftar syarat, dan tabel harga untuk uji banding PDF lokal.',
    originalName: 'Addendum-Pengadaan-v1.pdf',
    revisedName: 'Addendum-Pengadaan-v2.pdf',
    scaleLabel: 'PDF · 2 halaman · Termasuk tabel',
    featureSummary: 'Ekstraksi teks PDF multi-halaman, deteksi judul, daftar & tabel PDF',
    recommendedOptions: {
      mode: 'text',
      ignoreWhitespace: false,
      ignoreCase: false,
      ignoreSoftHyphen: false,
    },
  },
  {
    id: 'whitespace',
    title: 'Uji Presisi Spasi, Tab, Kapitalisasi & Tanda Hubung Lunak',
    subtitle:
      'Khusus menguji deteksi tab awal paragraf, tab vs spasi, spasi ganda, huruf besar/kecil, soft-hyphen, serta tombol opsi abaikan.',
    originalName: 'Uji-Spasi-Tab-Asli.docx',
    revisedName: 'Uji-Spasi-Tab-Revisi.docx',
    scaleLabel: '14 bagian · Uji opsi filter',
    featureSummary: 'Tab awal, tab vs spasi, spasi ganda, huruf besar/kecil & tanda hubung lunak',
    recommendedOptions: {
      mode: 'text',
      ignoreWhitespace: false,
      ignoreCase: false,
      ignoreSoftHyphen: false,
    },
  },
  {
    id: 'style-only',
    title: 'Perubahan Gaya & Format Saja (Teks 100% Sama)',
    subtitle:
      'Teks identik namun format berubah (tebal, miring, warna, sorotan, font, perataan, format parsial, dan gaya sel tabel).',
    originalName: 'Naskah-Format-Rev1.docx',
    revisedName: 'Naskah-Format-Rev2.docx',
    scaleLabel: '12 bagian · Gaya saja',
    featureSummary: 'Tebal, miring, warna, sorotan, font, perataan, format parsial & gaya sel tabel',
    recommendedOptions: {
      mode: 'full',
      ignoreWhitespace: false,
      ignoreCase: false,
      ignoreSoftHyphen: false,
    },
  },
  {
    id: 'sop',
    title: 'SOP Keamanan Informasi & Matriks Tabel Kompleks',
    subtitle:
      'Pengujian intensif penambahan/penghapusan baris tabel, perubahan kata dan gaya di dalam sel, serta revisi daftar periksa.',
    originalName: 'SOP-Keamanan-v2.1.docx',
    revisedName: 'SOP-Keamanan-v3.0.docx',
    scaleLabel: '22 bagian · Tabel & daftar',
    featureSummary: 'Baris tabel ditambah/dihapus, edit sel per kata & gaya, serta daftar audit',
    recommendedOptions: {
      mode: 'full',
      ignoreWhitespace: false,
      ignoreCase: false,
      ignoreSoftHyphen: false,
    },
  },
  {
    id: 'identical',
    title: 'Dokumen Identik 100% (Uji Tanpa Perubahan)',
    subtitle:
      'Pasangan berkas dengan teks, tabel, format, dan gambar yang persis sama untuk memverifikasi status "Tidak ada perubahan".',
    originalName: 'Kontrak-Final-Salinan-A.docx',
    revisedName: 'Kontrak-Final-Salinan-B.docx',
    scaleLabel: '9 bagian · 0 perubahan',
    featureSummary: 'Verifikasi status tidak ada perubahan di mode Teks Saja maupun Gaya & Gambar',
    recommendedOptions: {
      mode: 'full',
      ignoreWhitespace: false,
      ignoreCase: false,
      ignoreSoftHyphen: false,
    },
  },
  {
    id: 'large',
    title: 'Dokumen Skala Besar (2.000+ Paragraf & Tabel)',
    subtitle:
      'Uji kecepatan pemrosesan algoritma Patience/Myers, gulir virtual adaptif, pencarian, dan navigasi lompat perubahan.',
    originalName: 'Laporan-Audit-2025-Draft.docx',
    revisedName: 'Laporan-Audit-2026-Final.docx',
    scaleLabel: '2.000+ paragraf · 20 bab',
    featureSummary: 'Stress-test ratusan halaman, gulir virtual, filter & navigasi cepat',
    recommendedOptions: {
      mode: 'text',
      ignoreWhitespace: false,
      ignoreCase: false,
      ignoreSoftHyphen: false,
    },
  },
];

function createTopologyDiagramSvg(variant: 'rev1' | 'rev2'): Uint8Array {
  const svg =
    variant === 'rev1'
      ? `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 520 170" width="520" height="170">
  <rect width="520" height="170" rx="8" fill="#F8FAFC" stroke="#CBD5E1" stroke-width="1.5"/>
  <text x="20" y="28" font-family="Inter, Arial, sans-serif" font-size="12" font-weight="700" fill="#0F172A">Topologi Infrastruktur Rev 1 (Single-Region)</text>
  <text x="20" y="45" font-family="Inter, Arial, sans-serif" font-size="10" fill="#64748B">SLA 99,5% · Penyimpanan 12 TB · Retensi Backup 14 Hari</text>
  <rect x="20" y="64" width="145" height="76" rx="6" fill="#FFFFFF" stroke="#94A3B8" stroke-width="1.2"/>
  <text x="34" y="88" font-family="Inter, Arial, sans-serif" font-size="11" font-weight="600" fill="#0F172A">Aplikasi Inti</text>
  <text x="34" y="106" font-family="Inter, Arial, sans-serif" font-size="10" fill="#475569">PT Cakra Finansial</text>
  <text x="34" y="124" font-family="monospace" font-size="9.5" fill="#64748B">TLS 1.2 · VPN</text>
  <line x1="165" y1="102" x2="215" y2="102" stroke="#64748B" stroke-width="1.5" stroke-dasharray="4 3"/>
  <rect x="215" y="64" width="285" height="76" rx="6" fill="#FFFFFF" stroke="#0F172A" stroke-width="1.4"/>
  <text x="231" y="88" font-family="Inter, Arial, sans-serif" font-size="11" font-weight="700" fill="#0F172A">Klaster Produksi Jakarta Selatan</text>
  <text x="231" y="106" font-family="Inter, Arial, sans-serif" font-size="10" fill="#475569">Tier-3 Data Center · 12 TB Storage</text>
  <text x="231" y="124" font-family="monospace" font-size="9.5" fill="#B91C1C">Belum ada situs DRC lintas wilayah</text>
</svg>`
      : `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 520 170" width="520" height="170">
  <rect width="520" height="170" rx="8" fill="#F8FAFC" stroke="#CBD5E1" stroke-width="1.5"/>
  <text x="20" y="28" font-family="Inter, Arial, sans-serif" font-size="12" font-weight="700" fill="#0F172A">Topologi Infrastruktur Rev 2 (Multi-Region + DRC)</text>
  <text x="20" y="45" font-family="Inter, Arial, sans-serif" font-size="10" fill="#047857">SLA 99,95% · Enkripsi AES-256 · 24 TB · Retensi 30 Hari</text>
  <rect x="20" y="64" width="130" height="76" rx="6" fill="#FFFFFF" stroke="#94A3B8" stroke-width="1.2"/>
  <text x="32" y="88" font-family="Inter, Arial, sans-serif" font-size="11" font-weight="600" fill="#0F172A">Aplikasi Inti</text>
  <text x="32" y="106" font-family="Inter, Arial, sans-serif" font-size="10" fill="#475569">PT Cakra Finansial</text>
  <text x="32" y="124" font-family="monospace" font-size="9.5" fill="#047857">AES-256 · 24/7</text>
  <line x1="150" y1="102" x2="180" y2="102" stroke="#047857" stroke-width="1.6"/>
  <rect x="180" y="64" width="150" height="76" rx="6" fill="#FFFFFF" stroke="#0F172A" stroke-width="1.4"/>
  <text x="192" y="88" font-family="Inter, Arial, sans-serif" font-size="11" font-weight="700" fill="#0F172A">Produksi Jakarta</text>
  <text x="192" y="106" font-family="Inter, Arial, sans-serif" font-size="10" fill="#475569">Tier-3 · 24 TB</text>
  <text x="192" y="124" font-family="monospace" font-size="9.5" fill="#047857">Aktif Utama</text>
  <line x1="330" y1="102" x2="360" y2="102" stroke="#047857" stroke-width="1.6"/>
  <rect x="360" y="64" width="140" height="76" rx="6" fill="#ECFDF5" stroke="#047857" stroke-width="1.4"/>
  <text x="372" y="88" font-family="Inter, Arial, sans-serif" font-size="11" font-weight="700" fill="#065F46">DRC Bandung</text>
  <text x="372" y="106" font-family="Inter, Arial, sans-serif" font-size="10" fill="#047857">Replikasi Real-time</text>
  <text x="372" y="124" font-family="monospace" font-size="9.5" fill="#065F46">Uji Tiap Triwulan</text>
</svg>`;
  return new TextEncoder().encode(svg);
}

function createPksBlocks(): { oldBlocks: DocxBuildBlock[]; newBlocks: DocxBuildBlock[] } {
  const oldBlocks: DocxBuildBlock[] = [
    {
      kind: 'heading1',
      text: 'PERJANJIAN KERJA SAMA LAYANAN INFRASTRUKTUR DIGITAL',
      style: { bold: true, fontSizePt: 14, align: 'left' },
    },
    {
      kind: 'paragraph',
      text: 'Nomor: 042/PKS-IDN/X/2025 — Ditandatangani di Jakarta pada tanggal 15 Oktober 2025 antara PT Nusantara Solusi Awan ("PIHAK PERTAMA") dan PT Cakra Finansial Mandiri ("PIHAK KEDUA").',
      style: { fontSizePt: 11, color: '#334155' },
    },
    { kind: 'heading2', text: 'Pasal 1 — Ruang Lingkup Layanan' },
    {
      kind: 'paragraph',
      text: 'PIHAK PERTAMA menyediakan layanan komputasi awan privat, penyimpanan data terenkripsi, dan pemantauan jaringan selama 24 jam sehari, 7 hari seminggu untuk operasional aplikasi inti milik PIHAK KEDUA.',
    },
    {
      kind: 'image',
      image: {
        fileName: 'diagram-topologi-cloud.svg',
        altText: 'Diagram Topologi Infrastruktur Cloud',
        bytes: createTopologyDiagramSvg('rev1'),
      },
    },
    {
      kind: 'list',
      text: 'Penyediaan klaster server produksi di pusat data Tier-3 wilayah Jakarta Selatan dengan kapasitas penyimpanan awal 12 TB.',
    },
    {
      kind: 'list',
      text: 'Pencadangan otomatis harian (daily incremental backup) dengan masa retensi selama 14 hari kalender.',
    },
    {
      kind: 'list',
      text: 'Dukungan teknis tingkat dua melalui portal tiket dan surat elektronik pada jam kerja operasional.',
    },
    { kind: 'heading2', text: 'Pasal 2 — Tingkat Layanan (Service Level Agreement)' },
    {
      kind: 'paragraph',
      text: 'PIHAK PERTAMA menjamin ketersediaan infrastruktur sebesar 99,5% per bulan di luar jadwal pemeliharaan terencana yang diberitahukan sebelumnya.',
    },
    {
      kind: 'table',
      tableRows: [
        ['Tingkat Insiden', 'Waktu Respons Awal', 'Target Penyelesaian', 'Kredit Layanan'],
        ['Kritis (P1)', '30 Menit', '4 Jam', '5% Biaya Bulanan'],
        ['Tinggi (P2)', '2\tJam', '8 Jam', '2% Biaya Bulanan'],
        ['Normal (P3)', '1 Hari Kerja', '3 Hari Kerja', 'Tidak Ada'],
        ['Rendah (P4)', '2 Hari Kerja', '5 Hari Kerja', 'Tidak Ada'],
      ],
      tableCellStyles: [
        [{ bold: true }, { bold: true }, { bold: true }, { bold: true }],
        [{ bold: true }, undefined, undefined, { color: '#334155' }],
        [undefined, undefined, undefined, { color: '#334155' }],
        [undefined, undefined, undefined, undefined],
        [undefined, undefined, undefined, undefined],
      ],
    },
    { kind: 'heading2', text: 'Pasal 3 — Biaya Layanan dan Ketentuan Pembayaran' },
    {
      kind: 'paragraph',
      text: 'Total biaya langganan bulanan yang disepakati adalah sebesar Rp 85.000.000 (delapan puluh lima juta rupiah) belum termasuk Pajak Pertambahan Nilai (PPN) sebesar 11%.',
      style: { fontSizePt: 11, color: '#0F172A' },
    },
    {
      kind: 'paragraph',
      text: '\tJadwal Penagihan:\tFaktur diterbitkan setiap tanggal 1 dan dibayarkan dalam 14 hari kalender.',
    },
    {
      kind: 'paragraph',
      text: 'Keterlambatan pembayaran dikenakan denda administrasi sebesar 0,2% per hari keterlambatan dari nilai tagihan yang belum dibayarkan.',
    },
    { kind: 'heading2', text: 'Pasal 4 — Kerahasiaan dan Perlindungan Data' },
    {
      kind: 'paragraph',
      text: 'Seluruh data transaksi, informasi pelanggan, catatan akses sistem, dan konfigurasi keamanan yang dipertukarkan selama masa perjanjian bersifat rahasia mutlak dan tidak boleh diungkapkan kepada pihak ketiga mana pun tanpa persetujuan tertulis terlebih dahulu dari pihak pemilik data. Setiap salinan kerja wajib disimpan pada media terenkripsi di lingkungan internal serta dimusnahkan dengan berita acara resmi apabila masa retensi telah berakhir.',
    },
    {
      kind: 'paragraph',
      runs: [
        { text: 'Pengecualian pengungkapan hanya berlaku apabila diwajibkan oleh ' },
        { text: 'perintah pengadilan atau otoritas pengawas yang berwenang' },
        { text: ' dengan pemberitahuan tertulis terlebih dahulu.' },
      ],
    },
    {
      kind: 'paragraph',
      text: 'Kewajiban kerahasiaan ini tetap berlaku selama 2 (dua) tahun setelah berakhirnya atau dihentikannya Perjanjian ini.',
    },
    { kind: 'heading2', text: 'Pasal 5 — Jangka Waktu dan Pengakhiran' },
    {
      kind: 'paragraph',
      text: 'Perjanjian ini berlaku untuk jangka waktu 12 (dua belas) bulan sejak tanggal efektif dan dapat diperpanjang otomatis kecuali salah satu pihak menyampaikan pemberitahuan tertulis minimal 30 hari sebelum berakhirnya masa berlaku.',
    },
    {
      kind: 'paragraph',
      text: 'Apabila PIHAK KEDUA mengakhiri perjanjian sebelum jangka waktu berakhir tanpa alasan wanprestasi, maka PIHAK KEDUA wajib melunasi 50% dari sisa nilai kontrak.',
    },
    { kind: 'heading2', text: 'Pasal 6 — Penyelesaian Perselisihan' },
    {
      kind: 'paragraph',
      text: 'Segala perselisihan yang timbul akan diselesaikan terlebih dahulu secara musyawarah untuk mufakat dalam jangka waktu 30 hari kalender.',
      style: { fontSizePt: 11 },
    },
    {
      kind: 'paragraph',
      text: 'Apabila musyawarah tidak mencapai kesepakatan, para pihak sepakat memilih domisili hukum tetap di Kepaniteraan Pengadilan Negeri Jakarta Selatan.',
    },
  ];

  const newBlocks: DocxBuildBlock[] = [
    {
      kind: 'heading1',
      text: 'PERJANJIAN KERJA SAMA LAYANAN INFRASTRUKTUR DIGITAL',
      style: { bold: true, fontSizePt: 14, align: 'left' },
    },
    {
      kind: 'paragraph',
      text: 'Nomor: 042/PKS-IDN/XI/2026 — Ditandatangani di Jakarta pada tanggal 25 November 2026 antara PT Nusantara Solusi Awan ("PIHAK PERTAMA") dan PT Cakra Finansial Mandiri ("PIHAK KEDUA").',
      style: { fontSizePt: 11, color: '#334155' },
    },
    { kind: 'heading2', text: 'Pasal 1 — Ruang Lingkup Layanan' },
    {
      kind: 'paragraph',
      text: 'PIHAK PERTAMA menyediakan layanan komputasi awan privat, penyimpanan data terenkripsi AES-256, dan pemantauan jaringan proaktif selama 24 jam sehari, 7 hari seminggu untuk operasional aplikasi inti milik PIHAK KEDUA.',
    },
    {
      kind: 'image',
      image: {
        fileName: 'diagram-topologi-cloud.svg',
        altText: 'Diagram Topologi Infrastruktur Cloud',
        bytes: createTopologyDiagramSvg('rev2'),
      },
    },
    {
      kind: 'list',
      text: 'Penyediaan klaster server produksi di pusat data Tier-3 wilayah Jakarta Selatan dan situs pemulihan bencana (DRC) di Bandung dengan kapasitas penyimpanan awal 24 TB.',
    },
    {
      kind: 'list',
      text: 'Pencadangan otomatis harian (daily incremental backup) dengan masa retensi selama 30 hari kalender serta uji pemulihan berkala setiap triwulan.',
    },
    {
      kind: 'list',
      text: 'Dukungan teknis tingkat dua dan tiga melalui portal tiket, telepon siaga 24/7, dan kanal koordinasi langsung.',
    },
    { kind: 'heading2', text: 'Pasal 2 — Tingkat Layanan (Service Level Agreement)' },
    {
      kind: 'paragraph',
      text: 'PIHAK PERTAMA menjamin ketersediaan infrastruktur sebesar 99,95% per bulan di luar jadwal pemeliharaan terencana yang diberitahukan minimal 7 hari sebelumnya.',
    },
    {
      kind: 'table',
      tableRows: [
        ['Tingkat Insiden', 'Waktu Respons Awal', 'Target Penyelesaian', 'Kredit Layanan'],
        ['Keamanan (P0)', '10 Menit', '1 Jam', '15% Biaya Bulanan'],
        ['Kritis (P1)', '15 Menit', '2 Jam', '10% Biaya Bulanan'],
        ['Tinggi (P2)', '2  Jam', '4 Jam', '2% Biaya Bulanan'],
        ['Normal (P3)', '4 Jam Kerja', '2 Hari Kerja', '1% Biaya Bulanan'],
      ],
      tableCellStyles: [
        [{ bold: true }, { bold: true }, { bold: true }, { bold: true }],
        [{ bold: true, color: '#B91C1C' }, { bold: true }, undefined, { bold: true, color: '#B91C1C' }],
        [{ bold: true }, undefined, undefined, { bold: true, color: '#B91C1C' }],
        [undefined, undefined, undefined, { bold: true, color: '#B45309', highlight: 'yellow' }],
        [undefined, undefined, undefined, undefined],
      ],
    },
    { kind: 'heading2', text: 'Pasal 3 — Biaya Layanan dan Ketentuan Pembayaran' },
    {
      kind: 'paragraph',
      text: 'Total biaya langganan bulanan yang disepakati adalah sebesar Rp 98.500.000 (sembilan puluh delapan juta lima ratus ribu rupiah) belum termasuk Pajak Pertambahan Nilai (PPN) sesuai tarif perpajakan yang berlaku.',
      style: { bold: true, fontSizePt: 12, color: '#B91C1C' },
    },
    {
      kind: 'paragraph',
      text: '    Jadwal Penagihan:    Faktur diterbitkan setiap tanggal 1 dan dibayarkan dalam 30 hari kalender.',
    },
    { kind: 'heading2', text: 'Pasal 4 — Kerahasiaan dan Perlindungan Data Pribadi' },
    {
      kind: 'paragraph',
      text: 'Seluruh data transaksi, informasi pelanggan, catatan akses sistem, dan konfigurasi keamanan yang dipertukarkan selama masa perjanjian bersifat rahasia mutlak, tunduk penuh pada Undang-Undang Nomor 27 Tahun 2022 tentang Pelindungan Data Pribadi (UU PDP), serta tidak boleh diungkapkan kepada pihak ketiga mana pun tanpa persetujuan tertulis terlebih dahulu. Setiap salinan kerja wajib disimpan pada media terenkripsi AES-256 di lingkungan internal yang diaudit berkala serta dimusnahkan dengan berita acara resmi apabila masa retensi telah berakhir.',
    },
    {
      kind: 'paragraph',
      text: 'Dalam hal terjadi insiden keamanan data, PIHAK PERTAMA wajib mengirimkan notifikasi tertulis kepada PIHAK KEDUA selambat-lambatnya dalam waktu 24 (dua puluh empat) jam sejak insiden terdeteksi.',
    },
    {
      kind: 'paragraph',
      runs: [
        { text: 'Pengecualian pengungkapan hanya berlaku apabila diwajibkan oleh ' },
        {
          text: 'perintah pengadilan atau otoritas pengawas yang berwenang',
          style: { bold: true, color: '#B91C1C', highlight: 'yellow' },
        },
        { text: ' dengan pemberitahuan tertulis terlebih dahulu.' },
      ],
    },
    {
      kind: 'paragraph',
      text: 'Kewajiban kerahasiaan ini tetap berlaku selama 5 (lima) tahun setelah berakhirnya atau dihentikannya Perjanjian ini.',
    },
    { kind: 'heading2', text: 'Pasal 5 — Jangka Waktu dan Pengakhiran' },
    {
      kind: 'paragraph',
      text: 'Perjanjian ini berlaku untuk jangka waktu 24 (dua puluh empat) bulan sejak tanggal efektif dan dapat diperpanjang berdasarkan kesepakatan tertulis para pihak minimal 60 hari sebelum berakhirnya masa berlaku.',
    },
    {
      kind: 'paragraph',
      text: 'Apabila PIHAK KEDUA mengakhiri perjanjian sebelum jangka waktu berakhir tanpa alasan wanprestasi, maka PIHAK KEDUA wajib memberikan pemberitahuan 60 hari sebelumnya serta melunasi 25% dari sisa nilai kontrak.',
    },
    { kind: 'heading2', text: 'Pasal 6 — Penyelesaian Perselisihan' },
    {
      kind: 'paragraph',
      text: 'Segala perselisihan yang timbul akan diselesaikan terlebih dahulu secara musyawarah untuk mufakat dalam jangka waktu 30 hari kalender.',
      style: { bold: true, italic: true, fontSizePt: 11 },
    },
    {
      kind: 'paragraph',
      text: 'Apabila musyawarah tidak mencapai kesepakatan, para pihak sepakat menyelesaikan perselisihan melalui Badan Arbitrase Nasional Indonesia (BANI) di Jakarta dengan putusan yang bersifat final dan mengikat.',
    },
  ];

  return { oldBlocks, newBlocks };
}

function createWhitespacePrecisionBlocks(): {
  oldBlocks: DocxBuildBlock[];
  newBlocks: DocxBuildBlock[];
} {
  const oldBlocks: DocxBuildBlock[] = [
    { kind: 'heading1', text: 'LEMBAR UJI PRESISI SPASI, TAB, KAPITALISASI & TANDA HUBUNG LUNAK' },
    {
      kind: 'paragraph',
      text: 'Gunakan kotak centang "Abaikan spasi", "Abaikan huruf besar/kecil", dan "Abaikan tanda hubung lunak" pada bilah alat untuk melihat pengaruh masing-masing opsi secara langsung.',
    },
    { kind: 'heading2', text: '1. Tab di Awal Paragraf (Indentasi)' },
    {
      kind: 'paragraph',
      text: '\tPasal 1.1: Paragraf ini diawali satu karakter tab pada dokumen asli, lalu tab awal dihapus pada versi revisi.',
    },
    {
      kind: 'paragraph',
      text: '\tPasal 1.2: Paragraf ini menggunakan satu tab di awal baris pada dokumen asli dan diganti empat spasi pada revisi.',
    },
    { kind: 'heading2', text: '2. Tab vs Spasi & Jumlah Spasi di Tengah Baris' },
    {
      kind: 'paragraph',
      text: 'Kode Unit:\tDIV-OPS-01\tStatus:\tAktif',
    },
    {
      kind: 'paragraph',
      text: 'Catatan verifikasi:  jarak antar kata   menggunakan spasi ganda pada naskah awal.',
    },
    { kind: 'heading2', text: '3. Perbedaan Huruf Besar / Kecil (Kapitalisasi)' },
    {
      kind: 'paragraph',
      text: 'Standar Operasional Prosedur (SOP) Pengelolaan Dokumen Internal Divisi Hukum.',
    },
    { kind: 'heading2', text: '4. Tanda Hubung Lunak (Soft Hyphen / U+00AD)' },
    {
      kind: 'paragraph',
      text: 'Pelak\u00ADsanaan per\u00ADjanjian pengem\u00ADbangan infra\u00ADstruktur jaringan ter\u00ADintegrasi secara nasional.',
    },
    { kind: 'heading2', text: '5. Tab, Spasi & Kapitalisasi di Dalam Sel Tabel' },
    {
      kind: 'table',
      tableRows: [
        ['Kode Jadwal', 'Keterangan Shift', 'Status'],
        ['\tSHF-01', 'Shift\tPagi', 'aktif'],
        ['SHF-02', 'Shift  Malam', 'siaga'],
      ],
    },
  ];

  const newBlocks: DocxBuildBlock[] = [
    { kind: 'heading1', text: 'LEMBAR UJI PRESISI SPASI, TAB, KAPITALISASI & TANDA HUBUNG LUNAK' },
    {
      kind: 'paragraph',
      text: 'Gunakan kotak centang "Abaikan spasi", "Abaikan huruf besar/kecil", dan "Abaikan tanda hubung lunak" pada bilah alat untuk melihat pengaruh masing-masing opsi secara langsung.',
    },
    { kind: 'heading2', text: '1. Tab di Awal Paragraf (Indentasi)' },
    {
      kind: 'paragraph',
      text: 'Pasal 1.1: Paragraf ini diawali satu karakter tab pada dokumen asli, lalu tab awal dihapus pada versi revisi.',
    },
    {
      kind: 'paragraph',
      text: '    Pasal 1.2: Paragraf ini menggunakan satu tab di awal baris pada dokumen asli dan diganti empat spasi pada revisi.',
    },
    { kind: 'heading2', text: '2. Tab vs Spasi & Jumlah Spasi di Tengah Baris' },
    {
      kind: 'paragraph',
      text: 'Kode Unit:    DIV-OPS-01    Status:    Aktif',
    },
    {
      kind: 'paragraph',
      text: 'Catatan verifikasi: jarak antar kata menggunakan spasi ganda pada naskah awal.',
    },
    { kind: 'heading2', text: '3. Perbedaan Huruf Besar / Kecil (Kapitalisasi)' },
    {
      kind: 'paragraph',
      text: 'STANDAR OPERASIONAL PROSEDUR (sop) pengelolaan dokumen internal divisi hukum.',
    },
    { kind: 'heading2', text: '4. Tanda Hubung Lunak (Soft Hyphen / U+00AD)' },
    {
      kind: 'paragraph',
      text: 'Pelaksanaan perjanjian pengembangan infrastruktur jaringan terintegrasi secara nasional.',
    },
    { kind: 'heading2', text: '5. Tab, Spasi & Kapitalisasi di Dalam Sel Tabel' },
    {
      kind: 'table',
      tableRows: [
        ['Kode Jadwal', 'Keterangan Shift', 'Status'],
        ['  SHF-01', 'Shift    Pagi', 'AKTIF'],
        ['SHF-02', 'Shift Malam', 'SIAGA'],
      ],
    },
  ];

  return { oldBlocks, newBlocks };
}

function createStyleOnlyBlocks(): { oldBlocks: DocxBuildBlock[]; newBlocks: DocxBuildBlock[] } {
  const oldBlocks: DocxBuildBlock[] = [
    {
      kind: 'heading1',
      text: 'NASKAH UJI PERUBAHAN GAYA & FORMAT TANPA UBAH TEKS',
      style: { bold: true, fontSizePt: 14, align: 'left', color: '#0F172A' },
    },
    {
      kind: 'paragraph',
      text: 'Seluruh isi kalimat pada kedua berkas ini 100% identik. Coba beralih antara mode "Teks, Gaya & Gambar" dan "Teks Saja" untuk melihat deteksi format serta notifikasi pintasan mode.',
      style: { fontSizePt: 11, color: '#334155' },
    },
    { kind: 'heading2', text: '1. Gaya Paragraf Penuh (Tebal, Miring, Garis Bawah & Coret)' },
    {
      kind: 'paragraph',
      text: 'Klausul ini menegaskan bahwa seluruh ketentuan sanksi keterlambatan tetap mengacu pada lampiran tarif yang disahkan bersama.',
      style: { fontSizePt: 11, color: '#0F172A' },
    },
    {
      kind: 'paragraph',
      text: 'Ketentuan transisi sementara berlaku sejak tanggal penandatanganan hingga sistem migrasi dinyatakan selesai.',
      style: { fontSizePt: 11, color: '#334155' },
    },
    { kind: 'heading2', text: '2. Warna, Sorotan, Jenis Font, Ukuran & Perataan' },
    {
      kind: 'paragraph',
      text: 'PERHATIAN: Dokumen ini bersifat rahasia internal dan tidak boleh digandakan tanpa izin tertulis.',
      style: { fontFamily: 'Calibri', fontSizePt: 11, color: '#0F172A', align: 'left' },
    },
    { kind: 'heading2', text: '3. Format Parsial pada Sebagian Kata dalam Paragraf' },
    {
      kind: 'paragraph',
      runs: [
        { text: 'Batas waktu pelaporan insiden keamanan ditetapkan paling lambat ' },
        { text: '24 jam kalender' },
        { text: ' setelah kejadian pertama kali teridentifikasi oleh tim pemantauan.' },
      ],
    },
    { kind: 'heading2', text: '4. Perubahan Gaya Sel di Dalam Tabel' },
    {
      kind: 'table',
      tableRows: [
        ['Komponen', 'Nilai Kontrak', 'Status Persetujuan'],
        ['Lisensi Tahunan', 'Rp 120.000.000', 'Menunggu Review'],
        ['Dukungan 24/7', 'Rp 45.000.000', 'Disetujui'],
      ],
      tableCellStyles: [
        [{ bold: true }, { bold: true }, { bold: true }],
        [undefined, { align: 'left' }, { color: '#334155' }],
        [undefined, { align: 'left' }, { color: '#334155' }],
      ],
    },
  ];

  const newBlocks: DocxBuildBlock[] = [
    {
      kind: 'heading1',
      text: 'NASKAH UJI PERUBAHAN GAYA & FORMAT TANPA UBAH TEKS',
      style: { bold: true, fontSizePt: 15, align: 'center', color: '#1E3A8A' },
    },
    {
      kind: 'paragraph',
      text: 'Seluruh isi kalimat pada kedua berkas ini 100% identik. Coba beralih antara mode "Teks, Gaya & Gambar" dan "Teks Saja" untuk melihat deteksi format serta notifikasi pintasan mode.',
      style: { fontSizePt: 11, color: '#334155' },
    },
    { kind: 'heading2', text: '1. Gaya Paragraf Penuh (Tebal, Miring, Garis Bawah & Coret)' },
    {
      kind: 'paragraph',
      text: 'Klausul ini menegaskan bahwa seluruh ketentuan sanksi keterlambatan tetap mengacu pada lampiran tarif yang disahkan bersama.',
      style: { bold: true, italic: true, underline: true, fontSizePt: 11, color: '#0F172A' },
    },
    {
      kind: 'paragraph',
      text: 'Ketentuan transisi sementara berlaku sejak tanggal penandatanganan hingga sistem migrasi dinyatakan selesai.',
      style: { strike: true, fontSizePt: 11, color: '#64748B' },
    },
    { kind: 'heading2', text: '2. Warna, Sorotan, Jenis Font, Ukuran & Perataan' },
    {
      kind: 'paragraph',
      text: 'PERHATIAN: Dokumen ini bersifat rahasia internal dan tidak boleh digandakan tanpa izin tertulis.',
      style: {
        bold: true,
        fontFamily: 'Georgia',
        fontSizePt: 12,
        color: '#B91C1C',
        highlight: 'yellow',
        align: 'center',
      },
    },
    { kind: 'heading2', text: '3. Format Parsial pada Sebagian Kata dalam Paragraf' },
    {
      kind: 'paragraph',
      runs: [
        { text: 'Batas waktu pelaporan insiden keamanan ditetapkan paling lambat ' },
        {
          text: '24 jam kalender',
          style: { bold: true, color: '#B91C1C', highlight: 'yellow' },
        },
        { text: ' setelah kejadian pertama kali teridentifikasi oleh tim pemantauan.' },
      ],
    },
    { kind: 'heading2', text: '4. Perubahan Gaya Sel di Dalam Tabel' },
    {
      kind: 'table',
      tableRows: [
        ['Komponen', 'Nilai Kontrak', 'Status Persetujuan'],
        ['Lisensi Tahunan', 'Rp 120.000.000', 'Menunggu Review'],
        ['Dukungan 24/7', 'Rp 45.000.000', 'Disetujui'],
      ],
      tableCellStyles: [
        [{ bold: true }, { bold: true }, { bold: true }],
        [undefined, { bold: true, align: 'right' }, { italic: true, color: '#B45309', highlight: 'yellow' }],
        [undefined, { bold: true, align: 'right' }, { bold: true, color: '#047857' }],
      ],
    },
  ];

  return { oldBlocks, newBlocks };
}

function createSopBlocks(): { oldBlocks: DocxBuildBlock[]; newBlocks: DocxBuildBlock[] } {
  const oldBlocks: DocxBuildBlock[] = [
    { kind: 'heading1', text: 'KEBIJAKAN KEAMANAN INFORMASI & PROSEDUR PENANGANAN INSIDEN' },
    { kind: 'paragraph', text: 'Kode Dokumen: SOP-SEC-014 · Versi 2.1 · Berlaku Efektif: Januari 2025' },
    { kind: 'heading2', text: '1. Tujuan dan Ruang Lingkup' },
    {
      kind: 'paragraph',
      text: 'Prosedur ini menetapkan standar minimum pengelolaan akses, enkripsi dokumen, dan respons insiden untuk seluruh karyawan serta kontraktor di lingkungan internal perusahaan.',
    },
    { kind: 'heading2', text: '2. Pengendalian Akses dan Otentikasi' },
    {
      kind: 'list',
      text: 'Kata sandi akun korporat wajib memiliki panjang minimal 10 karakter dan diperbarui setiap 90 hari.',
    },
    {
      kind: 'list',
      text: 'Otentikasi multi-faktor (MFA) diwajibkan untuk akses VPN dan portal administrasi server.',
    },
    {
      kind: 'list',
      text: 'Hak akses karyawan yang mengundurkan diri harus dicabut maksimal dalam 3 hari kerja.',
    },
    {
      kind: 'list',
      text: 'Token akses sementara dicatat secara manual dalam buku log ruang server.',
    },
    { kind: 'heading2', text: '3. Klasifikasi dan Penyimpanan Dokumen Rahasia' },
    {
      kind: 'paragraph',
      text: 'Dokumen kontrak hukum, data penggajian, dan laporan audit internal dilarang diunggah ke layanan pihak ketiga publik tanpa persetujuan divisi TI.',
    },
    {
      kind: 'paragraph',
      text: 'Pemrosesan perbandingan naskah kontrak sensitif disarankan dilakukan pada perangkat lokal tanpa transmisi internet.',
    },
    { kind: 'heading2', text: '4. Matriks Eskalasi Insiden' },
    {
      kind: 'table',
      tableRows: [
        ['Kategori', 'Dampak', 'Penanggung Jawab', 'Batas Pelaporan'],
        ['Kebocoran Data', 'Kritis', 'CISO & Tim Legal', '12 Jam'],
        ['Gangguan Layanan', 'Tinggi', 'Kepala Infrastruktur', '4 Jam'],
        ['Phishing Internal', 'Sedang', 'Tim SOC', '24\tJam'],
        ['Kehilangan Perangkat Lama', 'Rendah', 'Helpdesk TI', '48 Jam'],
      ],
      tableCellStyles: [
        [{ bold: true }, { bold: true }, { bold: true }, { bold: true }],
        [undefined, { color: '#334155' }, undefined, undefined],
        [undefined, undefined, undefined, undefined],
        [undefined, undefined, undefined, undefined],
        [undefined, undefined, undefined, undefined],
      ],
    },
    { kind: 'heading2', text: '5. Audit Kepatuhan Berkala' },
    {
      kind: 'paragraph',
      text: 'Evaluasi kepatuhan terhadap kebijakan ini dilaksanakan satu kali setiap tahun oleh tim audit internal.',
    },
    {
      kind: 'paragraph',
      text: 'Temuan audit wajib ditindaklanjuti dengan rencana mitigasi tertulis dalam waktu 30 hari kerja.',
    },
  ];

  const newBlocks: DocxBuildBlock[] = [
    { kind: 'heading1', text: 'KEBIJAKAN KEAMANAN INFORMASI & PROSEDUR PENANGANAN INSIDEN' },
    { kind: 'paragraph', text: 'Kode Dokumen: SOP-SEC-014 · Versi 3.0 · Berlaku Efektif: November 2026' },
    { kind: 'heading2', text: '1. Tujuan dan Ruang Lingkup' },
    {
      kind: 'paragraph',
      text: 'Prosedur ini menetapkan standar minimum pengelolaan akses zero-trust, enkripsi dokumen end-to-end, dan respons insiden untuk seluruh karyawan, mitra vendor, serta kontraktor perusahaan.',
    },
    { kind: 'heading2', text: '2. Pengendalian Akses dan Otentikasi' },
    {
      kind: 'list',
      text: 'Kata sandi akun korporat wajib memiliki panjang minimal 14 karakter atau menggunakan kunci sandi perangkat keras (FIDO2/Passkey).',
    },
    {
      kind: 'list',
      text: 'Otentikasi multi-faktor (MFA) berbasis aplikasi atau token perangkat keras diwajibkan untuk seluruh layanan korporat termasuk email, VPN, dan repositori dokumen.',
    },
    {
      kind: 'list',
      text: 'Hak akses karyawan yang mengundurkan diri atau berpindah divisi harus dicabut secara otomatis maksimal dalam 4 jam setelah pemberitahuan HR.',
    },
    {
      kind: 'list',
      text: 'Sesi akses istimewa (privileged session) direkam otomatis dan ditinjau mingguan oleh tim keamanan.',
    },
    { kind: 'heading2', text: '3. Klasifikasi dan Pemrosesan Dokumen Offline' },
    {
      kind: 'paragraph',
      text: 'Dokumen kontrak hukum, data penggajian, dan laporan audit internal dilarang keras diunggah ke layanan awan publik yang belum tersertifikasi ISO 27001.',
    },
    {
      kind: 'paragraph',
      text: 'Pemrosesan perbandingan naskah kontrak sensitif wajib menggunakan perangkat lunak yang berjalan 100% secara offline di perangkat lokal tanpa transmisi internet.',
    },
    {
      kind: 'paragraph',
      text: 'Hasil ekspor laporan perbandingan dalam format PDF wajib diberi penandaan klasifikasi "Rahasia Internal" sebelum didistribusikan kepada pimpinan.',
    },
    { kind: 'heading2', text: '4. Matriks Eskalasi Insiden' },
    {
      kind: 'table',
      tableRows: [
        ['Kategori', 'Dampak', 'Penanggung Jawab', 'Batas Pelaporan'],
        ['Kebocoran Data', 'Kritis', 'CISO, DPO & Tim Legal', '2 Jam'],
        ['Gangguan Layanan', 'Tinggi', 'Kepala Infrastruktur', '1 Jam'],
        ['Phishing Internal', 'Sedang', 'Tim SOC', '6  Jam'],
        ['Akses Tidak Sah', 'Kritis', 'Tim SOC & CISO', '1 Jam'],
        ['Ransomware / Enkripsi Liar', 'Kritis', 'CSIRT & Direksi', '30 Menit'],
      ],
      tableCellStyles: [
        [{ bold: true }, { bold: true }, { bold: true }, { bold: true }],
        [undefined, { bold: true, color: '#B91C1C', highlight: 'yellow' }, undefined, { bold: true }],
        [undefined, undefined, undefined, undefined],
        [undefined, undefined, undefined, undefined],
        [undefined, { bold: true, color: '#B91C1C' }, undefined, { bold: true }],
        [undefined, { bold: true, color: '#B91C1C' }, undefined, { bold: true }],
      ],
    },
    { kind: 'heading2', text: '5. Audit Kepatuhan Berkala' },
    {
      kind: 'paragraph',
      text: 'Evaluasi kepatuhan terhadap kebijakan ini dilaksanakan dua kali setiap tahun (per semester) oleh tim audit internal serta satu kali uji penetrasi independen.',
    },
    {
      kind: 'paragraph',
      text: 'Temuan audit kritis wajib ditindaklanjuti dengan rencana mitigasi tertulis dalam waktu 7 hari kerja, dan temuan umum dalam waktu 14 hari kerja.',
    },
  ];

  return { oldBlocks, newBlocks };
}

function createIdenticalBlocks(): { oldBlocks: DocxBuildBlock[]; newBlocks: DocxBuildBlock[] } {
  const sharedBlocks: DocxBuildBlock[] = [
    {
      kind: 'heading1',
      text: 'BERITA ACARA SERAH TERIMA DOKUMEN FINAL (IDENTIK)',
      style: { bold: true, fontSizePt: 14, align: 'center', color: '#0F172A' },
    },
    {
      kind: 'paragraph',
      text: 'Nomor: 099/BAST-FIN/XI/2026 — Kedua berkas ini memiliki teks, tabel, gaya penulisan, dan diagram yang 100% identik.',
      style: { fontSizePt: 11, color: '#334155' },
    },
    { kind: 'heading2', text: '1. Ringkasan Verifikasi' },
    {
      kind: 'paragraph',
      runs: [
        { text: 'Dokumen final telah ditandatangani secara sah dan disimpan dengan status ' },
        { text: 'TERVERIFIKASI IDENTIK', style: { bold: true, color: '#047857' } },
        { text: ' tanpa revisi lanjutan.' },
      ],
    },
    {
      kind: 'image',
      image: {
        fileName: 'diagram-arsitektur-final.svg',
        altText: 'Diagram Topologi Infrastruktur Final',
        bytes: createTopologyDiagramSvg('rev2'),
      },
    },
    { kind: 'heading2', text: '2. Daftar Lampiran Terverifikasi' },
    {
      kind: 'table',
      tableRows: [
        ['Kode Lampiran', 'Nama Berkas', 'Status'],
        ['LAMP-01', 'Spesifikasi Teknis Infrastruktur', 'Sama Persis'],
        ['LAMP-02', 'Matriks Tingkat Layanan (SLA)', 'Sama Persis'],
      ],
      tableCellStyles: [
        [{ bold: true }, { bold: true }, { bold: true }],
        [undefined, undefined, { bold: true, color: '#047857' }],
        [undefined, undefined, { bold: true, color: '#047857' }],
      ],
    },
    {
      kind: 'list',
      text: 'Pemeriksaan mode Teks Saja dan mode Teks, Gaya & Gambar keduanya harus menampilkan 0 perubahan.',
    },
  ];

  return {
    oldBlocks: sharedBlocks,
    newBlocks: sharedBlocks,
  };
}

function createLargeScaleBlocks(): { oldBlocks: DocxBuildBlock[]; newBlocks: DocxBuildBlock[] } {
  const oldBlocks: DocxBuildBlock[] = [
    { kind: 'heading1', text: 'LAPORAN AUDIT OPERASIONAL & KEPATUHAN SISTEM SKALA BESAR' },
    {
      kind: 'paragraph',
      text: 'Dokumen pengujian beban tinggi terdiri dari 20 bab dan 2.000 paragraf operasional terstruktur untuk menguji kinerja algoritma Patience/Myers serta perenderan gulir virtual.',
    },
  ];
  const newBlocks: DocxBuildBlock[] = [
    { kind: 'heading1', text: 'LAPORAN AUDIT OPERASIONAL & KEPATUHAN SISTEM SKALA BESAR' },
    {
      kind: 'paragraph',
      text: 'Dokumen pengujian beban tinggi edisi final 2026 terdiri dari 20 bab dan 2.000+ paragraf operasional terstruktur untuk menguji kinerja algoritma Patience/Myers serta perenderan gulir virtual secara instan.',
    },
  ];

  const topics = [
    'Tata Kelola Infrastruktur Data',
    'Manajemen Kapasitas Jaringan Inti',
    'Kepatuhan Perlindungan Data Pribadi',
    'Keandalan Pusat Data Cadangan',
    'Audit Akses Identitas dan Hak Istimewa',
    'Pengelolaan Perubahan Perangkat Lunak',
    'Pemantauan Anomali Transaksi Harian',
    'Retensi Arsip dan Penghapusan Aman',
    'Kesiapan Pemulihan Bencana Regional',
    'Evaluasi Kinerja Mitra Pemasok',
  ];

  let globalCounter = 1;
  for (let chapter = 1; chapter <= 20; chapter++) {
    const topic = topics[(chapter - 1) % topics.length];
    const heading = `Bab ${chapter}: ${topic} — Evaluasi Unit Regional ${chapter}`;
    oldBlocks.push({ kind: 'heading2', text: heading });
    newBlocks.push({ kind: 'heading2', text: heading });

    for (let item = 1; item <= 99; item++) {
      const idCode = `AUD-${String(chapter).padStart(2, '0')}-${String(item).padStart(3, '0')}`;
      const baseText = `Klausul ${idCode}: Pemeriksaan berkala pada subsistem ${topic.toLowerCase()} menunjukkan tingkat kepatuhan operasional sebesar 98.${(item % 9) + 1}% dengan waktu respons rata-rata ${12 + (item % 15)} milidetik pada siklus audit ke-${globalCounter}.`;

      if (item === 22) {
        oldBlocks.push({ kind: 'paragraph', text: baseText });
        newBlocks.push({
          kind: 'paragraph',
          text: `Klausul ${idCode}: Pemeriksaan berkala pada subsistem ${topic.toLowerCase()} menunjukkan peningkatan tingkat kepatuhan operasional menjadi 99.6% dengan waktu respons rata-rata ${8 + (item % 7)} milidetik serta verifikasi enkripsi lokal pada siklus audit ke-${globalCounter}.`,
        });
      } else if (item === 48) {
        oldBlocks.push({
          kind: 'paragraph',
          text: `Klausul ${idCode} (Prosedur Lama): Pengiriman log audit dilakukan melalui media penyimpanan eksternal secara manual setiap akhir bulan ke kantor pusat.`,
        });
      } else if (item === 73) {
        oldBlocks.push({ kind: 'paragraph', text: baseText });
        newBlocks.push({ kind: 'paragraph', text: baseText });
        newBlocks.push({
          kind: 'paragraph',
          text: `Klausul Tambahan ${idCode}-B: Penambahan verifikasi tanda tangan digital otomatis untuk seluruh dokumen hasil audit bab ${chapter} sesuai standar terbaru tahun 2026.`,
        });
      } else if (item === 90 && chapter % 5 === 0) {
        oldBlocks.push({
          kind: 'table',
          tableRows: [
            ['Indikator Bab ' + chapter, 'Target 2025', 'Realisasi', 'Status'],
            ['Ketersediaan Sistem', '99,5%', '99,6%', 'Tercapai'],
            ['Kecepatan Pemulihan', '4 Jam', '3,5 Jam', 'Tercapai'],
          ],
        });
        newBlocks.push({
          kind: 'table',
          tableRows: [
            ['Indikator Bab ' + chapter, 'Target 2026', 'Realisasi', 'Status'],
            ['Ketersediaan Sistem', '99,9%', '99,94%', 'Tercapai'],
            ['Kecepatan Pemulihan', '1 Jam', '42 Menit', 'Melampaui'],
            ['Enkripsi Data Lokal', 'AES-256', 'AES-256', 'Baru'],
          ],
        });
      } else {
        oldBlocks.push({ kind: 'paragraph', text: baseText });
        newBlocks.push({ kind: 'paragraph', text: baseText });
      }
      globalCounter++;
    }
  }

  return { oldBlocks, newBlocks };
}

function buildSamplePdfBuffer(variant: 'v1' | 'v2'): ArrayBuffer {
  const doc = new jsPDF({ unit: 'pt', format: 'a4' });
  const isV2 = variant === 'v2';

  doc.setProperties({
    title: isV2
      ? 'Addendum Kontrak Pengadaan Perangkat Jaringan (Revisi 2)'
      : 'Addendum Kontrak Pengadaan Perangkat Jaringan (Versi 1)',
    author: isV2 ? 'Divisi Legal & Pengadaan' : 'Divisi Pengadaan',
  });

  // Page 1
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(16);
  doc.text('ADDENDUM KONTRAK PENGADAAN PERANGKAT JARINGAN', 48, 60);

  doc.setFont('helvetica', 'normal');
  doc.setFontSize(11);
  doc.text(
    isV2
      ? 'Nomor: 108/ADD-PRK/XI/2026 — Berlaku efektif mulai 1 Desember 2026 antara PT Sinar Jaringan dan PT Mitra Nusantara.'
      : 'Nomor: 108/ADD-PRK/X/2025 — Berlaku efektif mulai 1 November 2025 antara PT Sinar Jaringan dan PT Mitra Nusantara.',
    48,
    92,
    { maxWidth: 495 },
  );

  doc.setFont('helvetica', 'bold');
  doc.setFontSize(13);
  doc.text('1. Ruang Lingkup Pembaruan', 48, 140);

  doc.setFont('helvetica', 'normal');
  doc.setFontSize(11);
  doc.text(
    isV2
      ? 'Pihak Kedua wajib memasok perangkat router inti generasi terbaru, lisensi pemantauan 24/7, serta layanan instalasi penuh di kantor pusat Jakarta dan cabang Surabaya.'
      : 'Pihak Kedua wajib memasok perangkat router inti standar, lisensi pemantauan jam kerja, serta layanan instalasi di kantor pusat Jakarta.',
    48,
    164,
    { maxWidth: 495 },
  );

  doc.text(
    isV2
      ? '- Garansi penggantian perangkat rusak (NBD replacement) berlaku selama 36 bulan kalender.'
      : '- Garansi penggantian perangkat rusak berlaku selama 12 bulan kalender.',
    54,
    210,
  );
  doc.text(
    isV2
      ? '- Waktu pengiriman maksimal 10 hari kerja sejak surat pesanan diterima secara resmi.'
      : '- Waktu pengiriman maksimal 21 hari kerja sejak surat pesanan diterima.',
    54,
    230,
  );
  if (isV2) {
    doc.text(
      '- Pelatihan operasional untuk 6 teknisi internal dilaksanakan tanpa biaya tambahan.',
      54,
      250,
    );
  }

  doc.setFont('helvetica', 'bold');
  doc.setFontSize(13);
  doc.text('2. Rincian Biaya dan Jadwal Pengiriman', 48, 294);

  const tableRows = isV2
    ? [
        ['Komponen', 'Jumlah', 'Harga Satuan', 'Subtotal'],
        ['Router Inti X9', '4 Unit', 'Rp 32.000.000', 'Rp 128.000.000'],
        ['Switch Distribusi', '8 Unit', 'Rp 14.500.000', 'Rp 116.000.000'],
        ['Lisensi Monitoring', '1 Paket', 'Rp 24.000.000', 'Rp 24.000.000'],
        ['Dukungan 24/7', '1 Tahun', 'Rp 18.000.000', 'Rp 18.000.000'],
      ]
    : [
        ['Komponen', 'Jumlah', 'Harga Satuan', 'Subtotal'],
        ['Router Inti X9', '2 Unit', 'Rp 35.000.000', 'Rp 70.000.000'],
        ['Switch Distribusi', '6 Unit', 'Rp 14.500.000', 'Rp 87.000.000'],
        ['Lisensi Monitoring', '1 Paket', 'Rp 18.000.000', 'Rp 18.000.000'],
      ];

  let y = 324;
  const colX = [48, 210, 310, 430];
  for (let r = 0; r < tableRows.length; r++) {
    doc.setFont('helvetica', r === 0 ? 'bold' : 'normal');
    doc.setFontSize(10.5);
    const row = tableRows[r];
    for (let c = 0; c < row.length; c++) {
      doc.text(row[c], colX[c], y);
    }
    y += 20;
  }

  // Page 2
  doc.addPage();
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(13);
  doc.text('3. Ketentuan Pembayaran dan Penutup', 48, 60);

  doc.setFont('helvetica', 'normal');
  doc.setFontSize(11);
  doc.text(
    isV2
      ? 'Pembayaran dilakukan dalam dua termin sebesar 40% saat berita acara penerimaan barang dan 60% setelah uji fungsi dinyatakan lulus penuh.'
      : 'Pembayaran dilakukan sekaligus 100% dalam waktu 14 hari kerja setelah barang diterima di gudang Pihak Pertama.',
    48,
    86,
    { maxWidth: 495 },
  );

  doc.text(
    'Ketentuan lain dalam Perjanjian Induk yang tidak diubah secara tegas dalam Addendum ini tetap berlaku dan mengikat kedua belah pihak.',
    48,
    136,
    { maxWidth: 495 },
  );

  return doc.output('arraybuffer');
}

function buildPresetBlocks(presetId: Exclude<SamplePresetId, 'pdf-kontrak'>): {
  oldBlocks: DocxBuildBlock[];
  newBlocks: DocxBuildBlock[];
} {
  switch (presetId) {
    case 'pks':
      return createPksBlocks();
    case 'whitespace':
      return createWhitespacePrecisionBlocks();
    case 'style-only':
      return createStyleOnlyBlocks();
    case 'sop':
      return createSopBlocks();
    case 'identical':
      return createIdenticalBlocks();
    case 'large':
      return createLargeScaleBlocks();
  }
}

export function generateSampleDocxPair(presetId: SamplePresetMeta['id']): {
  meta: SamplePresetMeta;
  oldBuffer: ArrayBuffer;
  newBuffer: ArrayBuffer;
} {
  const meta = SAMPLE_PRESETS.find((p) => p.id === presetId) ?? SAMPLE_PRESETS[0];

  if (meta.id === 'pdf-kontrak') {
    return {
      meta,
      oldBuffer: buildSamplePdfBuffer('v1'),
      newBuffer: buildSamplePdfBuffer('v2'),
    };
  }

  const { oldBlocks, newBlocks } = buildPresetBlocks(meta.id);

  const oldU8 = buildDocxBuffer(oldBlocks, {
    title: `${meta.title} (Asli)`,
    creator: 'Divisi Operasional',
    modified: '2025-10-15T09:00:00Z',
  });
  const newU8 = buildDocxBuffer(newBlocks, {
    title: `${meta.title} (Revisi)`,
    creator: 'Divisi Legal & Kepatuhan',
    modified: '2026-11-25T14:30:00Z',
  });

  const oldBuffer = new Uint8Array(oldU8).buffer;
  const newBuffer = new Uint8Array(newU8).buffer;

  return { meta, oldBuffer, newBuffer };
}
