import { buildDocxBuffer, type DocxBuildBlock } from './docxParser';

export interface SamplePresetMeta {
  id: 'pks' | 'sop' | 'large';
  title: string;
  subtitle: string;
  originalName: string;
  revisedName: string;
  scaleLabel: string;
}

export const SAMPLE_PRESETS: SamplePresetMeta[] = [
  {
    id: 'pks',
    title: 'Perjanjian Kerja Sama (PKS) Layanan Cloud',
    subtitle: 'Revisi pasal kerahasiaan, tabel SLA, penekanan format, dan diagram arsitektur.',
    originalName: 'PKS-Infrastruktur-Rev1.docx',
    revisedName: 'PKS-Infrastruktur-Rev2.docx',
    scaleLabel: '25 bagian · Tabel, gaya & gambar',
  },
  {
    id: 'sop',
    title: 'Kebijakan Keamanan Informasi & SOP Insiden',
    subtitle: 'Pembaruan standar enkripsi, daftar pemeriksaan audit, dan waktu tanggap insiden.',
    originalName: 'SOP-Keamanan-v2.1.docx',
    revisedName: 'SOP-Keamanan-v3.0.docx',
    scaleLabel: '22 bagian · Termasuk daftar',
  },
  {
    id: 'large',
    title: 'Dokumen Skala Besar (2.000 Paragraf)',
    subtitle: 'Uji kecepatan pemrosesan dokumen ratusan halaman dan gulir virtual secara instan.',
    originalName: 'Laporan-Audit-2025-Draft.docx',
    revisedName: 'Laporan-Audit-2026-Final.docx',
    scaleLabel: '2.000 paragraf · 20 bab',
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
        ['Tinggi (P2)', '2 Jam', '8 Jam', '2% Biaya Bulanan'],
        ['Normal (P3)', '1 Hari Kerja', '3 Hari Kerja', 'Tidak Ada'],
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
      text: 'Pembayaran wajib dilakukan oleh PIHAK KEDUA selambat-lambatnya 14 (empat belas) hari kalender sejak tanggal tagihan diterima secara sah.',
    },
    {
      kind: 'paragraph',
      text: 'Keterlambatan pembayaran dikenakan denda administrasi sebesar 0,2% per hari keterlambatan dari nilai tagihan yang belum dibayarkan.',
    },
    { kind: 'heading2', text: 'Pasal 4 — Kerahasiaan dan Perlindungan Data' },
    {
      kind: 'paragraph',
      text: 'Seluruh data transaksi, informasi pelanggan, dan konfigurasi sistem yang dipertukarkan selama masa perjanjian bersifat rahasia dan tidak boleh diungkapkan kepada pihak ketiga tanpa persetujuan tertulis.',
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
        ['Kritis (P1)', '15 Menit', '2 Jam', '10% Biaya Bulanan'],
        ['Tinggi (P2)', '1 Jam', '4 Jam', '5% Biaya Bulanan'],
        ['Normal (P3)', '4 Jam Kerja', '2 Hari Kerja', '1% Biaya Bulanan'],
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
      text: 'Pembayaran wajib dilakukan oleh PIHAK KEDUA selambat-lambatnya 30 (tiga puluh) hari kalender sejak tanggal tagihan dan faktur pajak lengkap diterima secara sah.',
    },
    { kind: 'heading2', text: 'Pasal 4 — Kerahasiaan dan Perlindungan Data Pribadi' },
    {
      kind: 'paragraph',
      text: 'Seluruh data transaksi, informasi pelanggan, dan konfigurasi sistem yang dipertukarkan selama masa perjanjian bersifat rahasia, tunduk pada Undang-Undang Nomor 27 Tahun 2022 tentang Pelindungan Data Pribadi (UU PDP), dan tidak boleh diungkapkan kepada pihak ketiga tanpa persetujuan tertulis.',
    },
    {
      kind: 'paragraph',
      text: 'Dalam hal terjadi insiden keamanan data, PIHAK PERTAMA wajib mengirimkan notifikasi tertulis kepada PIHAK KEDUA selambat-lambatnya dalam waktu 24 (dua puluh empat) jam sejak insiden terdeteksi.',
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
        ['Phishing Internal', 'Sedang', 'Tim SOC', '24 Jam'],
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
        ['Phishing Internal', 'Sedang', 'Tim SOC', '6 Jam'],
        ['Akses Tidak Sah', 'Kritis', 'Tim SOC & CISO', '1 Jam'],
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
        // Modified paragraph
        oldBlocks.push({ kind: 'paragraph', text: baseText });
        newBlocks.push({
          kind: 'paragraph',
          text: `Klausul ${idCode}: Pemeriksaan berkala pada subsistem ${topic.toLowerCase()} menunjukkan peningkatan tingkat kepatuhan operasional menjadi 99.6% dengan waktu respons rata-rata ${8 + (item % 7)} milidetik serta verifikasi enkripsi lokal pada siklus audit ke-${globalCounter}.`,
        });
      } else if (item === 48) {
        // Deleted in new version
        oldBlocks.push({
          kind: 'paragraph',
          text: `Klausul ${idCode} (Prosedur Lama): Pengiriman log audit dilakukan melalui media penyimpanan eksternal secara manual setiap akhir bulan ke kantor pusat.`,
        });
      } else if (item === 73) {
        // Keep base and insert a new paragraph right after
        oldBlocks.push({ kind: 'paragraph', text: baseText });
        newBlocks.push({ kind: 'paragraph', text: baseText });
        newBlocks.push({
          kind: 'paragraph',
          text: `Klausul Tambahan ${idCode}-B: Penambahan verifikasi tanda tangan digital otomatis untuk seluruh dokumen hasil audit bab ${chapter} sesuai standar terbaru tahun 2026.`,
        });
      } else if (item === 90 && chapter % 5 === 0) {
        // Table block with a cell update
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

export function generateSampleDocxPair(presetId: SamplePresetMeta['id']): {
  meta: SamplePresetMeta;
  oldBuffer: ArrayBuffer;
  newBuffer: ArrayBuffer;
} {
  const meta = SAMPLE_PRESETS.find((p) => p.id === presetId) ?? SAMPLE_PRESETS[0];
  const { oldBlocks, newBlocks } =
    presetId === 'pks'
      ? createPksBlocks()
      : presetId === 'sop'
        ? createSopBlocks()
        : createLargeScaleBlocks();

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

  // Return clean standalone ArrayBuffers
  const oldBuffer = new Uint8Array(oldU8).buffer;
  const newBuffer = new Uint8Array(newU8).buffer;

  return { meta, oldBuffer, newBuffer };
}
