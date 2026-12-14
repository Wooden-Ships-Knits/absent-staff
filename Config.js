// ═══════════════════════════════════════════════════════════════════════
// CONFIG.JS — Konfigurasi global dan mapping kolom sheet
//
// Semua nilai di file ini hanya bisa diubah lewat kode + deploy. File
// Settings terpisah (Google Sheets) tidak dibaca lagi sejak 14 Des 2026:
// isinya bisa diubah siapa saja yang punya link, termasuk ADMIN_EMAILS.
// ═══════════════════════════════════════════════════════════════════════

var CONFIG = {
  SHEET_MASTER : 'Master_Data',
  DIVISI        : ['STAFF - TESTING'],

  NAMA_INSTANSI   : 'PT InFashion',
  TIMEZONE        : 'Asia/Makassar', // WITA (UTC+8)

  DAYS_HOUR : {
    REGULAR_DAYS : 7,   // Jam kerja normal per hari (senin–jumat)
    SATURDAY     : 5    // Jam kerja normal hari sabtu
  },

  // Setelah mengubah daftar ini dan deploy, jalankan perbaruiEditorAdmin dari
  // editor Apps Script di tiap spreadsheet supaya admin baru masuk ke proteksi.
  ADMIN_EMAILS : [
    'wsabsent@gmail.com',
    'hrd@pt-infashion.com'
  ],

  // Menit setelah jam pulang sampai baris terkunci untuk staf.
  SELISIH_MENIT_LOCK : 120,

  // ── Notifikasi "belum isi masuk" ──────────────────────────────────
  // Tujuan email summary staff yang belum absen masuk.
  // EMAIL_HR  : penerima utama. Untuk divisi yang punya email khusus → di-Cc;
  //             untuk divisi yang TIDAK terdaftar di EMAIL_DIVISI → jadi To.
  // EMAIL_DIVISI : map nama divisi → daftar email (To). Divisi yang tidak ada
  //             di sini tetap dikirim, tapi hanya ke EMAIL_HR.
  // PENTING: key harus PERSIS sama dengan nama di CONFIG.DIVISI (lihat deploy.sh).
  EMAIL_HR     : ['hrd@pt-infashion.com'],
  EMAIL_DIVISI : {
    'IF - STAFF - PPIC': ['ppic@pt-infashion.com'],
    'IF - STAFF - WEB' : ['web@pt-infashion.com'],
    'IF - STAFF - R&D' : ['dev@pt-infashion.com']
  },

  // Jam (0–23) & menit (0–59) menjalankan checker belum-isi-masuk.
  // Menit memakai .nearMinute() — Google tetap menjalankan dalam jendela
  // ±15 menit, jadi tidak presisi ke detik.
  JAM_CEK_MASUK   : 8,
  MENIT_CEK_MASUK : 30
};

// ── Mapping kolom sheet (1-indexed) ───────────────────────────────────
// A=1  Tanggal           → terkunci (diisi otomatis)
// B=2  Hari              → terkunci (diisi otomatis)
// C=3  Nama              → terkunci (diisi dari Master_Data)
// D=4  Email             → terkunci (diisi dari Master_Data)
// E=5  Status ▾          → editable staf (dropdown)
// F=6  Masuk             → editable staf (HH:mm)
// G=7  Ist. Pertama Mulai   → editable staf (HH:mm, opsional)
// H=8  Ist. Pertama Selesai → editable staf (HH:mm, opsional)
// I=9  Ist. Kedua Mulai     → editable staf (HH:mm, opsional)
// J=10 Ist. Kedua Selesai   → editable staf (HH:mm, opsional)
// K=11 Pulang            → editable staf (HH:mm)
// L=12 Jam Efektif       → formula otomatis (terkunci)
// M=13 Regular Hours     → formula otomatis (terkunci)
// N=14 OT 1              → formula otomatis (terkunci)
// O=15 OT 2              → formula otomatis (terkunci)
// P=16 NOTE              → editable admin only (dropdown)
// Q=17 SUNDAY/RED DAY    → editable admin only (dropdown)
// R=18 KETERANGAN        → editable staf (teks bebas, diisi saat tidak hadir)
// S=19 PLAN              → diisi staf "HH:MM - HH:MM"; terkunci setelah jam masuk terisi
// T=20 DEVICE STATUS        → editable staf (UPC/PC ON saat masuk, OFF saat pulang)
// U=21 CATATAN TELAT        → editable staf (alasan telat masuk)
// V=22 CATATAN PULANG AWAL  → editable staf (alasan pulang lebih awal)
//
// MENGUBAH POSISI / MENAMBAH KOLOM: ubah COL_* + TOTAL_COL di bawah, lalu
// HEADER_ABSENSI & LEBAR_KOLOM_ABSENSI. Rumus, validasi, warna, proteksi,
// template rekap, dan Tarik Data mengambil huruf/lebar kolom dari konstanta
// ini. Sheet bulan yang sudah ada TIDAK ikut dimigrasi — datanya tetap di
// posisi lama.

const TOTAL_COL       = 22; // Jumlah kolom total (A sampai V)

const COL_TANGGAL     = 1;  // A
const COL_HARI        = 2;  // B
const COL_NAMA        = 3;  // C
const COL_EMAIL       = 4;  // D
const COL_STATUS      = 5;  // E — awal kolom editable staf
const COL_MASUK       = 6;  // F
const COL_IST1_M      = 7;  // G
const COL_IST1_S      = 8;  // H
const COL_IST2_M      = 9;  // I
const COL_IST2_S      = 10; // J
const COL_PULANG      = 11; // K
const COL_EFEKTIF     = 12; // L — formula, terkunci
const COL_REGULAR_JAM = 13; // M — formula, terkunci
const COL_OT1         = 14; // N — formula, terkunci
const COL_OT2         = 15; // O — formula, terkunci
const COL_NOTE        = 16; // P — admin only
const COL_SUNDAY      = 17; // Q — admin only
const COL_KETERANGAN  = 18; // R — editable staf (keterangan tidak hadir)
const COL_PLAN        = 19; // S — plan jam kerja "HH:MM - HH:MM", diisi staf; terkunci setelah jam masuk terisi
const COL_DEVICE       = 20; // T — editable staf (UPC/PC status masuk/pulang)
const COL_TELAT        = 21; // U — editable staf (alasan telat masuk)
const COL_PULANG_AWAL  = 22; // V — editable staf (alasan pulang lebih awal)

// Batas kolom yang boleh diedit staf (E–V)
// Kolom L (COL_EFEKTIF) dikecualikan lewat guard di onEdit
// Kolom P–Q (NOTE, SUNDAY) dikecualikan lewat guard di onEdit
const COL_EDIT_START = COL_STATUS;      // E = 5
const COL_EDIT_END   = COL_PULANG_AWAL; // V = 22

// ── _lebarKolom — Jumlah kolom dari `dari` s/d `sampai` (inklusif) ─────
// Dipakai di mana pun kode butuh lebar blok kolom (warna, proteksi, format),
// supaya lebar ikut berubah otomatis kalau posisi COL_* di atas digeser.
// Contoh: _lebarKolom(COL_STATUS, COL_PULANG) = 7 (E:K).
function _lebarKolom(dari, sampai) {
  return sampai - dari + 1;
}

// ── Struktur sheet absensi — header baris 3 & lebar kolom ─────────────
// SATU sumber untuk:
//   - _tulisStrukturSheetAbsensi() (Setup.js) — dipakai buatSheetBulanBaru,
//     appendBesok lintas bulan, dan generateFullMonth
//   - _isSheetAbsensi() (Append.js) — mengenali sheet absensi lewat teks
//     header kolom Tanggal & Nama
// Elemen ke-i = kolom ke-(i+1). Urutan HARUS sama persis dengan COL_* di atas.
// Format: [teks header, warna latar, warna teks].
const HEADER_ABSENSI = [
  ['Tanggal',                           '#1D9E75', '#FFFFFF'], // A
  ['Hari',                              '#1D9E75', '#FFFFFF'], // B
  ['Nama',                              '#1D9E75', '#FFFFFF'], // C
  ['Email',                             '#1D9E75', '#FFFFFF'], // D
  ['Status ▾',                          '#E1F5EE', '#085041'], // E
  ['Masuk',                             '#E1F5EE', '#085041'], // F
  ['Ist. Pertama\nMulai',               '#E1F5EE', '#085041'], // G
  ['Ist. Pertama\nSelesai',             '#E1F5EE', '#085041'], // H
  ['Ist. Kedua\nMulai',                 '#E1F5EE', '#085041'], // I
  ['Ist. Kedua\nSelesai',               '#E1F5EE', '#085041'], // J
  ['Pulang',                            '#E1F5EE', '#085041'], // K
  ['Jam Efektif 🔒',                    '#1D9E75', '#FFFFFF'], // L
  ['Regular Hours',                     '#E1F5EE', '#085041'], // M
  ['OT 1',                              '#E1F5EE', '#085041'], // N
  ['OT 2',                              '#E1F5EE', '#085041'], // O
  ['NOTE',                              '#E1F5EE', '#085041'], // P
  ['SUNDAY/RED DAY\nFILL: DOUBLE/SWAP', '#E1F5EE', '#085041'], // Q
  ['KETERANGAN\nTIDAK HADIR',           '#E1F5EE', '#085041'], // R
  ['PLAN',                              '#1D9E75', '#FFFFFF'], // S
  ['UPC / PC\nSTATUS',                  '#E1F5EE', '#085041'], // T
  ['CATATAN\nTELAT',                    '#FFF3E0', '#E65100'], // U
  ['CATATAN\nPULANG AWAL',              '#FFF3E0', '#E65100'], // V
];

// Lebar kolom A–V (piksel), urutan sama dengan HEADER_ABSENSI.
const LEBAR_KOLOM_ABSENSI = [
  90, 80, 130, 180, 70, 70, 90, 90, 90, 90, 70,
  100, 60, 60, 60, 120, 140, 180, 120, 200, 180, 180,
];

// ── Master_Data — rentang & posisi kolom ──────────────────────────────
// Dibaca di banyak tempat (append, Web App, rekap, menu staf, diagnostik).
// Ubah di sini saja kalau struktur Master_Data berubah atau staf > 197 orang.
const MASTER_RANGE = 'A4:D200';
// Indeks 0-based di dalam satu baris hasil getRange(MASTER_RANGE).getValues()
const MCOL_DIVISI = 0; // A
const MCOL_NAMA   = 1; // B
const MCOL_EMAIL  = 2; // C
const MCOL_AKTIF  = 3; // D (TRUE/FALSE)

// ── Batas durasi satu shift (jam) ─────────────────────────────────────
// Rumus kolom L menganggap pulang < masuk sebagai shift lintas malam, jadi
// jam pulang yang "terbalik" (mis. masuk 08:00 kemarin, pulang diisi 07:50
// besok paginya karena lupa clock-out) menjadi ~24 jam kerja. Nilai ini
// TIDAK mengubah rumus; dipakai Web App untuk:
//   - hanya mengarahkan staf ke baris kemarin bila jam masuk kemarin belum
//     lewat BATAS_JAM_SHIFT jam (shift malam 22:00–06:00 = 8 jam, aman);
//   - menolak stamp yang membuat durasi masuk→pulang melebihi batas ini.
const BATAS_JAM_SHIFT = 20;

// ── Batas telat (menit setelah jam mulai plan) ────────────────────────
// Jam masuk yang lebih dari BATAS_TELAT_MENIT setelah jam mulai PLAN (kolom S)
// wajib disertai alasan telat (kolom U). Dulu hanya dicek di browser (angka
// 30 ditulis mati di WebApp.html) dan plan masih bisa diubah setelah
// clock-in, jadi catatan akhirnya bisa "plan 08:00, masuk 08:32, tanpa
// alasan". Sekarang server ikut menegakkan aturan ini (Web App dan edit
// langsung di sheet) dan plan terkunci untuk staf setelah jam masuk terisi.
// Web App membaca angka ini dari server (getDataHariIni). Tidak dipakai rumus
// atau rekap.
const BATAS_TELAT_MENIT = 30;

// ── CacheService — jembatan Web App (jalan sebagai staf) ke _AuditLog ──
// Web App berjalan atas nama staf (USER_ACCESSING), yang tidak bisa menulis
// _AuditLog. CacheService tidak butuh scope OAuth baru, jadi staf tidak perlu
// memberi izin ulang. Datanya sementara (maks. 6 jam), karena itu trigger
// rawatServer (tiap 2 jam, jalan sebagai owner) memindahkannya ke _AuditLog.
const CACHE_TTL_DETIK      = 21600;   // maksimum yang diizinkan CacheService
const CACHE_PREFIX_AUDIT   = 'auditq_';
const CACHE_SLOT_AUDIT_MS  = 10 * 60 * 1000;   // satu kunci antrean per 10 menit
