// ═══════════════════════════════════════════════════════════════════════
// UTILS.JS — Fungsi utilitas yang dipakai di seluruh project
// Tidak ada logika bisnis di sini — hanya helper murni.
// ═══════════════════════════════════════════════════════════════════════

// Kembalikan date hari ini pada jam 12:00 (menghindari ambiguitas timezone)
function getToday() {
  const now = new Date();
  return new Date(now.getFullYear(), now.getMonth(), now.getDate(), 12, 0, 0);
}

// Cek apakah dua nilai Date jatuh pada hari yang sama (abaikan jam)
function isSameDate(val, today) {
  if (!val || !(val instanceof Date)) return false;
  const d = new Date(val.getFullYear(),   val.getMonth(),   val.getDate());
  const t = new Date(today.getFullYear(), today.getMonth(), today.getDate());
  return d.getTime() === t.getTime();
}

// Cek apakah val sudah lewat dari today (strictly before)
function isPast(val, today) {
  if (!val || !(val instanceof Date)) return false;
  const d = new Date(val.getFullYear(),   val.getMonth(),   val.getDate());
  const t = new Date(today.getFullYear(), today.getMonth(), today.getDate());
  return d.getTime() < t.getTime();
}

// Cari sheet divisi untuk bulan tertentu (default: hari ini)
// Contoh: "WEB_Apr_2026". Fallback ke sheet tanpa tanggal ("WEB").
function getSheetAktifDivisi(divisi, date) {
  const ss        = SpreadsheetApp.getActiveSpreadsheet();
  const ref       = (date instanceof Date) ? date : new Date();
  const namaBulan = Utilities.formatDate(ref, CONFIG.TIMEZONE, 'MMM_yyyy');
  return ss.getSheetByName(divisi + '_' + namaBulan)
      || ss.getSheetByName(divisi)
      || null;
}

// Ambil info user (divisi, nama, email) dari Master_Data berdasarkan sesi aktif
// Dipakai untuk fungsi menu/stamp di Google Sheets (bukan Web App)
function getInfoUser() {
  const ss     = SpreadsheetApp.getActiveSpreadsheet();
  const email  = Session.getEffectiveUser().getEmail();
  const master = ss.getSheetByName(CONFIG.SHEET_MASTER);
  if (!master) throw new Error('Sheet ' + CONFIG.SHEET_MASTER + ' tidak ditemukan.');

  const data = master.getRange(MASTER_RANGE).getValues().filter(r => r[MCOL_DIVISI] !== '');
  const row  = data.find(r =>
    String(r[MCOL_EMAIL]).trim().toLowerCase() === email.toLowerCase()
  );

  if (!row) throw new Error(
    'Email ' + email + ' tidak terdaftar di Master_Data.\n' +
    'Hubungi HRD untuk mendaftarkan email kamu.'
  );

  return {
    divisi: String(row[MCOL_DIVISI]).trim(),
    nama  : String(row[MCOL_NAMA]).trim(),
    email : String(row[MCOL_EMAIL]).trim(),
  };
}

// ── _barisAbsensiKosong — Satu baris sheet absensi (panjang TOTAL_COL) ─
// A–D diisi, kolom lain kosong. Dipakai semua jalur pembuat baris
// (_appendUntukTanggal, appendTanggalBaru, generateFullMonth) supaya jumlah
// dan urutan kolomnya selalu mengikuti COL_* / TOTAL_COL.
function _barisAbsensiKosong(tanggal, hari, nama, email) {
  const row = new Array(TOTAL_COL).fill('');
  row[COL_TANGGAL - 1] = tanggal;
  row[COL_HARI    - 1] = hari;
  row[COL_NAMA    - 1] = nama;
  row[COL_EMAIL   - 1] = email;
  return row;
}

// Temukan nomor baris (1-indexed) milik `nama` untuk hari ini di sheet
// Kembalikan -1 jika tidak ditemukan
function cariBarisSaya(sheet, nama) {
  const today = getToday();
  const data  = sheet.getDataRange().getValues();
  for (let i = 3; i < data.length; i++) {
    const tgl       = data[i][0];
    const namaBaris = String(data[i][COL_NAMA - 1]).trim();
    if (namaBaris === nama && isSameDate(tgl, today)) return i + 1;
  }
  return -1;
}

// Tampilkan daftar semua nama sheet — berguna saat setup awal
function cekNamaSheet() {
  const names = SpreadsheetApp.getActiveSpreadsheet()
    .getSheets().map(s => '"' + s.getName() + '"');
  SpreadsheetApp.getUi().alert('Sheet yang ada:\n\n' + names.join('\n'));
}

// Konversi jam desimal ke string "HH:MM"
// Contoh: 7.5 → "07:30",  1.25 → "01:15",  -0.5 → "-00:30"
function decimalToHHMM(decimal) {
  if (!decimal || isNaN(decimal) || decimal === 0) return '00:00';
  const totalMenit = Math.round(Math.abs(decimal) * 60);
  const jam        = Math.floor(totalMenit / 60);
  const menit      = totalMenit % 60;
  const sign       = decimal < 0 ? '-' : '';
  return sign + String(jam).padStart(2, '0') + ':' + String(menit).padStart(2, '0');
}

// Parse nilai kolom L/M/N/O (time fraction hari) → jam desimal
// Mendukung: Date object, number (fraction), string "HH:MM", string "7j 30m"
function parseTimeFraction(val) {
  if (val === null || val === undefined || val === '' || val === '—') return 0;

  if (val instanceof Date) {
    return val.getHours() + val.getMinutes() / 60;
  }
  if (typeof val === 'number') {
    return val * 24;  // fraction hari → jam
  }

  const str = String(val).trim();
  if (str === '' || str === '—') return 0;

  // Format "7j 30m" atau "7j"
  if (str.includes('j')) {
    const jamMatch   = str.match(/(\d+(?:\.\d+)?)j/);
    const menitMatch = str.match(/(\d+)m/);
    return (jamMatch   ? parseFloat(jamMatch[1])   : 0) +
           (menitMatch ? parseInt(menitMatch[1]) / 60 : 0);
  }

  // Format "07:30"
  if (str.includes(':')) {
    const parts = str.split(':');
    if (parts.length >= 2) return parseInt(parts[0]) + parseInt(parts[1]) / 60;
  }

  const num = parseFloat(str);
  return isNaN(num) ? 0 : num * 24;
}

// Parse string jam dari kolom sheet → jam desimal
// Mendukung: "7j 30m", "07:30", "0.5j", number langsung
function parseHHMM(val) {
  if (!val || val === '—' || val === '') return 0;
  if (typeof val === 'number') return val;

  const str = String(val).trim();
  if (str === '—' || str === '') return 0;

  if (str.includes('j')) {
    const jamMatch   = str.match(/(\d+)j/);
    const menitMatch = str.match(/(\d+)m/);
    return (jamMatch   ? parseInt(jamMatch[1])   : 0) +
           (menitMatch ? parseInt(menitMatch[1]) / 60 : 0);
  }

  if (str.includes(':')) {
    const parts = str.split(':');
    if (parts.length === 2) return parseInt(parts[0]) + parseInt(parts[1]) / 60;
  }

  const num = parseFloat(str);
  return isNaN(num) ? 0 : num;
}

// ─── AUDIT LOG ────────────────────────────────────────────────────────
// Catat perubahan jam absensi (input/hapus jam) ke sheet '_AuditLog'
// per spreadsheet divisi. Sheet dibuat lazy saat log pertama, di-hide
// dari staf, dan di-protect (owner + admin only).

function _getAuditSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('_AuditLog');
  const isNew = !sheet;

  if (isNew) {
    sheet = ss.insertSheet('_AuditLog');
    sheet.appendRow([
      'Timestamp','Email','Sumber','Sheet','Row','Kolom','Aksi','Nilai Lama','Nilai Baru'
    ]);
    sheet.getRange(1,1,1,9)
      .setBackground('#178232').setFontColor('#FFFFFF')
      .setFontWeight('bold').setHorizontalAlignment('center');
    sheet.setFrozenRows(1);
    sheet.setColumnWidths(1, 9, 130);
    try { sheet.hideSheet(); } catch(e) {}

    // Protect: hanya owner + admin yang bisa edit.
    // Log dari Web App (jalan sebagai staf) tidak ditulis langsung ke sini,
    // tapi lewat antrean _antreAudit_ → _kirimAntreanAudit_ (owner).
    try {
      const prot = sheet.protect();
      prot.setDescription('Audit log — append-only oleh sistem');
      prot.setWarningOnly(false);
      prot.removeEditors(prot.getEditors());
      if (prot.canDomainEdit()) prot.setDomainEdit(false);
      prot.addEditor(Session.getEffectiveUser());
      for (const adminEmail of (CONFIG.ADMIN_EMAILS || [])) {
        try { prot.addEditor(adminEmail); } catch(e) {}
      }
    } catch(e) { Logger.log('⚠ Proteksi _AuditLog gagal: ' + e.message); }
  }

  // Format kolom (idempotent — aman dipanggil setiap kali, juga memperbaiki
  // sheet lama yang dibuat sebelum fix HH:mm display).
  // Sheets auto-convert string "09:29" → fraction-of-day; pakai format HH:mm
  // supaya nilai (apapun penyimpanannya) ditampilkan sebagai jam.
  sheet.getRange('A:A').setNumberFormat('yyyy-mm-dd HH:mm:ss');
  sheet.getRange('H:I').setNumberFormat('HH:mm');

  // Format level KOLOM tidak override cell yang sudah punya format sendiri
  // (mis. cell yang ditulis appendRow dengan auto-detect format).
  // Force re-apply ke seluruh range data H:I yang sudah ada.
  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    sheet.getRange(2, 1, lastRow - 1, 1).setNumberFormat('yyyy-mm-dd HH:mm:ss');
    sheet.getRange(2, 8, lastRow - 1, 2).setNumberFormat('HH:mm');
  }

  return sheet;
}

// Map nomor kolom jam → label readable. Return null untuk kolom non-jam.
function _kolomJamLabel(col) {
  if (typeof COL_MASUK === 'undefined') return null;
  switch (col) {
    case COL_MASUK:  return 'Masuk';
    case COL_IST1_M: return 'Ist1 Mulai';
    case COL_IST1_S: return 'Ist1 Selesai';
    case COL_IST2_M: return 'Ist2 Mulai';
    case COL_IST2_S: return 'Ist2 Selesai';
    case COL_PULANG: return 'Pulang';
    case COL_PLAN:   return 'Plan';   // perubahan plan ikut dicatat (lihat BATAS_TELAT_MENIT)
    default: return null;
  }
}

// ── Telat masuk terhadap plan ─────────────────────────────────────────
// Menit sejak 00:00 dari teks "HH:MM" (atau nilai jam dari sel), atau null.
function _menitDariJam_(v) {
  const m = /^(\d{1,2}):(\d{2})$/.exec(_formatJamLog(v));
  return m ? Number(m[1]) * 60 + Number(m[2]) : null;
}

// Berapa menit jam masuk lewat dari jam mulai plan ("HH:MM - HH:MM").
// Aturannya SAMA dengan checkLateNote() di WebApp.html: plan harus dua bagian
// dipisah " - ", selisih dihitung sebagai menit-dalam-hari tanpa lintas
// tengah malam. Kalau berbeda, server bisa menuntut alasan telat padahal
// kolom alasannya tidak ditampilkan di Web App, dan staf tidak bisa clock-in.
// Return null kalau plan atau jam masuk tidak bisa dibaca (tidak dinilai).
function _menitTelat_(planVal, masukVal) {
  const bagian = String(planVal == null ? '' : planVal).split(' - ');
  if (bagian.length !== 2) return null;
  const mulai   = _menitDariJam_(bagian[0].trim());
  const selesai = _menitDariJam_(bagian[1].trim());
  const masuk   = _menitDariJam_(masukVal);
  if (mulai === null || selesai === null || masuk === null) return null;
  return masuk - mulai;
}

// true kalau jam masuk terhitung telat (wajib ada alasan telat).
function _telatWajibAlasan_(planVal, masukVal) {
  const t = _menitTelat_(planVal, masukVal);
  return t !== null && t > BATAS_TELAT_MENIT;
}

// Pesan untuk staf: "Jam masuk 08:32 telat 32 menit dari plan 08:00 (batas 30 menit)".
function _teksTelat_(planVal, masukVal) {
  return 'Jam masuk ' + _formatJamLog(masukVal) + ' telat ' + _menitTelat_(planVal, masukVal) +
    ' menit dari plan ' + String(planVal).split(' - ')[0].trim() +
    ' (batas ' + BATAS_TELAT_MENIT + ' menit)';
}

// ── Pulang lebih awal dari plan ───────────────────────────────────────
// Berapa menit jam pulang lebih awal dari jam selesai plan (positif = lebih
// awal). Dihitung sebagai lama kerja sejak jam MULAI plan, supaya plan yang
// melewati tengah malam terbaca benar:
//   plan 22:00 - 06:00, pulang 05:00 → 60 menit lebih awal
//   plan 22:00 - 06:00, pulang 06:30 → tidak lebih awal
//   plan 08:00 - 17:00, pulang 00:30 (lembur lewat tengah malam) → tidak lebih awal
// Versi browser yang lama hanya membandingkan "pulang < selesai", sehingga
// kasus ketiga diminta alasan pulang awal dan pulang 23:30 di shift malam
// tidak. Aturannya SAMA PERSIS dengan menitPulangAwal() di WebApp.html.
// Return null kalau plan atau jam pulang tidak bisa dibaca (tidak dinilai).
function _menitPulangAwal_(planVal, pulangVal) {
  const bagian = String(planVal == null ? '' : planVal).split(' - ');
  if (bagian.length !== 2) return null;
  const mulai   = _menitDariJam_(bagian[0].trim());
  const selesai = _menitDariJam_(bagian[1].trim());
  const pulang  = _menitDariJam_(pulangVal);
  if (mulai === null || selesai === null || pulang === null) return null;
  const lamaPlan = (selesai - mulai + 1440) % 1440;
  if (lamaPlan === 0) return null;
  const lamaKerja = (pulang - mulai + 1440) % 1440;
  return lamaPlan - lamaKerja;
}

// true kalau jam pulang lebih awal dari plan (wajib ada alasan pulang awal).
function _pulangAwalWajibAlasan_(planVal, pulangVal) {
  const t = _menitPulangAwal_(planVal, pulangVal);
  return t !== null && t > 0;
}

// Pesan untuk staf: "Jam pulang 16:00 lebih awal 60 menit dari plan 17:00".
function _teksPulangAwal_(planVal, pulangVal) {
  return 'Jam pulang ' + _formatJamLog(pulangVal) + ' lebih awal ' +
    _menitPulangAwal_(planVal, pulangVal) + ' menit dari plan ' +
    String(planVal).split(' - ')[1].trim();
}

// Format nilai jam (Date / fraction-of-day / string) → "HH:mm" atau "" jika kosong
function _formatJamLog(val) {
  if (val === null || val === undefined || val === '') return '';
  if (val instanceof Date) {
    return Utilities.formatDate(val, CONFIG.TIMEZONE, 'HH:mm');
  }
  if (typeof val === 'number') {
    const totalMin = Math.round(val * 24 * 60);
    const h = Math.floor(totalMin / 60);
    const m = totalMin % 60;
    return String(h).padStart(2,'0') + ':' + String(m).padStart(2,'0');
  }
  return String(val).trim();
}

// Tentukan aksi dari nilai lama vs baru (string-formatted)
function _aksiJam(lama, baru) {
  if (!lama && baru)  return 'create';
  if (lama && !baru)  return 'delete';
  if (lama && baru && lama !== baru) return 'update';
  return null;  // tidak ada perubahan
}

// Append satu baris ke audit log. Tidak pernah throw — kegagalan log
// tidak boleh memutus alur utama (submit absen, onEdit, dll).
function _logAuditJam_(opts) {
  try {
    const lama = _formatJamLog(opts.nilaiLama);
    const baru = _formatJamLog(opts.nilaiBaru);
    const aksi = _aksiJam(lama, baru);
    if (!aksi) return;  // tidak ada perubahan — skip

    const baris = [
      new Date(),
      opts.email || '',
      opts.sumber || '',           // 'webapp' | 'sheet'
      opts.targetSheet || '',
      opts.row || '',
      opts.kolomLabel || '',
      aksi,
      lama,
      baru,
    ];

    // Web App jalan atas nama STAF, yang tidak bisa menulis _AuditLog
    // (proteksi admin-only). Dulu penulisannya gagal diam-diam, jadi
    // perubahan jam lewat Web App tidak pernah tercatat. Sekarang dititipkan
    // ke antrean; trigger rawatServer (owner) memindahkannya ke _AuditLog.
    // Sekaligus mencegah staf pertama yang submit ikut menjadi editor
    // proteksi saat _AuditLog belum ada (lihat _getAuditSheet_).
    if (opts.sumber === 'webapp') {
      _antreAudit_(baris);
      return;
    }
    _getAuditSheet_().appendRow(baris);
  } catch(e) {
    Logger.log('⚠ _logAuditJam_ gagal: ' + e.message);
  }
}

// ── Antrean audit Web App (CacheService) ──────────────────────────────
// Satu kunci per slot 10 menit, isinya array JSON baris audit. Kunci bisa
// ditebak dari waktu, jadi pengirim tidak perlu daftar kunci (CacheService
// tidak bisa me-list kunci).
//
// WAJIB dipanggil saat memegang LockService.getScriptLock() — submitAbsensi
// sudah memegangnya. Baca-ubah-tulis ke kunci yang sama tanpa lock bisa
// saling menimpa saat dua staf submit bersamaan.
function _antreAudit_(baris) {
  try {
    const cache = CacheService.getScriptCache();
    const ms    = baris[0] instanceof Date ? baris[0].getTime() : Date.now();
    const kunci = CACHE_PREFIX_AUDIT + Math.floor(ms / CACHE_SLOT_AUDIT_MS);
    let isi = [];
    try { isi = JSON.parse(cache.get(kunci) || '[]'); } catch (e) { isi = []; }
    isi.push([ms].concat(baris.slice(1)));
    cache.put(kunci, JSON.stringify(isi), CACHE_TTL_DETIK);
  } catch (e) {
    Logger.log('⚠ antre audit gagal: ' + e.message);
  }
}

// Pindahkan seluruh antrean ke _AuditLog. Harus jalan sebagai owner/admin.
// Return: jumlah baris yang dipindahkan.
function _kirimAntreanAudit_() {
  let cache;
  try { cache = CacheService.getScriptCache(); } catch (e) { return 0; }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    Logger.log('⏳ antrean audit: lock sibuk, dicoba lagi di lintasan berikutnya');
    return 0;
  }
  try {
    // Semua slot yang mungkin masih hidup (TTL 6 jam) + 1 slot cadangan.
    const sekarang = Math.floor(Date.now() / CACHE_SLOT_AUDIT_MS);
    const jumlahSlot = Math.ceil(CACHE_TTL_DETIK * 1000 / CACHE_SLOT_AUDIT_MS) + 1;
    const kunci = [];
    for (let i = sekarang - jumlahSlot; i <= sekarang; i++) kunci.push(CACHE_PREFIX_AUDIT + i);

    const isi = cache.getAll(kunci);
    const ada = Object.keys(isi);
    if (!ada.length) return 0;

    const baris = [];
    for (const k of ada) {
      try { JSON.parse(isi[k]).forEach(b => baris.push(b)); }
      catch (e) { Logger.log('⚠ antrean audit rusak di ' + k + ': ' + e.message); }
    }
    baris.sort((a, b) => a[0] - b[0]);

    if (baris.length) {
      const sheet = _getAuditSheet_();
      const awal  = sheet.getLastRow() + 1;
      const data  = baris.map(b => [new Date(b[0])].concat(b.slice(1)));
      sheet.getRange(awal, 1, data.length, 9).setValues(data);
      sheet.getRange(awal, 1, data.length, 1).setNumberFormat('yyyy-mm-dd HH:mm:ss');
      sheet.getRange(awal, 8, data.length, 2).setNumberFormat('HH:mm');
    }
    // Dihapus SETELAH tertulis. Kalau penulisan di atas gagal, antrean tetap
    // ada untuk lintasan berikutnya.
    cache.removeAll(ada);
    return baris.length;
  } finally {
    lock.releaseLock();
  }
}

// ── _teksAman — Teks bebas dari user, aman ditulis ke sel ─────────────
// Range.setValue() menafsirkan string berawalan "=" sebagai RUMUS, dan
// "+", "-", "@" juga bisa dibaca sebagai rumus oleh Sheets/Excel saat
// diekspor. Teks seperti itu diberi awalan apostrof supaya tersimpan sebagai
// teks biasa (apostrofnya tidak tampil di sel). Teks normal tidak berubah.
// maks: batas panjang karakter (dipotong sebelum diberi awalan).
function _teksAman(teks, maks) {
  let t = String(teks == null ? '' : teks).trim();
  if (maks) t = t.substring(0, maks);
  if (/^[=+\-@]/.test(t)) t = "'" + t;
  return t;
}

// Konversi nomor kolom (1-indexed) ke huruf Excel
// Contoh: 1 → "A",  26 → "Z",  27 → "AA"
function columnToLetter(col) {
  let letter = '';
  while (col > 0) {
    const remainder = (col - 1) % 26;
    letter = String.fromCharCode(65 + remainder) + letter;
    col    = Math.floor((col - 1) / 26);
  }
  return letter;
}
