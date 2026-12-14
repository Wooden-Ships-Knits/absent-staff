// ═══════════════════════════════════════════════════════════════════════
// DIAGNOSTIK.JS — Alat ukur untuk menemukan sumber lambatnya proteksi
//
// File ini TIDAK dipakai oleh trigger mana pun. Jalankan manual dari editor
// Apps Script (pilih fungsi → Run) saat menyelidiki kenapa appendBesok /
// appendHariIni kena "Melebihi jumlah eksekusi maksimum".
//
// Berisi:
//   diagnosaProteksi()      — hitung & klasifikasi semua proteksi per sheet
//   diagnosaLatensiEditor() — ukur waktu addEditor per email, satu per satu
//   laporanTrigger()        — daftar trigger yang BENAR-BENAR terpasang
//   probeLatensiRingkas()   — satu pengukuran ringkas → dicatat ke _ProbeLatensi
//   pasangTriggerProbe()    — jadwalkan probe per jam (bangun deret waktu)
//   lepasTriggerProbe()     — cabut jadwal probe
//   matikanTriggerLockBaris() — cabut HANYA trigger lockBarisWebSudahPulang
//
// Semuanya READ-ONLY terhadap data absensi. diagnosaLatensiEditor() membuat
// sheet sementara '_Diagnostik' lalu menghapusnya lagi; probeLatensiRingkas()
// menulis ke sheet '_ProbeLatensi' miliknya sendiri.
// ═══════════════════════════════════════════════════════════════════════

// ── _klasifikasiProteksi — Tebak asal sebuah proteksi dari deskripsinya ─
// Deskripsi diset di lima tempat berbeda; pola ini memetakannya balik ke
// fungsi pembuatnya supaya kita tahu mana yang bocor.
function _klasifikasiProteksi(desc) {
  if (desc === PROT_DESC.AD)                 return 'BLOK — A:D (admin only)';
  if (desc === PROT_DESC.LQ)                 return 'BLOK — L:Q (formula & admin)';
  if (desc === PROT_DESC.EK_DEPAN)           return 'BLOK — E:K baris mendatang (admin only)';
  if (desc === PROT_DESC.RV_DEPAN)           return 'BLOK — R:V baris mendatang (admin only)';
  // Awalan, bukan sama-dengan: proteksi hari lampau & segel bulan bisa terpecah
  // jadi beberapa segmen ('… (2)') untuk melubangi baris yang belum isi jam
  // pulang. Lihat _selaraskanSegmenProteksi() di Setup.js.
  if (desc.indexOf(PROT_DESC.LAMPAU) === 0)  return 'BLOK — hari lampau (konsolidasi)';
  if (desc.indexOf(SEAL_DESC) === 0)         return '_segelSheetBulanLewat — segel bulan';
  if (desc.indexOf(PROT_STAF_EK) === 0)      return 'PER STAF — E:K (' + desc.slice(PROT_STAF_EK.length) + ')';
  if (desc.indexOf(PROT_STAF_RV) === 0)      return 'PER STAF — R:V (' + desc.slice(PROT_STAF_RV.length) + ')';
  if (/ — terkunci \d{2}:\d{2}$/.test(desc)) return 'GAYA LAMA — kunci per baris per jam (perlu dibuang)';
  if (/^Admin only — P:Q/.test(desc))        return 'GAYA LAMA — blok P:Q (perlu dibuang)';
  if (/^Admin only — A:D/.test(desc))        return 'GAYA LAMA — blok A:D (perlu dibuang)';
  if (/ \(baris \d+–\d+\)$/.test(desc))      return 'GAYA LAMA — E:O per staf (perlu dibuang)';
  return 'lain-lain / tidak dikenal';
}

// ── diagnosaProteksi — Berapa banyak proteksi, dan dari mana asalnya ───
// Menjawab hipotesis (a): "sheet kelebihan proteksi sehingga setiap
// protect()/addEditor() jadi lambat".
//
// Sengaja HANYA memanggil getDescription() dan tidak getRange() — getRange()
// per proteksi adalah salah satu operasi yang sedang kita curigai lambat, dan
// memakainya di sini akan membuat diagnostiknya sendiri ikut timeout.
//
// Angka acuan sehat, per sheet bulan berjalan:
//   (jumlah staf + 2) × jumlah hari yang sudah di-append, + 1 konsolidasi
// Untuk 2 staf × 30 hari ≈ 120. Kalau hasilnya ratusan di atas itu — apalagi
// kalau didominasi 'lockBarisWebSudahPulang' — kebocoran terkonfirmasi.
function diagnosaProteksi() {
  _requireAdmin();
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const baris = [];

  baris.push('ADMIN_EMAILS aktif — ' +
             CONFIG.ADMIN_EMAILS.length + ' alamat:');
  for (const e of CONFIG.ADMIN_EMAILS) baris.push('   • ' + e);
  baris.push('');

  let total = 0;
  const totalPerJenis = {};

  for (const sheet of ss.getSheets()) {
    const t0    = Date.now();
    const prots = sheet.getProtections(SpreadsheetApp.ProtectionType.RANGE);
    const ms    = Date.now() - t0;
    if (prots.length === 0) continue;

    total += prots.length;

    // Hitung per jenis untuk sheet ini. Deskripsi yang tidak dikenali
    // dicetak apa adanya — proteksi tak teridentifikasi adalah justru yang
    // paling perlu dilihat manusia.
    const perJenis   = {};
    const takDikenal = [];
    for (const p of prots) {
      const desc  = p.getDescription() || '(tanpa deskripsi)';
      const jenis = _klasifikasiProteksi(desc);
      perJenis[jenis]      = (perJenis[jenis]      || 0) + 1;
      totalPerJenis[jenis] = (totalPerJenis[jenis] || 0) + 1;
      if (jenis === 'lain-lain / tidak dikenal') takDikenal.push(desc);
    }

    baris.push('▸ ' + sheet.getName() + ' — ' + prots.length +
               ' proteksi (getProtections: ' + ms + ' ms)');
    for (const jenis of Object.keys(perJenis).sort()) {
      baris.push('     ' + String(perJenis[jenis]).padStart(4) + '  ' + jenis);
    }
    for (const desc of takDikenal) {
      baris.push('           ? "' + desc + '"');
    }
  }

  baris.push('');
  baris.push('══ TOTAL SELURUH SPREADSHEET: ' + total + ' proteksi ══');
  for (const jenis of Object.keys(totalPerJenis).sort()) {
    baris.push('  ' + String(totalPerJenis[jenis]).padStart(5) + '  ' + jenis);
  }

  const teks = baris.join('\n');
  Logger.log(teks);
  try { SpreadsheetApp.getUi().alert('🔍 Diagnosa Proteksi', teks,
        SpreadsheetApp.getUi().ButtonSet.OK); } catch(e) {}
  return teks;
}

// ── diagnosaLatensiEditor — Ukur waktu addEditor per alamat email ──────
// Menjawab hipotesis (b): "salah satu alamat di ADMIN_EMAILS tidak bisa
// di-resolve (Google Group / alias / akun eksternal yang diblokir), sehingga
// backend retry puluhan detik sebelum melempar — dan errornya ditelan
// catch(e){} kosong di Setup.js:309 sehingga tak pernah terlihat".
//
// Caranya: buat satu proteksi di sheet sementara yang terisolasi, lalu
// tambahkan editor SATU PER SATU sambil dicatat waktunya. Alamat yang
// bermasalah akan langsung terlihat sebagai outlier atau sebagai GAGAL.
//
// Sheet '_Diagnostik' dibuat di awal dan dihapus di akhir. Kalau fungsi ini
// sendiri ikut timeout, sheet itu akan tertinggal — aman dihapus manual.
function diagnosaLatensiEditor() {
  _requireAdmin();
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // Sheet sementara — supaya probe tidak menambah proteksi di sheet absensi
  const namaTmp = '_Diagnostik';
  let tmp = ss.getSheetByName(namaTmp);
  if (tmp) ss.deleteSheet(tmp);
  tmp = ss.insertSheet(namaTmp);

  const baris = [];
  let prot = null;

  // Setiap pengukuran LANGSUNG di-Logger.log, bukan cuma dikumpulkan untuk
  // ui.alert di akhir. Probe ini mengukur operasi yang justru sedang lambat,
  // jadi ia sendiri berisiko kena batas 6 menit — dan kalau itu terjadi,
  // ui.alert tidak pernah jalan. Log inkremental membuat hasil parsial tetap
  // terbaca di Executions.
  const catat = (msg) => { baris.push(msg); Logger.log(msg); };

  // Anggaran waktu: berhenti sebelum kena batas 6 menit supaya blok finally
  // (hapus proteksi + hapus sheet sementara) selalu kebagian jalan.
  const MULAI       = Date.now();
  const BUDGET_MS   = 150000;  // 2.5 menit
  const habisWaktu  = () => (Date.now() - MULAI) > BUDGET_MS;

  // Ukur satu operasi addEditor, catat hasilnya, kembalikan true kalau masih
  // ada sisa anggaran waktu untuk lanjut.
  const ukurAddEditor = (email, label) => {
    const t = Date.now();
    try {
      prot.addEditor(email);
      catat('  OK    ' + String(Date.now() - t).padStart(7) + ' ms  ' + label);
    } catch(err) {
      catat('  GAGAL ' + String(Date.now() - t).padStart(7) + ' ms  ' + label +
            '\n           → ' + err.message);
    }
    return !habisWaktu();
  };

  try {
    let t = Date.now();
    prot = tmp.getRange('A1:B2').protect();
    catat('protect()                : ' + (Date.now() - t) + ' ms');

    t = Date.now();
    prot.setDescription('probe latensi diagnostik');
    catat('setDescription()         : ' + (Date.now() - t) + ' ms');

    // Angka [N editor] ini yang menentukan: proteksi baru mewarisi SELURUH
    // editor spreadsheet, dan removeEditors() harus mencabutnya satu per satu
    // di backend. Kalau N puluhan, di situlah biayanya.
    t = Date.now();
    const editors = prot.getEditors();
    catat('getEditors() [' + editors.length + ' editor] : ' + (Date.now() - t) + ' ms');

    t = Date.now();
    prot.removeEditors(editors);
    catat('removeEditors() [' + editors.length + ' dicabut] : ' + (Date.now() - t) + ' ms');

    t = Date.now();
    prot.addEditor(Session.getEffectiveUser());
    catat('addEditor(owner)         : ' + (Date.now() - t) + ' ms');

    catat('');
    catat('── addEditor per alamat di ADMIN_EMAILS ──');
    for (const email of CONFIG.ADMIN_EMAILS) {
      if (!ukurAddEditor(email, email)) { catat('  … anggaran waktu habis, sisanya dilewati'); break; }
    }

    // Email staf dari Master_Data — sumber addEditor yang satunya lagi.
    // Dibatasi beberapa sampel saja: tujuannya mengukur latensi per panggilan,
    // bukan memvalidasi seluruh daftar staf. Menguji semuanya pada latensi
    // yang sedang kita selidiki dijamin kena timeout.
    const MAKS_SAMPEL_STAF = 3;
    const master = ss.getSheetByName(CONFIG.SHEET_MASTER);
    if (master && !habisWaktu()) {
      const semuaStaf = master.getRange(MASTER_RANGE).getValues()
        .filter(r => r[MCOL_NAMA] !== '' && String(r[MCOL_AKTIF]).trim().toUpperCase() === 'TRUE')
        .map(r => String(r[MCOL_EMAIL]).trim())
        .filter(Boolean);
      const sampel = semuaStaf.slice(0, MAKS_SAMPEL_STAF);

      catat('');
      catat('── addEditor per email staf (sampel ' + sampel.length +
            ' dari ' + semuaStaf.length + ' staf aktif) ──');
      for (const email of sampel) {
        if (!ukurAddEditor(email, email)) { catat('  … anggaran waktu habis, sisanya dilewati'); break; }
      }
    }
  } catch(e) {
    catat('');
    catat('❌ Probe berhenti: ' + e.message);
  } finally {
    try { if (prot) prot.remove(); } catch(e) {}
    try { ss.deleteSheet(tmp); } catch(e) {}
  }

  catat('');
  catat('Total probe: ' + Math.round((Date.now() - MULAI) / 1000) + ' detik.');
  catat('Acuan sehat: setiap baris di bawah ~1000 ms.');
  catat('Kalau ada yang puluhan ribu ms → itu sumber timeout-nya.');

  const teks = baris.join('\n');
  Logger.log(teks);
  try { SpreadsheetApp.getUi().alert('⏱ Diagnosa Latensi Editor', teks,
        SpreadsheetApp.getUi().ButtonSet.OK); } catch(e) {}
  return teks;
}

// ── laporanTrigger — Apa yang BENAR-BENAR terpasang, bukan yang diniatkan ─
// setupTrigger() (Triggers.js) mendaftarkan 7 trigger, tapi yang terpasang
// bisa berbeda: pernah dihapus manual, gagal dibuat, atau terdaftar ganda
// karena setupTrigger dijalankan dua kali oleh akun berbeda.
// API Apps Script tidak mengekspos jadwal trigger, jadi yang bisa dilaporkan
// hanya fungsi handler, tipe event, dan pemiliknya — itu sudah cukup untuk
// mendeteksi duplikat dan trigger yatim.
function laporanTrigger() {
  _requireAdmin();
  const triggers = ScriptApp.getProjectTriggers();
  const baris    = [];

  baris.push('Total trigger terpasang: ' + triggers.length);

  // getProjectTriggers() hanya melihat trigger milik akun yang menjalankan.
  // Laporan dari akun selain pemasang akan selalu tampak "bersih".
  const owner = _emailOwnerFile_();
  let saya = '';
  try { saya = Session.getEffectiveUser().getEmail().trim().toLowerCase(); } catch (e) {}
  if (owner && saya !== owner) {
    baris.push('⚠ Anda bukan owner file (' + owner + '). Daftar ini hanya berisi ' +
               'trigger milik akun Anda; trigger milik owner tidak terlihat dari sini.');
  }
  baris.push('');

  const perFungsi = {};
  for (const t of triggers) {
    const fn = t.getHandlerFunction();
    perFungsi[fn] = (perFungsi[fn] || 0) + 1;
    baris.push('• ' + fn +
               '\n    event  : ' + t.getEventType() +
               '\n    sumber : ' + t.getTriggerSource() +
               '\n    id     : ' + t.getUniqueId());
  }

  const duplikat = Object.keys(perFungsi).filter(fn => perFungsi[fn] > 1);
  if (duplikat.length > 0) {
    baris.push('');
    baris.push('⚠ TERDAFTAR GANDA — tiap duplikat menggandakan beban API:');
    for (const fn of duplikat) baris.push('   ' + fn + ' × ' + perFungsi[fn]);
  }

  const teks = baris.join('\n');
  Logger.log(teks);
  try { SpreadsheetApp.getUi().alert('⏰ Laporan Trigger', teks,
        SpreadsheetApp.getUi().ButtonSet.OK); } catch(e) {}
  return teks;
}

// ── SHEET_PROBE — Tempat probeLatensiRingkas menumpuk hasil pengukuran ──
const SHEET_PROBE = '_ProbeLatensi';

// ── probeLatensiRingkas — Satu pengukuran, dicatat sebagai deret waktu ──
// Beda dengan diagnosaLatensiEditor() yang menguji banyak alamat sekali jalan,
// fungsi ini mengukur SATU siklus proteksi minimal lalu menyimpannya sebagai
// satu baris di sheet _ProbeLatensi. Dirancang untuk dipanggil BERULANG (lewat
// pasangTriggerProbe) sehingga terbentuk grafik latensi sepanjang hari.
//
// Ini bukti kunci untuk memisahkan dua kemungkinan:
//   - Latensi ~40 detik bersifat TETAP        → desain proteksi harus dirombak
//   - Latensi naik-turun mengikuti jam trigger → script sedang di-throttle
//     akibat badai retry dari trigger yang gagal terus
//
// Selalu memakai range yang sama di sheetnya sendiri, dan proteksinya selalu
// dihapus di finally — probe tidak boleh ikut menambah proteksi permanen.
function probeLatensiRingkas() {
  _requireAdmin();   // trigger probe dipasang admin; cegah dipanggil staf
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let sheet = ss.getSheetByName(SHEET_PROBE);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_PROBE);
    sheet.appendRow([
      'Waktu', 'Editor file', 'protect ms', 'getEditors ms', 'editor di proteksi',
      'satu tulis ACL ms', 'target ACL', 'total ms', 'catatan'
    ]);
    sheet.getRange(1, 1, 1, 9).setFontWeight('bold').setBackground('#178232')
      .setFontColor('#FFFFFF');
    sheet.setFrozenRows(1);
    try { sheet.hideSheet(); } catch(e) {}
  }

  const MULAI = Date.now();
  let prot = null;
  let msProtect = -1, msGetEditors = -1, msTulisACL = -1;
  let jmlEditorProt = -1, jmlEditorFile = -1, targetACL = '', catatan = 'ok';

  try {
    try { jmlEditorFile = ss.getEditors().length; } catch(e) { jmlEditorFile = -1; }

    let t = Date.now();
    prot = sheet.getRange('A1:B2').protect().setDescription('probe latensi (sementara)');
    msProtect = Date.now() - t;

    t = Date.now();
    const editors = prot.getEditors();
    msGetEditors  = Date.now() - t;
    jmlEditorProt = editors.length;

    // SATU tulis ACL saja, bukan removeEditors(semua). Alasannya kuota:
    // pada latensi ~40 dtk/tulis, siklus penuh (removeEditors 17 + 2 addEditor)
    // makan ~2,7 menit; dikali 24 jam = ~65 menit runtime trigger per hari,
    // mendekati/melewati kuota harian (90 menit konsumen). Satu tulis ≈ 40 dtk
    // → ~16 menit/hari, dan sinyalnya sama informatifnya untuk melihat tren.
    //
    // Targetnya harus editor yang BUKAN diri sendiri: addEditor/removeEditor
    // pada user yang statusnya sudah sesuai adalah no-op cepat, dan itu akan
    // mencatat angka palsu yang terlihat seperti "latensi sudah normal".
    const emailSaya = String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
    const target    = editors.filter(u => {
      try { return String(u.getEmail() || '').toLowerCase() !== emailSaya; }
      catch(e) { return false; }
    })[0] || null;

    if (target) {
      targetACL = target.getEmail();
      t = Date.now();
      prot.removeEditor(target);      // satu tulis ACL nyata
      msTulisACL = Date.now() - t;
    } else {
      catatan = 'tidak ada editor selain diri sendiri — tulis ACL dilewati';
    }
  } catch(e) {
    catatan = 'ERROR: ' + e.message;
  } finally {
    // Wajib — kalau proteksi probe tertinggal, ia mencemari diagnosaProteksi()
    // DAN mencabut akses editor yang barusan di-remove secara permanen.
    try { if (prot) prot.remove(); } catch(e) {
      catatan += ' | gagal hapus proteksi probe: ' + e.message;
    }
  }

  const total = Date.now() - MULAI;
  sheet.appendRow([
    new Date(), jmlEditorFile, msProtect, msGetEditors, jmlEditorProt,
    msTulisACL, targetACL, total, catatan
  ]);
  sheet.getRange(sheet.getLastRow(), 1).setNumberFormat('yyyy-mm-dd HH:mm:ss');

  Logger.log('probeLatensiRingkas: total ' + total + ' ms ' +
             '(protect ' + msProtect + ', tulis ACL ' + msTulisACL +
             ' → ' + (targetACL || '-') + ') — ' + catatan);
  return total;
}

// ── pasangTriggerProbe — Jadwalkan probe per jam ──────────────────────
// CATATAN PENTING: setupTrigger() (Triggers.js:236) menghapus SEMUA trigger
// project lalu membuat ulang daftarnya sendiri. Kalau setupTrigger dijalankan
// setelah ini, trigger probe ikut terhapus dan harus dipasang lagi.
function pasangTriggerProbe() {
  _requireAdmin();
  let dihapus = 0;
  for (const t of ScriptApp.getProjectTriggers()) {
    if (t.getHandlerFunction() === 'probeLatensiRingkas') {
      ScriptApp.deleteTrigger(t);
      dihapus++;
    }
  }
  ScriptApp.newTrigger('probeLatensiRingkas').timeBased().everyHours(1).create();

  const pesan = '✅ Probe latensi terpasang — jalan tiap jam.\n' +
                (dihapus > 0 ? '(' + dihapus + ' probe lama diganti)\n' : '') +
                '\nHasilnya menumpuk di sheet tersembunyi "' + SHEET_PROBE + '".\n' +
                'Biarkan minimal 12–24 jam, lalu lepasTriggerProbe().';
  Logger.log(pesan);
  try { SpreadsheetApp.getUi().alert(pesan); } catch(e) {}
}

// ── lepasTriggerProbe — Cabut jadwal probe ────────────────────────────
function lepasTriggerProbe() {
  _requireAdmin();
  let dihapus = 0;
  for (const t of ScriptApp.getProjectTriggers()) {
    if (t.getHandlerFunction() === 'probeLatensiRingkas') {
      ScriptApp.deleteTrigger(t);
      dihapus++;
    }
  }
  const pesan = '🛑 Probe latensi dicabut (' + dihapus + ' trigger).\n' +
                'Data di sheet "' + SHEET_PROBE + '" tetap tersimpan.';
  Logger.log(pesan);
  try { SpreadsheetApp.getUi().alert(pesan); } catch(e) {}
}

// ── matikanTriggerLockBaris — Cabut HANYA lockBarisWebSudahPulang ─────
// Trigger ini jalan 24× sehari dan terbukti belum pernah sekali pun berhasil
// membuat proteksi (lihat diagnosaProteksi — nol hasil dengan pola deskripsi
// miliknya), jadi mencabutnya tidak menghilangkan fungsi apa pun yang berjalan.
// Tujuannya menghentikan sumber beban API permission terbesar supaya hipotesis
// throttling bisa diuji bersih.
//
// SENGAJA tidak menyentuh appendHariIni / appendBesok: keduanya tetap berhasil
// membuat baris harian (setValues, rumus, dan validasi jalan; hanya tahap
// proteksi di urutan terakhir yang timeout). Mencabutnya akan menghentikan
// pembuatan baris dan merusak yang masih berfungsi.
//
// Untuk memasang kembali: jalankan setupTrigger() dari menu Admin.
function matikanTriggerLockBaris() {
  _requireAdmin();
  const dihapus = [];
  for (const t of ScriptApp.getProjectTriggers()) {
    if (t.getHandlerFunction() === 'lockBarisWebSudahPulang') {
      dihapus.push(t.getUniqueId());   // ambil id SEBELUM dihapus
      ScriptApp.deleteTrigger(t);
    }
  }

  const pesan = dihapus.length === 0
    ? '⚠ Tidak ada trigger lockBarisWebSudahPulang yang terpasang.'
    : '🛑 Dicabut ' + dihapus.length + ' trigger lockBarisWebSudahPulang.\n\n' +
      'appendHariIni & appendBesok TIDAK disentuh — keduanya masih membuat\n' +
      'baris harian dengan benar.\n\n' +
      'Untuk memasang kembali: menu ⚙️ Admin → Setup Trigger.';
  Logger.log(pesan + ' [' + dihapus.join(', ') + ']');
  try { SpreadsheetApp.getUi().alert(pesan); } catch(e) {}
  return dihapus;
}
