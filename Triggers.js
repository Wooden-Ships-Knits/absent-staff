// ═══════════════════════════════════════════════════════════════════════
// TRIGGERS.JS — Event trigger dan setup sistem
//
// Berisi:
//   onEditInstalled()      — guard proteksi edit per email (simple/installable trigger)
//   onOpen()      — buat menu "Absensi Saya" saat file dibuka
//   setupTrigger()— daftarkan semua trigger harian ke Apps Script
//   setupAwal()   — inisialisasi satu kali: proteksi + trigger + sheet + append
// ═══════════════════════════════════════════════════════════════════════

// ── onEdit — Guard proteksi edit ──────────────────────────────────────
// Mencegah staf mengedit kolom yang bukan haknya:
//   - Kolom A–D terkunci (tanggal, hari, nama, email)
//   - Kolom L (Jam Efektif) terkunci — formula otomatis
//   - Kolom P–Q (NOTE, SUNDAY) — hanya admin
//   - Kolom lain: hanya bisa edit baris milik sendiri (cocokkan email)
//   - Plan (S) terkunci setelah jam masuk terisi; jam masuk yang telat lebih
//     dari BATAS_TELAT_MENIT wajib punya alasan telat (U); jam pulang yang
//     lebih awal dari plan wajib punya alasan pulang awal (V)
function _requireAdmin() {
  let email = '';
  try { email = Session.getEffectiveUser().getEmail().trim().toLowerCase(); } catch(e) {}
  if (!email) {
    try { email = Session.getActiveUser().getEmail().trim().toLowerCase(); } catch(e) {}
  }
  if (!email) throw new Error(
    'Email tidak terdeteksi. Pastikan Anda login dengan akun Google.'
  );
  const isAdmin = CONFIG.ADMIN_EMAILS.map(a => a.toLowerCase()).includes(email);
  // Owner file selalu lolos. Trigger berjalan atas nama pemasangnya (owner,
  // lihat _pastikanPemasangOwner_), jadi kalau email owner suatu saat dihapus
  // dari ADMIN_EMAILS, semua trigger harian tidak ikut mati di sini. Ini tidak
  // menambah hak apa pun: owner memang bisa mengedit seluruh file dan kodenya.
  if (!isAdmin && email !== _emailOwnerFile_()) throw new Error(
    '❌ Akses ditolak — fitur ini hanya untuk admin.\nEmail Anda: ' + email
  );
}

// Email owner spreadsheet (huruf kecil), atau '' kalau tidak bisa ditentukan
// (misalnya file di Shared Drive yang tidak punya owner tunggal).
function _emailOwnerFile_() {
  try {
    return String(SpreadsheetApp.getActiveSpreadsheet().getOwner().getEmail() || '')
      .trim().toLowerCase();
  } catch (e) {
    return '';
  }
}

// Trigger installable hanya terlihat oleh akun pemasangnya: getProjectTriggers()
// tidak melihat trigger milik admin lain. Kalau setupTrigger dijalankan oleh dua
// akun berbeda, semua trigger jadi dobel (email cek-masuk terkirim dua kali,
// append berjalan dua kali) tanpa bisa dideteksi dari akun mana pun. Karena itu
// pemasangnya dikunci ke satu akun: owner file.
function _pastikanPemasangOwner_() {
  const owner = _emailOwnerFile_();
  if (!owner) return;   // Shared Drive: tidak ada owner tunggal, tidak bisa dikunci
  let saya = '';
  try { saya = Session.getEffectiveUser().getEmail().trim().toLowerCase(); } catch (e) {}
  if (saya !== owner) throw new Error(
    '❌ Trigger hanya boleh dipasang oleh owner file (' + owner + ').\n' +
    'Akun lain yang memasang trigger membuat semua trigger berjalan dobel.\n' +
    'Email Anda: ' + (saya || '(tidak terdeteksi)')
  );
}




function onEditInstalled(e) {
  if (!e) return;

  const sheet     = e.range.getSheet();
  const row       = e.range.getRow();
  const col       = e.range.getColumn();
  const sheetName = sheet.getName();

  // Hanya proses sheet divisi
  const isDivisiSheet = CONFIG.DIVISI.some(div =>
    sheetName === div || sheetName.startsWith(div + '_')
  );
  if (!isDivisiSheet) return;

  // Baris 1–3 adalah header — selalu tolak edit langsung
  if (row <= 3) {
    _batalkanEdit_(e, sheet);
    return;
  }

  // Deteksi email user yang MENGEDIT.
  // PENTING: ini installable trigger → script jalan atas nama OWNER (pemasang
  // trigger), jadi Session.getEffectiveUser() SELALU mengembalikan owner (admin),
  // bukan si pengedit. Itu bikin semua orang dikira admin. Untuk tahu siapa yang
  // benar-benar mengedit, pakai e.user / Session.getActiveUser().
  let emailUser = '';
  try { emailUser = ((e.user && e.user.getEmail()) || '').trim().toLowerCase(); } catch(err) {}
  if (!emailUser) {
    try { emailUser = Session.getActiveUser().getEmail().trim().toLowerCase(); } catch(err) {}
  }

  // Admin boleh edit segalanya — DICEK DULU sebelum lock kolom struktural.
  // Kalau tidak, admin akan kena alert "terkunci" saat edit kolom A–D / L
  // karena guard di bawah ini akan return lebih dulu.
  const isAdmin = CONFIG.ADMIN_EMAILS.map(e => e.toLowerCase()).includes(emailUser);
  if (isAdmin) {
    _maybeLogJamEdit(e, emailUser, sheet, row, col);
    Logger.log('✓ Admin edit: ' + emailUser + ' baris ' + row);
    return;
  }

  // Semua pengecekan di bawah menilai SELURUH rentang yang diedit, bukan
  // hanya sel pojok kiri atas. Versi lama hanya melihat (row, col) pertama,
  // sehingga paste multi-sel yang dimulai di kolom/baris yang sah bisa ikut
  // menimpa kolom rumus atau baris orang lain tanpa terdeteksi.
  const rAkhir = row + e.range.getNumRows() - 1;
  const cAkhir = col + e.range.getNumColumns() - 1;
  const menyentuh = (dari, sampai) => col <= sampai && cAkhir >= dari;

  // Kolom A–D terkunci untuk semua staf
  if (menyentuh(COL_TANGGAL, COL_EDIT_START - 1)) {
    _tolakEdit_(e, sheet, emailUser, 'kolom A–D', '❌ Kolom ini terkunci.');
    return;
  }

  // Kolom L–O (Jam Efektif, Regular Hours, OT 1, OT 2) — rumus otomatis.
  // Versi lama hanya menjaga L; M/N/O bisa ditimpa angka bebas oleh staf di
  // baris yang tidak tercakup proteksi range.
  if (menyentuh(COL_EFEKTIF, COL_OT2)) {
    _tolakEdit_(e, sheet, emailUser, 'kolom rumus L–O',
      '❌ Kolom Jam Efektif, Regular Hours, dan OT dihitung otomatis.');
    return;
  }

  // Kolom di luar batas edit (seharusnya tidak ada, tapi sebagai safety)
  if (cAkhir > COL_EDIT_END) {
    _tolakEdit_(e, sheet, emailUser, 'di luar kolom V', null);
    return;
  }

  // Kolom P (NOTE) dan Q (SUNDAY/RED DAY) — hanya admin
  if (menyentuh(COL_NOTE, COL_SUNDAY)) {
    _tolakEdit_(e, sheet, emailUser, 'kolom P–Q',
      '❌ Kolom ini hanya bisa diedit oleh admin.');
    return;
  }

  // Email tidak terdeteksi → TOLAK. Sebelumnya di sini `return` alias
  // gagal-TERBUKA: edit diloloskan tanpa pengecekan kepemilikan baris sama
  // sekali. Untuk akun di luar domain pemilik file, e.user dan
  // Session.getActiveUser() bisa sama-sama kosong — sehingga justru akun yang
  // paling sulit diverifikasi yang paling bebas mengedit baris siapa pun.
  //
  // Sekarang gagal-TERTUTUP. Dampaknya terbatas pada edit LANGSUNG di sheet;
  // jalur Web App tidak terpengaruh karena di sana identitas selalu resolve
  // lewat Session.getEffectiveUser() di bawah executeAs USER_ACCESSING.
  if (!emailUser) {
    _tolakEdit_(e, sheet, '(tidak terdeteksi)', 'email tidak terdeteksi',
      '❌ Identitas akun tidak terdeteksi, jadi edit langsung di sheet ditolak.\n\n' +
      'Silakan isi absensi lewat Web App.');
    Logger.log('⛔ Edit ditolak — email tidak terdeteksi, baris ' + row);
    return;
  }

  // Baca SEMUA baris yang diedit sekali — dipakai untuk cek kepemilikan DAN
  // cek terkunci. Baris tanpa email (mis. baris kosong di bawah data) tidak
  // dinilai, sama seperti sebelumnya.
  const semuaBaris = sheet.getRange(row, 1, rAkhir - row + 1, TOTAL_COL).getValues();
  const barisBerisi = semuaBaris
    .map((data, i) => ({ data: data, baris: row + i,
                         email: String(data[COL_EMAIL - 1]).trim().toLowerCase() }))
    .filter(b => b.email);
  if (barisBerisi.length === 0) return;

  // Staf hanya bisa edit baris milik mereka sendiri — SETIAP baris di rentang
  const bukanMilik = barisBerisi.find(b => b.email !== emailUser);
  if (bukanMilik) {
    _tolakEdit_(e, sheet, emailUser, 'baris milik ' + bukanMilik.email,
      '❌ Kamu hanya bisa edit baris milikmu sendiri.\n\n' +
      'Email kamu : ' + (emailUser || '(tidak terdeteksi)') + '\n' +
      'Email baris: ' + bukanMilik.email);
    return;
  }

  // Baris yang sudah terkunci (≥ SELISIH_MENIT_LOCK menit sejak jam pulang)
  // tidak boleh diubah lagi oleh staf. Ini penegakan yang sama dengan
  // _webIsLocked() di Web App, tapi untuk edit LANGSUNG di sheet — keduanya
  // memakai _barisSudahTerkunci() di Lock.js sebagai satu sumber kebenaran.
  //
  // Sengaja dicek di sini, bukan lewat proteksi range: memasang proteksi per
  // baris memakan ~2 menit (satu tulis ACL ≈ 40 detik di spreadsheet ini),
  // sedangkan guard ini berbiaya nol dan berlaku seketika, bukan menunggu
  // trigger per jam.
  //
  // Untuk edit pada kolom Pulang sendiri, yang dinilai adalah nilai LAMA.
  // Kalau memakai nilai baru, staf yang baru mengisi jam pulang dengan jam
  // yang sudah lewat akan langsung terkunci oleh entri-nya sendiri.
  // (Edit multi-sel tidak punya e.oldValue, jadi di sana nilai pulang saat
  // ini yang dinilai.)
  const satuSel = (row === rAkhir && col === cAkhir);
  const terkunci = barisBerisi.find(b => {
    const pulangDinilai = (satuSel && col === COL_PULANG)
      ? (e.oldValue !== undefined ? e.oldValue : '')
      : b.data[COL_PULANG - 1];
    return _barisSudahTerkunci(pulangDinilai, b.data[COL_MASUK - 1],
                               b.data[COL_TANGGAL - 1], new Date());
  });

  if (terkunci) {
    _tolakEdit_(e, sheet, emailUser, 'baris terkunci',
      '🔒 Baris ini sudah terkunci.\n\n' +
      'Penguncian berlaku ' + CONFIG.SELISIH_MENIT_LOCK +
      ' menit setelah jam pulang diisi.\n' +
      'Hubungi admin jika perlu koreksi.');
    Logger.log('🔒 Edit ditolak (baris terkunci): ' + emailUser + ' baris ' + terkunci.baris);
    return;
  }

  // Plan dan telat — aturan yang sama dengan Web App (lihat BATAS_TELAT_MENIT).
  // semuaBaris dibaca SETELAH edit, jadi yang dinilai adalah hasil akhirnya.
  //   1. Plan (S) tidak boleh diubah staf setelah jam masuk terisi.
  //   2. Jam masuk yang telat wajib punya alasan telat (U). Hanya dinilai bila
  //      edit menyentuh F atau U, supaya baris lama yang terlanjur begitu tidak
  //      menghalangi edit kolom lain (mis. jam pulang). Status selain Hadir
  //      (Sakit/Izin/...) tidak dinilai.
  if (menyentuh(COL_PLAN, COL_PLAN)) {
    const sudahMasuk = barisBerisi.find(b => _isFilled(b.data[COL_MASUK - 1]));
    if (sudahMasuk) {
      _tolakEdit_(e, sheet, emailUser, 'plan setelah jam masuk terisi',
        '🔒 Plan tidak bisa diubah setelah jam masuk diisi.\n\n' +
        'Hubungi admin kalau plan perlu dikoreksi.');
      Logger.log('🔒 Edit plan ditolak (sudah clock-in): ' + emailUser + ' baris ' + sudahMasuk.baris);
      return;
    }
  }
  if (menyentuh(COL_MASUK, COL_MASUK) || menyentuh(COL_TELAT, COL_TELAT)) {
    const tanpaAlasan = barisBerisi.find(b => {
      const status = String(b.data[COL_STATUS - 1] || '').trim();
      if (status !== '' && status !== 'Hadir') return false;
      return _telatWajibAlasan_(b.data[COL_PLAN - 1], b.data[COL_MASUK - 1]) &&
             String(b.data[COL_TELAT - 1] || '').trim() === '';
    });
    if (tanpaAlasan) {
      const teks = _teksTelat_(tanpaAlasan.data[COL_PLAN - 1], tanpaAlasan.data[COL_MASUK - 1]);
      _tolakEdit_(e, sheet, emailUser, 'telat tanpa alasan',
        menyentuh(COL_MASUK, COL_MASUK)
          ? '⏰ ' + teks + '.\n\nIsi alasan di kolom CATATAN TELAT dulu, lalu isi jam masuk lagi.'
          : '⏰ Alasan telat tidak boleh dikosongkan.\n\n' + teks + '.');
      Logger.log('⏰ Edit ditolak (telat tanpa alasan): ' + emailUser + ' baris ' + tanpaAlasan.baris);
      return;
    }
  }
  // Pulang lebih awal dari plan wajib punya alasan pulang awal (V). Sama
  // seperti telat: hanya dinilai bila edit menyentuh K atau V.
  if (menyentuh(COL_PULANG, COL_PULANG) || menyentuh(COL_PULANG_AWAL, COL_PULANG_AWAL)) {
    const tanpaAlasan = barisBerisi.find(b => {
      const status = String(b.data[COL_STATUS - 1] || '').trim();
      if (status !== '' && status !== 'Hadir') return false;
      return _pulangAwalWajibAlasan_(b.data[COL_PLAN - 1], b.data[COL_PULANG - 1]) &&
             String(b.data[COL_PULANG_AWAL - 1] || '').trim() === '';
    });
    if (tanpaAlasan) {
      const teks = _teksPulangAwal_(tanpaAlasan.data[COL_PLAN - 1], tanpaAlasan.data[COL_PULANG - 1]);
      _tolakEdit_(e, sheet, emailUser, 'pulang awal tanpa alasan',
        menyentuh(COL_PULANG, COL_PULANG)
          ? '🏁 ' + teks + '.\n\nIsi alasan di kolom CATATAN PULANG AWAL dulu, lalu isi jam pulang lagi.'
          : '🏁 Alasan pulang awal tidak boleh dikosongkan.\n\n' + teks + '.');
      Logger.log('🏁 Edit ditolak (pulang awal tanpa alasan): ' + emailUser + ' baris ' + tanpaAlasan.baris);
      return;
    }
  }

  _maybeLogJamEdit(e, emailUser, sheet, row, col);
  Logger.log('✓ Edit valid: ' + emailUser + ' baris ' + row);
}

// ── _maybeLogJamEdit — Catat ke audit log kalau yang diedit adalah kolom jam ──
// Dipanggil di akhir alur onEditInstalled untuk edit yang sudah lolos guard.
// Hanya log untuk kolom F-K (Masuk..Pulang) dan S (Plan). Edit kolom lain di-skip.
function _maybeLogJamEdit(e, emailUser, sheet, row, col) {
  const label = _kolomJamLabel(col);
  if (!label) return;  // bukan kolom jam — abaikan
  _logAuditJam_({
    email     : emailUser,
    sumber    : 'sheet',
    targetSheet: sheet.getName(),
    row       : row,
    kolomLabel: label,
    nilaiLama : e.oldValue,
    nilaiBaru : e.value,
  });
}

// ── _tolakEdit_ — Batalkan edit staf yang tidak sah + beri tahu ───────
// pesanAlert null = batalkan tanpa alert. Kalau pembatalannya tidak bisa
// lengkap (edit multi-sel), kejadiannya dicatat ke _AuditLog untuk admin.
function _tolakEdit_(e, sheet, emailUser, alasan, pesanAlert) {
  const lengkap = _batalkanEdit_(e, sheet);
  if (!lengkap) _logAuditPelanggaran_(emailUser, sheet, e.range, alasan);
  if (pesanAlert) {
    const tambahan = lengkap ? '' :
      '\n\n⚠ Edit beberapa sel sekaligus ini tidak bisa dikembalikan otomatis ' +
      'dan sudah dicatat untuk diperiksa admin.';
    try { SpreadsheetApp.getUi().alert(pesanAlert + tambahan); } catch(err) {}
  }
}

// ── _batalkanEdit_ — Kembalikan sel yang baru diedit ──────────────────
// Satu sel : sel rumus L–O dipulihkan RUMUSNYA (_pulihkanRumusSel_); sel lain
//            dikembalikan ke e.oldValue — sama dengan perilaku lama.
// Multi-sel: Google tidak memberi e.oldValue untuk edit multi-sel, jadi nilai
//            lama sel non-rumus tidak bisa dipulihkan. Versi lama menulis ''
//            ke SELURUH rentang — ikut menghapus rumus L–O dan data yang sah.
//            Sekarang rumus L–O di rentang itu dipulihkan, sel lain dibiarkan.
// Return: true kalau seluruh rentang berhasil dikembalikan.
function _batalkanEdit_(e, sheet) {
  const r0 = e.range.getRow(),     c0 = e.range.getColumn();
  const nr = e.range.getNumRows(), nc = e.range.getNumColumns();
  const kolomRumus = c => c >= COL_EFEKTIF && c <= COL_OT2;

  if (nr === 1 && nc === 1) {
    if (r0 > 3 && kolomRumus(c0) && _pulihkanRumusSel_(sheet, r0, c0)) return true;
    e.range.setValue(e.oldValue !== undefined ? e.oldValue : '');
    return true;
  }

  let lengkap = r0 > 3;
  for (let c = c0; c < c0 + nc; c++) {
    if (!kolomRumus(c)) { lengkap = false; continue; }
    for (let r = Math.max(r0, 4); r < r0 + nr; r++) {
      if (!_pulihkanRumusSel_(sheet, r, c)) lengkap = false;
    }
  }
  return lengkap;
}

// ── _pulihkanRumusSel_ — Kembalikan rumus L–O yang ditimpa staf ───────
// e.oldValue untuk sel rumus hanyalah HASIL hitungnya, bukan rumusnya.
// Menuliskannya kembali (perilaku versi lama untuk kolom L) mengganti rumus
// dengan angka mati, sehingga sel itu tidak menghitung ulang lagi walau jam
// masuk/pulang diubah.
//
// Rumusnya disalin dalam notasi R1C1 (relatif) dari baris lain bertanggal
// SAMA — baris-baris itu dibuat bersamaan oleh append yang sama, jadi versi
// rumusnya pasti sama dan perhitungannya persis seperti sebelum ditimpa.
// Rumus TIDAK dibuat ulang dari kode, supaya baris lama tidak ikut berganti
// ke versi rumus terbaru. Kalau tidak ada baris bertanggal sama, dipakai
// baris terdekat yang masih berumus.
// Return: true kalau rumus berhasil dipulihkan.
function _pulihkanRumusSel_(sheet, r, c) {
  const lastRow = sheet.getLastRow();
  if (r < 4 || r > lastRow) return false;

  const n       = lastRow - 3;
  const tanggal = sheet.getRange(4, COL_TANGGAL, n, 1).getValues();
  const rumus   = sheet.getRange(4, c, n, 1).getFormulasR1C1();
  const tglSel  = tanggal[r - 4][0];
  if (!(tglSel instanceof Date)) return false;   // bukan baris absensi

  let terdekat = -1, samaTanggal = -1;
  for (let i = 0; i < n; i++) {
    const baris = i + 4;
    if (baris === r || !rumus[i][0]) continue;
    const jarak = Math.abs(baris - r);
    if (terdekat === -1 || jarak < Math.abs(terdekat - r)) terdekat = baris;
    if (isSameDate(tanggal[i][0], tglSel) &&
        (samaTanggal === -1 || jarak < Math.abs(samaTanggal - r))) samaTanggal = baris;
  }

  const sumber = samaTanggal !== -1 ? samaTanggal : terdekat;
  if (sumber === -1) return false;
  sheet.getRange(r, c).setFormulaR1C1(rumus[sumber - 4][0]);
  return true;
}

// ── _logAuditPelanggaran_ — Catat edit tak sah yang tak bisa dipulihkan ─
// onEditInstalled jalan atas nama owner, jadi penulisan ke _AuditLog berhasil.
function _logAuditPelanggaran_(email, sheet, range, alasan) {
  try {
    _getAuditSheet_().appendRow([
      new Date(), email || '', 'sheet', sheet.getName(),
      range.getRow() + (range.getNumRows() > 1 ? '–' + range.getLastRow() : ''),
      range.getA1Notation(),
      'DITOLAK, tidak bisa dipulihkan otomatis (' + alasan + ')', '', '',
    ]);
  } catch(err) {
    Logger.log('⚠ _logAuditPelanggaran_ gagal: ' + err.message);
  }
}


// ── onOpen — Buat menu kustom saat spreadsheet dibuka ─────────────────
// CATATAN: onOpen adalah simple trigger — Google membatasi akses email user
// secara by-design untuk privasi. getEffectiveUser() dan getActiveUser()
// keduanya dapat return kosong untuk user non-owner.
// Solusi: tampilkan menu admin jika email tidak bisa dideteksi (kemungkinan admin)
// atau jika email memang terdaftar di ADMIN_EMAILS.
// Keamanan sesungguhnya dijaga di _requireAdmin() saat fungsi dijalankan.
function onOpen() {
  const ui = SpreadsheetApp.getUi();

  // Coba baca email — di simple trigger sering return '' untuk non-owner
  const email = (
    Session.getEffectiveUser().getEmail() ||
    Session.getActiveUser().getEmail()
  ).trim().toLowerCase();

  const adminList = CONFIG.ADMIN_EMAILS.map(a => a.toLowerCase());

  // Tampilkan menu admin jika:
  //   - email kosong (tidak bisa dideteksi = simple trigger limitation), ATAU
  //   - email memang ada di ADMIN_EMAILS
  // Non-admin yang emailnya terdeteksi tidak akan melihat menu ini.
  const showAdmin = !email || adminList.includes(email);

  // Menu staf — semua pengguna
  // ui.createMenu('📋 Absensi Saya')
  //   .addItem('📍 Ke baris saya hari ini',    'keBarisHariIni')
  //   .addSeparator()
  //   .addItem('✅ Stamp MASUK',               'stampMasuk')
  //   .addItem('☕ Stamp ISTIRAHAT 1 MULAI',   'stampIst1Mulai')
  //   .addItem('▶ Stamp ISTIRAHAT 1 SELESAI',  'stampIst1Selesai')
  //   .addItem('☕ Stamp ISTIRAHAT 2 MULAI',   'stampIst2Mulai')
  //   .addItem('▶ Stamp ISTIRAHAT 2 SELESAI',  'stampIst2Selesai')
  //   .addItem('🏁 Stamp PULANG',              'stampPulang')
  //   .addSeparator()
  //   .addItem('📊 Rekap absensi saya',        'cekRekapSaya')
  //   .addToUi();

  if (showAdmin) {
    ui.createMenu('⚙️ Admin')
      .addItem('📅 Buat Sheet Bulan Baru',    'buatSheetBulanBaru')
      .addItem('➕ Append Hari Ini (manual)',          'appendHariIni')
      .addItem('⏱️ Perbarui Rumus Regular Hours (Kolom M)', 'refreshFormulaRegularHours')
      .addItem('🌙 Append Besok (manual)',             'appendBesok')
      .addItem('🔒 Kunci Baris Hari Lewat (manual)',   'kunciBarisHariLewat')
      .addItem('🛡️ Perbaiki Proteksi Sheet',           'perbaikiProteksiSheet')
      // .addItem('🔄 Perbarui Rumus L–O (Backfill)',     'perbaruiRumusSemuaBaris')
      // .addItem('🎨 Warnai Ulang Baris (Minggu = merah)', 'highlightHariIni')
      .addSeparator()
      .addItem('📋 Rekap Per Bulan (Auto-Formula)',           'generateTemplateRekap')
      .addItem('📅 Tarik Data Lintas Bulan',              'buatSheetRentang')
      .addItem('🔒 Proteksi Sheet (Admin Only)',          'proteksiSheetManual')
      .addItem('➕ Append Tanggal Baru',               'appendTanggalBaru')
      .addItem('⏰ Setup Trigger',               'setupTrigger')
      .addItem('⚠️ Cek Belum Isi Masuk (manual)', 'cekBelumIsiMasuk')

      // .addItem('⚠️ Cek Belum Isi Pulang (manual)',    'cekBelumIsiPulang')
      // .addSeparator()
      // .addItem('👤 Perbarui Akses Admin',             'perbaruiEditorAdmin')
      .addToUi();
  }

  // Menu owner — hanya untuk pemilik spreadsheet (setup sekali)
  try {
    const ownerEmail = SpreadsheetApp.getActiveSpreadsheet().getOwner().getEmail().trim().toLowerCase();
    if (email && email === ownerEmail) {
      ui.createMenu('🔑 Owner')
        .addItem('🔧 Setup Trigger',          'setupTrigger')
        .addItem('🚀 Setup Awal',                'setupAwal')
        .addToUi();
    }
  } catch(e) {}
}

// ── setupTrigger — Daftarkan semua trigger harian ─────────────────────
// Hapus semua trigger lama (milik akun ini), lalu buat ulang 7 trigger:
//   tgl 1 05:00 → buatSheetBulanBaru()
//   22:00       → appendBesok()         (siapkan baris esok hari sebelum tengah malam)
//   06:00       → appendHariIni()       (jaring pengaman: append baris staf tiap pagi)
//   JAM_CEK_MASUK → cekBelumIsiMasuk()  (email staf belum absen masuk, kecuali Minggu)
//   00:05       → geserProteksiHarian()
//   tiap 2 jam  → rawatServer()         (audit Web App → _AuditLog)
//   onEdit      → onEditInstalled()     (guard proteksi, installable)
// Hanya owner file yang boleh menjalankan (lihat _pastikanPemasangOwner_).
function setupTrigger() {
  _requireAdmin();
  _pastikanPemasangOwner_();
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));

  // Tanggal 1 tiap bulan jam 05:00 — buat sheet bulan baru sebelum append
  ScriptApp.newTrigger('buatSheetBulanBaru')
    .timeBased().onMonthDay(1).atHour(5).create();

  // Setiap hari jam 22:00 — siapkan baris untuk BESOK agar staf shift malam/
  // dini hari (akses 00:00–06:00) sudah punya baris sebelum tengah malam.
  // Mencegah error "Baris hari ini belum tersedia" di web app.
  ScriptApp.newTrigger('appendBesok')
    .timeBased().everyDays(1).atHour(22).create();

  // Setiap hari jam 06:00 — append baris staf hari ini (jaring pengaman kalau
  // job 22:00 gagal; jika baris sudah dibuat semalam, otomatis di-skip)
  ScriptApp.newTrigger('appendHariIni')
    .timeBased().everyDays(1).atHour(6).create();

  // Setiap hari jam JAM_CEK_MASUK:MENIT_CEK_MASUK — kirim email summary staff
  // yang belum mengisi jam masuk. nearMinute() memberi presisi menit (Google
  // tetap menjalankan dalam jendela ±15 menit).
  ScriptApp.newTrigger('cekBelumIsiMasuk')
    .timeBased().everyDays(1)
    .atHour(CONFIG.JAM_CEK_MASUK)
    .nearMinute(CONFIG.MENIT_CEK_MASUK)
    .create();

  // Tengah malam — geser proteksi per staf dari baris kemarin ke baris hari
  // baru. Hanya setRange(), hitungan detik, nol tulis ACL. Tanpa ini staf
  // shift malam (00:00–06:00) tertolak sampai appendHariIni jalan jam 06:00,
  // karena baris besok dikunci admin-only sejak dibuat jam 22:00.
  ScriptApp.newTrigger('geserProteksiHarian')
    .timeBased().everyDays(1).atHour(0).nearMinute(5).create();

  // CATATAN: trigger per jam 'lockBarisWebSudahPulang' SENGAJA tidak
  // didaftarkan lagi. Penguncian setelah jam pulang kini ditegakkan dua lapis
  // yang berbiaya nol dan berlaku seketika:
  //   - Web App : _webIsLocked() menolak submit (WebAppServer.js)
  //   - Sheet   : onEditInstalled() di atas mengembalikan edit
  // Proteksi range per baris hanya menambah pencegahan keras dengan harga
  // ~2 menit per baris (satu tulis ACL ≈ 40 detik di spreadsheet ini) — kalau
  // dijalankan tiap jam itu ~30 menit runtime trigger per hari, mendekati
  // kuota harian, tanpa menutup celah yang belum tertutup. Fungsinya tetap
  // tersedia sebagai aksi manual di menu ⚙️ Admin.

  // Tiap 2 jam — pindahkan antrean audit Web App ke _AuditLog.
  // Lihat rawatServer().
  ScriptApp.newTrigger('rawatServer')
    .timeBased().everyHours(2).create();

  // onEdit installable — guard proteksi per email.
  // newTrigger('onEditInstalled') = nama FUNGSI yang akan dipanggil saat fire.
  // .onEdit()                     = jenis EVENT (edit). Method ini wajib.
  // Pakai nama fungsi 'onEditInstalled' (bukan 'onEdit') supaya Apps Script
  // tidak ikut mem-fire-nya sebagai SIMPLE trigger dengan permission terbatas.
  ScriptApp.newTrigger('onEditInstalled')
    .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet())
    .onEdit().create();

  try {
    SpreadsheetApp.getUi().alert(
      '✅ Trigger aktif!\n\n' +
      '• Tgl 1 tiap bulan 05:00 — buat sheet bulan baru\n' +
      '• Setiap hari 22:00 — siapkan baris untuk BESOK\n' +
      '• Setiap hari 06:00 — append baris hari ini (jaring pengaman)\n' +
      '• Setiap hari 00:05 — geser proteksi per staf ke baris hari baru\n' +
      '• Tiap 2 jam — kirim audit Web App ke _AuditLog\n' +
      '• Setiap hari jam ' + CONFIG.JAM_CEK_MASUK + ':' +
        ('0' + CONFIG.MENIT_CEK_MASUK).slice(-2) + ' — cek belum isi masuk\n' +
      '• onEdit — guard proteksi per email + kunci ' +
        CONFIG.SELISIH_MENIT_LOCK + ' menit setelah pulang\n\n' +
      'Trigger per jam "lock baris sudah pulang" tidak lagi dipasang —\n' +
      'penguncian kini ditegakkan seketika lewat onEdit & Web App.'
    );
  } catch(e) {}
}

// ── setupAwal — Inisialisasi satu kali saat pertama setup ─────────────
// Urutan: proteksi Master_Data → trigger → buat sheet bulan ini → append hari ini
// Jalankan sekali oleh HRD/admin saat pertama kali menggunakan sistem
function setupAwal() {
  _requireAdmin();
  _pastikanPemasangOwner_();   // sebelum setupProteksiMaster, supaya tidak setengah jalan
  try {
    setupProteksiMaster();
    setupTrigger();
    buatSheetBulanBaru();

    SpreadsheetApp.getUi().alert(
      '✅ Setup selesai!\n\n' +
      'Sistem sudah aktif:\n' +
      '• Sheet bulan ini sudah dibuat\n' +
      '• Baris hari ini sudah di-append\n' +
      '• Trigger harian aktif\n' +
      '• onEdit guard aktif\n\n' +
      'Langkah selanjutnya:\n' +
      '1. Share file ke staf (akses: Editor)\n' +
      '2. Minta staf test klik menu "📋 Absensi Saya"\n' +
      '3. Test stamp masuk/pulang'
    );
  } catch(e) {
    SpreadsheetApp.getUi().alert('❌ Error: ' + e.message);
    Logger.log('Error setupAwal: ' + e.message);
  }
}

function hapusSemuaTrigger() {
  _requireAdmin();
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
}

// ── rawatServer — Trigger tiap 2 jam (jalan sebagai owner) ────────────
// Web App jalan atas nama staf, yang tidak bisa menulis _AuditLog. Catatan
// auditnya dititipkan ke antrean CacheService (lihat Config.js); trigger ini
// memindahkan antrean itu ke _AuditLog.
// Interval 2 jam jauh di bawah umur cache (6 jam), jadi antrean tidak sempat
// kedaluwarsa walau satu lintasan terlewat.
function rawatServer() {
  _requireAdmin();
  const n = _kirimAntreanAudit_();
  Logger.log('rawatServer: ' + n + ' baris audit Web App dipindahkan ke _AuditLog');
  return n;
}

// Pasang trigger rawatServer kalau belum ada, supaya divisi yang sudah jalan
// tidak perlu menjalankan Setup Trigger ulang setelah update kode. Hanya owner
// yang memasang (trigger milik akun lain tidak terlihat dan bisa dobel, lihat
// _pastikanPemasangOwner_). Dipanggil dari appendHariIni (trigger 06:00).
function _pastikanTriggerRawat_() {
  try {
    const owner = _emailOwnerFile_();
    let saya = '';
    try { saya = Session.getEffectiveUser().getEmail().trim().toLowerCase(); } catch (e) {}
    if (!owner || saya !== owner) return;
    const sudahAda = ScriptApp.getProjectTriggers()
      .some(t => t.getHandlerFunction() === 'rawatServer');
    if (sudahAda) return;
    ScriptApp.newTrigger('rawatServer').timeBased().everyHours(2).create();
    Logger.log('⏰ Trigger rawatServer (tiap 2 jam) dipasang otomatis');
  } catch (e) {
    Logger.log('⚠ pasang trigger rawatServer gagal: ' + e.message);
  }
}
