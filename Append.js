// ═══════════════════════════════════════════════════════════════════════
// APPEND.JS — Penambahan baris harian + tampilan sheet
// TEST 5
// Berisi:
//   appendHariIni()      — append baris staf untuk hari ini (jaring pengaman 06:00)
//   appendBesok()        — append baris staf untuk besok (trigger 22:00)
//   _appendUntukTanggal()— inti append untuk satu tanggal (dipakai keduanya)
//   highlightHariIni()   — warnai baris hari ini (kuning) dan lewat (abu)
//   groupByToday()       — collapse baris hari lama, buka hari ini
//   refreshFormulaRegularHours() — re-pasang HANYA kolom M di semua sheet absensi
//   kunciBarisHariLewat()— menu manual: kunci semua baris hari lewat sekarang
// ═══════════════════════════════════════════════════════════════════════

// ── appendHariIni — Append baris staf untuk HARI INI ──────────────────
// Dipanggil otomatis pukul 06:00 via trigger (jaring pengaman), atau manual
// oleh HRD. Inti logikanya ada di _appendUntukTanggal(); di sini hanya guard
// admin, lock anti-paralel, dan notifikasi UI.
function appendHariIni() {
  _requireAdmin();
  _pastikanTriggerRawat_();   // pasang trigger rawatServer kalau belum ada (owner saja)

  // Lock: cegah eksekusi paralel (trigger + admin manual klik bersamaan)
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    Logger.log('⚠ appendHariIni: tidak bisa acquire lock dalam 30s — skip.');
    return;
  }

  try {
    const r = _appendUntukTanggal(getToday());
    try {
      SpreadsheetApp.getUi().alert(
        '✅ Append hari ini selesai!\n' +
        r.tglStr + ' (' + r.namaHari + ')\n\n' +
        r.hasil.join('\n')
      );
    } catch(e) {
      // Dipanggil dari trigger — tidak ada UI
    }
  } finally {
    lock.releaseLock();
  }
}

// ── appendBesok — Append baris staf untuk BESOK (hari ini + 1) ─────────
// Dipanggil otomatis pukul 22:00 via trigger, atau manual oleh HRD.
// Tujuannya: baris untuk esok hari sudah tersedia SEBELUM tengah malam,
// sehingga staf shift malam/dini hari (akses 00:00–06:00) tidak menemui
// error "Baris hari ini belum tersedia" di web app.
//
// Jika besok menyeberang ke bulan baru, sheet bulan itu mungkin belum ada
// (trigger buatSheetBulanBaru baru jalan tanggal 1 jam 05:00). Karena itu
// kita pastikan dulu sheet bulan target dibuat sebelum append.
function appendBesok() {
  _requireAdmin();

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    Logger.log('⚠ appendBesok: tidak bisa acquire lock dalam 30s — skip.');
    return;
  }

  try {
    const today    = getToday();
    const tomorrow = new Date(
      today.getFullYear(), today.getMonth(), today.getDate() + 1, 12, 0, 0
    );

    // Lintas bulan → pastikan sheet bulan besok ada lebih dulu.
    if (tomorrow.getMonth() !== today.getMonth()
        || tomorrow.getFullYear() !== today.getFullYear()) {
      const dibuat = _buatSheetBulanUntuk(tomorrow);
      Logger.log('appendBesok: siapkan sheet bulan baru →\n' + dibuat.join('\n'));
    }

    const r = _appendUntukTanggal(tomorrow);
    try {
      SpreadsheetApp.getUi().alert(
        '✅ Append besok selesai!\n' +
        r.tglStr + ' (' + r.namaHari + ')\n\n' +
        r.hasil.join('\n')
      );
    } catch(e) {
      // Dipanggil dari trigger — tidak ada UI
    }
  } finally {
    lock.releaseLock();
  }
}

// ── _appendUntukTanggal — Inti append baris untuk satu tanggal ────────
// Dipakai bersama oleh appendHariIni() (target = hari ini) dan appendBesok()
// (target = besok). Untuk tiap divisi:
//   1. Ambil daftar staf aktif dari Master_Data
//   2. Cek duplikat (skip jika tanggal target sudah ada di sheet)
//   3. Append baris kosong per staf dengan formula L–O
//   4. Pasang validasi dan proteksi baris baru
// CATATAN: tidak melakukan guard admin / lock — itu tanggung jawab pemanggil.
// Return: { tglStr, namaHari, hasil[] } untuk notifikasi UI.
function _appendUntukTanggal(targetDate) {
  const ss     = SpreadsheetApp.getActiveSpreadsheet();
  const master = ss.getSheetByName(CONFIG.SHEET_MASTER);
  if (!master) {
    Logger.log('❌ Master_Data tidak ditemukan.');
    return { tglStr: '', namaHari: '', hasil: ['❌ Master_Data tidak ditemukan.'] };
  }

  const today    = getToday();
  const isToday  = isSameDate(targetDate, today);
  const tglStr   = Utilities.formatDate(targetDate, CONFIG.TIMEZONE, 'dd/MM/yyyy');
  const namaHari = Utilities.formatDate(targetDate, CONFIG.TIMEZONE, 'EEEE');

  // ── Proteksi hari lampau — dijalankan LEBIH DULU, terlepas dari data staf ──
  // Sengaja ditaruh di atas pembacaan Master_Data dan di atas guard
  // "tidak ada staf aktif" di bawah. Mengunci baris hari lalu tidak ada
  // hubungannya dengan ada/tidaknya staf aktif; kalau ditaruh di dalam loop
  // append, Master_Data yang kosong/salah konfigurasi diam-diam menghentikan
  // proteksi sama sekali.
  // HANYA saat append hari ini: untuk tanggal masa depan (appendBesok),
  // "sebelum target" mencakup baris hari ini yang TIDAK boleh ikut dikunci.
  if (isToday) _jalankanProteksiHariLewat(today);

  // Ambil semua staf aktif
  const masterData = master.getRange(MASTER_RANGE).getValues()
    .filter(r =>
      r[MCOL_DIVISI] !== '' && r[MCOL_NAMA] !== '' &&
      String(r[MCOL_AKTIF]).trim().toUpperCase() === 'TRUE'
    );

  if (masterData.length === 0) {
    Logger.log('Tidak ada staf aktif di Master_Data.');
    return { tglStr, namaHari, hasil: ['⚠ Tidak ada staf aktif di Master_Data'] };
  }

  // Kelompokkan per divisi (case-insensitive)
  const stafPerDivisi = {};
  for (const k of masterData) {
    const div = String(k[MCOL_DIVISI]).trim().toUpperCase();
    if (!stafPerDivisi[div]) stafPerDivisi[div] = [];
    stafPerDivisi[div].push({
      nama : String(k[MCOL_NAMA]).trim(),
      email: String(k[MCOL_EMAIL]).trim(),
    });
  }

  // Warna baris sesuai posisi tanggal: kuning kalau hari ini, muted kalau
  // bukan (mis. baris besok yang dibuat malam ini). highlightHariIni() akan
  // mewarnai ulang menjadi kuning saat tanggal itu benar-benar tiba.
  const bgLocked  = isToday ? '#FFF9C4' : '#F1EFE8';
  const bgEdit    = isToday ? '#FFF9C4' : '#FFFFFF';
  const bgFormula = isToday ? '#FFF9C4' : '#EEEDFE';

  const hasil = [];

  for (const divisi of CONFIG.DIVISI) {
   // try/catch per divisi: satu divisi gagal (mis. kuota proteksi habis) tidak
   // boleh membatalkan append divisi lain di CONFIG.DIVISI.
   try {
    const sheet = getSheetAktifDivisi(divisi, targetDate);
    if (!sheet) {
      hasil.push('⚠ ' + divisi + ': sheet tidak ditemukan');
      continue;
    }

    // Proteksi hari lampau sudah dijalankan di atas, sebelum guard staf-kosong.

    const staf = stafPerDivisi[divisi.toUpperCase()] || [];
    if (staf.length === 0) {
      hasil.push('⚠ ' + divisi + ': tidak ada staf aktif');
      continue;
    }

    // Cegah duplikat — skip jika tanggal target sudah ada di sheet
    const existingData = sheet.getLastRow() > 3
      ? sheet.getRange(4, 1, sheet.getLastRow() - 3, 1).getValues()
      : [];

    const sudahAda = existingData.some(r => {
      const tgl = r[0];
      return tgl instanceof Date && isSameDate(tgl, targetDate);
    });

    if (sudahAda) {
      // Baris sudah ada — TAPI jangan langsung continue. Pengecekan lama cuma
      // bertanya "apakah tanggal ini ada?", lalu skip seluruh divisi termasuk
      // proteksinya. Akibatnya jaring pengaman jam 06:00 lumpuh persis di
      // kasus yang perlu ditambal: appendBesok jam 22:00 berhasil menulis
      // barisnya lalu mati saat memasang proteksi, dan appendHariIni melihat
      // baris sudah ada sehingga menyimpulkan pekerjaan beres. Hari itu
      // permanen tanpa proteksi A:D dan L:Q.
      // Sekarang: baris memang dilewati, tapi proteksi tetap dipastikan.
      const prot = _pastikanProteksiSheet(sheet, divisi);
      hasil.push('⚠ ' + divisi + ': ' + tglStr + ' sudah ada — baris dilewati' +
                 (prot && prot.pesan ? '\n     proteksi: ' + prot.pesan : ''));
      continue;
    }

    // Siapkan baris baru: A–D terisi, semua kolom lain kosong
    // (L–O diisi rumus di bawah oleh _pasangFormulaBaris)
    const newRows = staf.map(s => _barisAbsensiKosong(targetDate, namaHari, s.nama, s.email));

    const insertAt = sheet.getLastRow() + 1;
    sheet.getRange(insertAt, 1, newRows.length, TOTAL_COL).setValues(newRows);

    // Format tanggal kolom A
    sheet.getRange(insertAt, COL_TANGGAL, newRows.length, 1).setNumberFormat('DD/MM/YYYY');

    // Warna kolom
    sheet.getRange(insertAt, COL_TANGGAL, newRows.length, _lebarKolom(COL_TANGGAL, COL_EMAIL))
      .setBackground(bgLocked).setFontColor('#5F5E5A');  // A:D terkunci
    sheet.getRange(insertAt, COL_STATUS,  newRows.length, _lebarKolom(COL_STATUS, COL_PULANG))
      .setBackground(bgEdit).setFontColor('#2C2C2A');    // E:K editable
    sheet.getRange(insertAt, COL_EFEKTIF, newRows.length, _lebarKolom(COL_EFEKTIF, COL_OT2))
      .setBackground(bgFormula).setFontColor('#534AB7').setFontWeight('bold'); // L:O formula
    sheet.getRange(insertAt, COL_NOTE,    newRows.length, _lebarKolom(COL_NOTE, COL_SUNDAY))
      .setBackground(bgEdit).setFontColor('#2C2C2A');    // P:Q admin
    sheet.getRange(insertAt, COL_KETERANGAN, newRows.length, 1)
      .setBackground(bgEdit).setFontColor('#2C2C2A');    // R: Keterangan
    sheet.getRange(insertAt, COL_PLAN, newRows.length, 1)
      .setBackground(bgFormula).setFontColor('#085041').setFontWeight('bold'); // S: Plan
    sheet.getRange(insertAt, COL_DEVICE, newRows.length, 1)
      .setBackground(bgEdit).setFontColor('#2C2C2A');    // T: Device
    sheet.getRange(insertAt, COL_TELAT, newRows.length, _lebarKolom(COL_TELAT, COL_PULANG_AWAL))
      .setBackground(bgEdit).setFontColor('#E65100');    // U:V Catatan Telat/Pulang Awal

    // Border
    sheet.getRange(insertAt, 1, newRows.length, TOTAL_COL)
      .setBorder(true,true,true,true,true,true,
        '#B0D9C8', SpreadsheetApp.BorderStyle.SOLID);

    // Pasang formula per baris
    _pasangFormulaBaris(sheet, insertAt, newRows.length);

    // Format kolom jam sebagai [h]:mm
    sheet.getRange(insertAt, COL_EFEKTIF,     newRows.length, 1).setNumberFormat('[h]:mm');
    sheet.getRange(insertAt, COL_REGULAR_JAM, newRows.length, 1).setNumberFormat('[h]:mm');
    sheet.getRange(insertAt, COL_OT1,         newRows.length, 1).setNumberFormat('[h]:mm');
    sheet.getRange(insertAt, COL_OT2,         newRows.length, 1).setNumberFormat('[h]:mm');

    setupValidasiBaris(sheet, insertAt, newRows.length);
    const prot = proteksiBarisBaru(sheet, divisi);

    hasil.push('✓ ' + divisi + ' (' + sheet.getName() + '): ' +
               staf.length + ' staf — ' + tglStr +
               (prot && prot.pesan ? '\n     proteksi: ' + prot.pesan : ''));
    Logger.log('Append selesai: ' + divisi + ' — ' + tglStr);
   } catch(e) {
    hasil.push('❌ ' + divisi + ': ' + e.message);
    Logger.log('_appendUntukTanggal gagal di ' + divisi + ': ' + e.message);
   }
  }

  groupByToday();
  highlightHariIni();

  Logger.log('_appendUntukTanggal selesai: ' + tglStr + '\n' + hasil.join('\n'));

  return { tglStr, namaHari, hasil };
}

// ── appendTanggalBaru — Append hari berikutnya setelah tanggal terakhir ─
// Dipanggil manual oleh admin dari menu ⚙ Admin.
// Untuk tiap sheet divisi: cari tanggal terakhir di kolom A,
// lalu append baris untuk tanggal berikutnya (lastDate + 1 hari).
// Berguna ketika trigger harian gagal atau admin perlu mengejar hari yang terlewat.
function appendTanggalBaru() {
  _requireAdmin();
  let ui;
  try { ui = SpreadsheetApp.getUi(); } catch(e) { return; }

  // Lock: cegah eksekusi paralel dengan appendHariIni / instance kedua
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    ui.alert('⚠ Append sedang berjalan. Coba lagi beberapa detik.');
    return;
  }

  try {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // Ambil staf aktif dari Master_Data
  const master = ss.getSheetByName(CONFIG.SHEET_MASTER);
  if (!master) { ui.alert('❌ Sheet Master_Data tidak ditemukan.'); return; }

  const stafPerDivisi = {};
  master.getRange(MASTER_RANGE).getValues()
    .filter(r => r[MCOL_DIVISI] !== '' && r[MCOL_NAMA] !== '' &&
                 String(r[MCOL_AKTIF]).trim().toUpperCase() === 'TRUE')
    .forEach(r => {
      const div = String(r[MCOL_DIVISI]).trim().toUpperCase();
      if (!stafPerDivisi[div]) stafPerDivisi[div] = [];
      stafPerDivisi[div].push({ nama: String(r[MCOL_NAMA]).trim(), email: String(r[MCOL_EMAIL]).trim() });
    });

  // Step 1: preview — tentukan tanggal yang akan di-append per divisi
  const rencana = [];
  const preview = [];

  for (const divisi of CONFIG.DIVISI) {
    const sheet = getSheetAktifDivisi(divisi);
    if (!sheet) { preview.push('⚠ ' + divisi + ': sheet tidak ditemukan'); continue; }

    const lastRow = sheet.getLastRow();
    if (lastRow < 4) { preview.push('⚠ ' + divisi + ': belum ada data'); continue; }

    // Cari tanggal terakhir dari baris paling bawah ke atas
    const colA = sheet.getRange(4, 1, lastRow - 3, 1).getValues();
    let lastDate = null;
    for (let i = colA.length - 1; i >= 0; i--) {
      if (colA[i][0] instanceof Date) { lastDate = colA[i][0]; break; }
    }
    if (!lastDate) { preview.push('⚠ ' + divisi + ': tidak ada tanggal valid'); continue; }

    // Tanggal baru = lastDate + 1 hari
    const nextDate = new Date(
      lastDate.getFullYear(), lastDate.getMonth(), lastDate.getDate() + 1, 12, 0, 0
    );
    const nextNorm = new Date(nextDate.getFullYear(), nextDate.getMonth(), nextDate.getDate());
    const nextStr  = Utilities.formatDate(nextDate, CONFIG.TIMEZONE, 'dd/MM/yyyy');
    const namaHari = Utilities.formatDate(nextDate, CONFIG.TIMEZONE, 'EEEE');

    // Jika nextDate menyeberang ke bulan baru, sheet target harus sheet bulan itu
    // — bukan sheet bulan lama yang sedang kita baca lastDate-nya.
    let targetSheet = sheet;
    if (nextDate.getMonth() !== lastDate.getMonth()
        || nextDate.getFullYear() !== lastDate.getFullYear()) {
      targetSheet = getSheetAktifDivisi(divisi, nextDate);
      if (!targetSheet || targetSheet === sheet) {
        const bulanTarget = Utilities.formatDate(nextDate, CONFIG.TIMEZONE, 'MMM yyyy');
        preview.push('⚠ ' + divisi + ': sheet bulan ' + bulanTarget +
                     ' belum ada — jalankan "Buat Sheet Bulan Baru" dulu');
        continue;
      }
    }

    // Cek duplikat — pakai data dari targetSheet (bisa beda sheet jika lintas bulan)
    const targetLastRow = targetSheet.getLastRow();
    const targetColA = targetLastRow > 3
      ? targetSheet.getRange(4, 1, targetLastRow - 3, 1).getValues()
      : [];
    const sudahAda = targetColA.some(r => {
      const d = r[0];
      if (!(d instanceof Date)) return false;
      return new Date(d.getFullYear(), d.getMonth(), d.getDate()).getTime() === nextNorm.getTime();
    });
    if (sudahAda) { preview.push('⚠ ' + divisi + ': ' + nextStr + ' sudah ada'); continue; }

    const staf = stafPerDivisi[divisi.toUpperCase()] || [];
    if (staf.length === 0) { preview.push('⚠ ' + divisi + ': tidak ada staf aktif'); continue; }

    rencana.push({ divisi, sheet: targetSheet, nextDate, namaHari, nextStr, staf });
    preview.push('✓ ' + divisi + ' (' + targetSheet.getName() + '): append ' +
                 nextStr + ' (' + namaHari + ') — ' + staf.length + ' staf');
  }

  if (rencana.length === 0) {
    ui.alert('⚠ Tidak ada yang perlu di-append.\n\n' + preview.join('\n'));
    return;
  }

  // Konfirmasi sebelum eksekusi
  const konfirmasi = ui.alert(
    '📅 Konfirmasi Append Tanggal Baru',
    preview.join('\n') + '\n\nLanjutkan?',
    ui.ButtonSet.YES_NO
  );
  if (konfirmasi !== ui.Button.YES) return;

  // Step 2: eksekusi append per divisi
  const hasil = [];
  const today  = getToday();

  for (const { divisi, sheet, nextDate, namaHari, nextStr, staf } of rencana) {
    const auto = (CONFIG.AUTO_ABSENSI || {})[divisi.toUpperCase()] || null;

    const newRows = staf.map(s => {
      const row = _barisAbsensiKosong(nextDate, namaHari, s.nama, s.email);
      if (auto) {
        row[COL_STATUS - 1] = auto.status      || '';
        row[COL_MASUK  - 1] = auto.masuk       || '';
        row[COL_IST1_M - 1] = auto.ist1Mulai   || '';
        row[COL_IST1_S - 1] = auto.ist1Selesai || '';
        row[COL_IST2_M - 1] = auto.ist2Mulai   || '';
        row[COL_IST2_S - 1] = auto.ist2Selesai || '';
        row[COL_PULANG - 1] = auto.pulang      || '';
      }
      return row;
    });

    const insertAt = sheet.getLastRow() + 1;
    sheet.getRange(insertAt, 1, newRows.length, TOTAL_COL).setValues(newRows);
    sheet.getRange(insertAt, COL_TANGGAL, newRows.length, 1).setNumberFormat('DD/MM/YYYY');

    if (auto) {
      [COL_MASUK, COL_IST1_M, COL_IST1_S, COL_IST2_M, COL_IST2_S, COL_PULANG]
        .forEach(col => sheet.getRange(insertAt, col, newRows.length, 1).setNumberFormat('HH:mm'));
    }

    // Warna sesuai posisi tanggal relatif terhadap hari ini
    const isToday   = isSameDate(nextDate, today);
    const bgLocked  = isToday ? '#FFF9C4' : '#F1EFE8';
    const bgEdit    = isToday ? '#FFF9C4' : '#FFFFFF';
    const bgFormula = isToday ? '#FFF9C4' : '#EEEDFE';

    sheet.getRange(insertAt, COL_TANGGAL, newRows.length, _lebarKolom(COL_TANGGAL, COL_EMAIL))
      .setBackground(bgLocked).setFontColor('#5F5E5A');
    sheet.getRange(insertAt, COL_STATUS,  newRows.length, _lebarKolom(COL_STATUS, COL_PULANG))
      .setBackground(bgEdit).setFontColor('#2C2C2A');
    sheet.getRange(insertAt, COL_EFEKTIF, newRows.length, _lebarKolom(COL_EFEKTIF, COL_OT2))
      .setBackground(bgFormula).setFontColor('#534AB7').setFontWeight('bold');
    sheet.getRange(insertAt, COL_NOTE,    newRows.length, _lebarKolom(COL_NOTE, COL_SUNDAY))
      .setBackground(bgEdit).setFontColor('#2C2C2A');
    sheet.getRange(insertAt, COL_KETERANGAN, newRows.length, 1).setBackground(bgEdit).setFontColor('#2C2C2A');
    sheet.getRange(insertAt, COL_TELAT, newRows.length, _lebarKolom(COL_TELAT, COL_PULANG_AWAL))
      .setBackground(bgEdit).setFontColor('#E65100');  // U:V Catatan Telat/Pulang Awal
    sheet.getRange(insertAt, 1,  newRows.length, TOTAL_COL)
      .setBorder(true,true,true,true,true,true,'#B0D9C8',SpreadsheetApp.BorderStyle.SOLID);

    _pasangFormulaBaris(sheet, insertAt, newRows.length);
    sheet.getRange(insertAt, COL_EFEKTIF,     newRows.length, 1).setNumberFormat('[h]:mm');
    sheet.getRange(insertAt, COL_REGULAR_JAM, newRows.length, 1).setNumberFormat('[h]:mm');
    sheet.getRange(insertAt, COL_OT1,         newRows.length, 1).setNumberFormat('[h]:mm');
    sheet.getRange(insertAt, COL_OT2,         newRows.length, 1).setNumberFormat('[h]:mm');

    setupValidasiBaris(sheet, insertAt, newRows.length);
    proteksiBarisBaru(sheet, divisi);

    hasil.push('✓ ' + divisi + ': ' + nextStr + ' (' + namaHari + ') — ' + staf.length + ' staf');
    Logger.log('appendTanggalBaru: ' + divisi + ' — ' + nextStr);
  }

  groupByToday();
  highlightHariIni();
  ui.alert('✅ Append selesai!\n\n' + hasil.join('\n'));
  } finally {
    lock.releaseLock();
  }
}

// ── highlightHariIni — Warnai baris berdasarkan tanggal ───────────────
// Kuning = hari ini,  Abu = sudah lewat
function highlightHariIni() {
  const today = getToday();

  for (const divisi of CONFIG.DIVISI) {
    const sheet = getSheetAktifDivisi(divisi);
    if (!sheet) continue;

    const data    = sheet.getDataRange().getValues();
    const lastRow = sheet.getLastRow();
    if (lastRow < 4) continue;

    for (let r = 4; r <= lastRow; r++) {
      const val = data[r - 1][0];
      if (!val || !(val instanceof Date)) continue;

      // Hari Minggu → seluruh baris merah. Dicek paling awal supaya menimpa
      // warna kuning (hari ini) / abu (lewat). Kolom B menyimpan 'Sunday'.
      const hari = String(data[r - 1][1]).trim();
      if (hari === 'Sunday') {
        sheet.getRange(r, 1, 1, TOTAL_COL)
          .setBackground('#FFCDD2').setFontColor('#B71C1C');
        continue;
      }

      const lebarAD = _lebarKolom(COL_TANGGAL, COL_EMAIL);       // A:D
      const lebarEK = _lebarKolom(COL_STATUS, COL_PULANG);       // E:K
      const lebarMQ = _lebarKolom(COL_REGULAR_JAM, COL_SUNDAY);  // M:Q
      if (isSameDate(val, today)) {
        sheet.getRange(r, COL_TANGGAL,     1, lebarAD).setBackground('#FFF9C4');
        sheet.getRange(r, COL_STATUS,      1, lebarEK).setBackground('#FFF9C4');
        sheet.getRange(r, COL_EFEKTIF,     1, 1).setBackground('#FFF9C4');
        sheet.getRange(r, COL_REGULAR_JAM, 1, lebarMQ).setBackground('#FFF9C4');
      } else if (isPast(val, today)) {
        sheet.getRange(r, COL_TANGGAL,     1, lebarAD).setBackground('#F1EFE8');
        sheet.getRange(r, COL_STATUS,      1, lebarEK).setBackground('#F8F8F8');
        sheet.getRange(r, COL_EFEKTIF,     1, 1).setBackground('#EEEDFE');
        sheet.getRange(r, COL_REGULAR_JAM, 1, lebarMQ).setBackground('#F8F8F8');
      }
    }
  }
  Logger.log('Highlight selesai.');
}

// ── groupByToday — Collapse baris lama, buka baris hari ini ──────────
// TargetSheet opsional — jika null, proses semua sheet divisi aktif
function groupByToday(targetSheet) {
  const today  = getToday();
  const sheets = targetSheet
    ? [targetSheet]
    : CONFIG.DIVISI.map(d => getSheetAktifDivisi(d)).filter(s => s);

  for (const sheet of sheets) {
    const data    = sheet.getDataRange().getValues();
    const lastCol = sheet.getLastColumn();

    // Reset grouping lama
    try { sheet.expandAllRowGroups(); } catch(e) {}
    try {
      const rng = sheet.getDataRange();
      for (let i = 0; i < 3; i++) {
        try { rng.shiftRowGroupDepth(-1); } catch(e) { break; }
      }
    } catch(e) {}

    // Temukan baris pertama hari ini
    let firstRowToday = -1;
    for (let i = 3; i < data.length; i++) {
      const val = data[i][0];
      if (!val || !(val instanceof Date)) continue;
      if (isSameDate(val, today)) { firstRowToday = i + 1; break; }
    }

    const groupEnd = firstRowToday === -1
      ? sheet.getLastRow()
      : firstRowToday - 1;

    if (groupEnd >= 4) {
      const groupStart  = 4;
      const groupLength = groupEnd - groupStart + 1;
      sheet.getRange(groupStart, 1, groupLength, lastCol).shiftRowGroupDepth(1);
    }

    try { sheet.collapseAllRowGroups(); } catch(e) {}

    Logger.log(
      sheet.getName() + ': group baris 4–' + groupEnd +
      (firstRowToday > -1 ? ', hari ini mulai baris ' + firstRowToday : ' (semua)')
    );
  }
}

// ── REGULAR_PAID_OFF_NOTES — NOTE yang grant Regular Hours penuh ──────
// Baris dengan salah satu NOTE ini (kolom P) dibayar REGULAR_DAYS jam tanpa
// harus ada jam kerja (kolom L boleh 0). Dipakai oleh _formulaRegularHours().
const REGULAR_PAID_OFF_NOTES = [
  'RED DAY', 'RED DAY DOUBLE', 'SAVING DAY RED DAY/SUNDAY',
  'SWAP RED DAY', 'VACATION PAID', 'FLEX DAY',
  'ADDITIONAL PAID', 'MATERNITY LEAVE', 'SICK PAID',
];

// ── _formulaRegularHours — Private: string formula kolom M ────────────
// SATU sumber kebenaran untuk rumus Regular Hours. Dipakai oleh
// _pasangFormulaBaris() (baris baru) dan refreshFormulaRegularHours()
// (baris lama) supaya keduanya tidak pernah beda versi.
// Precedence:
//  1. NOTE (P) ∈ REGULAR_PAID_OFF_NOTES → REGULAR_DAYS jam (Saturday maupun hari lain)
//  2. Saturday normal → cap di REGULAR_DAYS kalau Jam Efektif (L) >= SATURDAY, else L
//  3. Weekday normal → cap di REGULAR_DAYS kalau Jam Efektif (L) >= REGULAR_DAYS, else L
// CATATAN: Status (E) TIDAK lagi ikut menentukan. Cabang lama
// IF(E="Red Day", REGULAR_DAYS/24, ...) sengaja dihapus — Red Day hanya dibayar
// penuh kalau NOTE-nya memang ada di daftar paid-off di atas.
function _formulaRegularHours(r) {
  const b    = columnToLetter(COL_HARI)    + r;
  const l    = columnToLetter(COL_EFEKTIF) + r;
  const note = columnToLetter(COL_NOTE)    + r;
  const REG = `${CONFIG.DAYS_HOUR.REGULAR_DAYS}/24`;
  const SAT = `${CONFIG.DAYS_HOUR.SATURDAY}/24`;

  // OR(P="RED DAY", P="VACATION PAID", ...) — true kalau NOTE = paid-off
  const noteIsPaidOff =
    `OR(${REGULAR_PAID_OFF_NOTES.map(v => `${note}="${v}"`).join(',')})`;

  return `=IF(${noteIsPaidOff},` +
           `IF(${b}="Saturday",${REG},${REG}),` +
         `IF(${b}="Saturday",` +
           `IF(${l}>=${SAT},${REG},${l}),` +
         `IF(${l}>=${REG},${REG},${l})))`;
}

// ── _pasangFormulaBaris — Private: set formula L, M, N, O ─────────────
// Dipanggil oleh appendHariIni() dan generateFullMonth()
function _pasangFormulaBaris(sheet, startRow, numRows) {
  // Huruf kolom diturunkan dari COL_* (Config.js), bukan ditulis mati —
  // supaya rumus ikut benar kalau posisi kolom digeser.
  const huruf = {
    a: columnToLetter(COL_TANGGAL), b: columnToLetter(COL_HARI),
    e: columnToLetter(COL_STATUS),  f: columnToLetter(COL_MASUK),
    g: columnToLetter(COL_IST1_M),  h: columnToLetter(COL_IST1_S),
    i: columnToLetter(COL_IST2_M),  j: columnToLetter(COL_IST2_S),
    k: columnToLetter(COL_PULANG),  q: columnToLetter(COL_SUNDAY),
  };
  for (let r = startRow; r < startRow + numRows; r++) {
    // Catatan: L (Jam Efektif) dan P (NOTE) tidak lagi dipakai di sini —
    // rumus kolom M pindah ke _formulaRegularHours(r) yang menyusun sendiri
    // referensi selnya.
    const a = huruf.a + r, b = huruf.b + r, e = huruf.e + r, f = huruf.f + r,
          g = huruf.g + r, h = huruf.h + r, i = huruf.i + r, j = huruf.j + r,
          k = huruf.k + r, q = huruf.q + r;

    // Durasi K-F dengan dukungan lintas tengah malam:
    // jika pulang (K) < masuk (F), berarti clock-out di hari berikutnya → tambah 1 (24 jam)
    const kf = `IF(${k}<${f},${k}+1-${f},${k}-${f})`;

    // Durasi istirahat, aturan lintas tengah malam yang sama seperti kf:
    // jika selesai < mulai, istirahat berakhir di hari berikutnya → tambah 1 (24 jam).
    // Tanpa ini durasi jadi negatif dan justru MENAMBAH 24 jam saat dikurangkan.
    const gh = `IF(${h}<${g},${h}+1-${g},${h}-${g})`;
    const ij = `IF(${j}<${i},${j}+1-${i},${j}-${i})`;

    // L: Jam Efektif (fraction hari)
    // Aturan khusus Minggu: walau status="Hadir", jika PLAN (S) kosong → 0
    // (mencegah jam efektif terhitung tanpa plan kerja eksplisit di hari libur)
    sheet.getRange(r, COL_EFEKTIF).setFormula(
      `=IF(${e}<>"Hadir",0,` +
      `IF(AND(${b}="Sunday",${q}=""),0,` +
      `IF(OR(${f}="",${k}=""),0,` +
      `IF(AND(${g}<>"",${h}<>""),` +
        `IF(AND(${i}<>"",${j}<>""),` +
          `${kf}-(${gh})-(${ij}),` +
          `${kf}-(${gh})),` +
      `IF(AND(${i}<>"",${j}<>""),` +
          `${kf}-(${ij}),` +
          `${kf})))))`
    );

    // M: Regular Hours — lihat _formulaRegularHours()
    sheet.getRange(r, COL_REGULAR_JAM).setFormula(_formulaRegularHours(r));

    // N: OT 1 (maks 1 jam di atas regular)
    // Sama dengan L: Minggu tanpa PLAN → 0 (tidak hitung OT tanpa plan eksplisit)
    sheet.getRange(r, COL_OT1).setFormula(
      `=IF(${e}<>"Hadir",0,IF(AND(${b}="Sunday",${q}=""),0,IF(OR(${f}="",${k}=""),0,IF((${kf}-IF(AND(${g}<>"",${h}<>""),${gh},0)-IF(AND(${i}<>"",${j}<>""),${ij},0))<=IF(WEEKDAY(${a},2)=6,${CONFIG.DAYS_HOUR.SATURDAY},${CONFIG.DAYS_HOUR.REGULAR_DAYS})/24,0,MIN(1/24,(${kf}-IF(AND(${g}<>"",${h}<>""),${gh},0)-IF(AND(${i}<>"",${j}<>""),${ij},0))-IF(WEEKDAY(${a},2)=6,${CONFIG.DAYS_HOUR.SATURDAY},${CONFIG.DAYS_HOUR.REGULAR_DAYS})/24)))))`
    );

    // O: OT 2 (di atas OT 1)
    // Sama dengan L/N: Minggu tanpa PLAN → 0
    sheet.getRange(r, COL_OT2).setFormula(
      `=IF(${e}<>"Hadir",0,` +
      `IF(AND(${b}="Sunday",${q}=""),0,` +
      `IF(OR(${f}="",${k}=""),0,` +
      `IF((${kf}` +
        `-IF(AND(${g}<>"",${h}<>""),${gh},0)` +
        `-IF(AND(${i}<>"",${j}<>""),${ij},0))` +
        `<=(IF(WEEKDAY(${a},2)=6,${CONFIG.DAYS_HOUR.SATURDAY},${CONFIG.DAYS_HOUR.REGULAR_DAYS})+1)/24,` +
      `0,` +
      `${kf}` +
        `-IF(AND(${g}<>"",${h}<>""),${gh},0)` +
        `-IF(AND(${i}<>"",${j}<>""),${ij},0)` +
        `-(IF(WEEKDAY(${a},2)=6,${CONFIG.DAYS_HOUR.SATURDAY},${CONFIG.DAYS_HOUR.REGULAR_DAYS})+1)/24))))`
    );
  }
}

// ── perbaruiRumusSemuaBaris — Pasang ulang rumus L, M, N, O ke baris lama ─
// Dipanggil manual oleh admin dari menu ⚙ Admin ketika rumus di Append.js
// diperbarui (misal: dukungan lintas tengah malam, aturan Minggu, dll).
// Operasi hanya mengganti rumus — data jam (E–K) dan kolom lain tidak disentuh.
//
// Cakupan:
//   - Sheet aktif (yang sedang dibuka admin), ATAU
//   - Semua sheet divisi (semua bulan) — sesuai pilihan admin
function perbaruiRumusSemuaBaris() {
  _requireAdmin();
  let ui;
  
  try { ui = SpreadsheetApp.getUi(); } catch(e) { return; }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    ui.alert('⚠ Sistem sedang sibuk. Coba lagi beberapa detik.');
    return;
  }

  try {
    const ss          = SpreadsheetApp.getActiveSpreadsheet();
    const activeSheet = ss.getActiveSheet();
    const activeName  = activeSheet.getName();

    // Pilih scope: sheet aktif saja, atau semua sheet divisi
    const scopeRes = ui.alert(
      '🔄 Perbarui Rumus L, M, N, O',
      'Pilih cakupan update:\n\n' +
      '• YES  → SEMUA sheet divisi (semua bulan)\n' +
      '• NO   → Hanya sheet aktif: "' + activeName + '"\n' +
      '• CANCEL → Batal',
      ui.ButtonSet.YES_NO_CANCEL
    );
    if (scopeRes === ui.Button.CANCEL || scopeRes === ui.Button.CLOSE) return;

    // Kumpulkan sheet target
    const targets = [];
    if (scopeRes === ui.Button.YES) {
      const divisiPrefixes = CONFIG.DIVISI.map(d => d.toUpperCase());
      for (const s of ss.getSheets()) {
        const nameUp  = s.getName().toUpperCase();
        const lastRow = s.getLastRow();
        if (lastRow < 4) continue;
        const matched = divisiPrefixes.some(p => nameUp === p || nameUp.startsWith(p + '_'));
        if (matched) targets.push({ sheet: s, rows: lastRow - 3 });
      }
    } else {
      const lastRow = activeSheet.getLastRow();
      if (lastRow < 4) { ui.alert('Sheet aktif belum punya data.'); return; }
      // Validasi: sheet aktif harus sheet divisi
      const nameUp = activeName.toUpperCase();
      const matched = CONFIG.DIVISI.map(d => d.toUpperCase())
        .some(p => nameUp === p || nameUp.startsWith(p + '_'));
      if (!matched) {
        ui.alert('Sheet aktif "' + activeName + '" bukan sheet divisi.');
        return;
      }
      targets.push({ sheet: activeSheet, rows: lastRow - 3 });
    }

    if (targets.length === 0) {
      ui.alert('Tidak ada sheet divisi yang ditemukan.');
      return;
    }

    const totalRows = targets.reduce((sum, t) => sum + t.rows, 0);
    const preview   = targets.map(t => '• ' + t.sheet.getName() + ': ' + t.rows + ' baris').join('\n');

    const konfirmasi = ui.alert(
      'Konfirmasi Perbarui Rumus',
      'Akan memperbarui rumus L, M, N, O untuk ' + totalRows +
        ' baris di ' + targets.length + ' sheet:\n\n' +
      preview + '\n\n' +
      'Data jam masuk/pulang/istirahat TIDAK akan berubah.\n' +
      'Lanjutkan?',
      ui.ButtonSet.YES_NO
    );
    if (konfirmasi !== ui.Button.YES) return;

    // Eksekusi — pasang rumus per sheet
    const hasil = [];
    for (const t of targets) {
      try {
        _pasangFormulaBaris(t.sheet, 4, t.rows);
        // Re-apply format jam — jaga konsisten
        t.sheet.getRange(4, COL_EFEKTIF,     t.rows, 1).setNumberFormat('[h]:mm');
        t.sheet.getRange(4, COL_REGULAR_JAM, t.rows, 1).setNumberFormat('[h]:mm');
        t.sheet.getRange(4, COL_OT1,         t.rows, 1).setNumberFormat('[h]:mm');
        t.sheet.getRange(4, COL_OT2,         t.rows, 1).setNumberFormat('[h]:mm');
        hasil.push('✓ ' + t.sheet.getName() + ': ' + t.rows + ' baris');
        Logger.log('perbaruiRumusSemuaBaris: ' + t.sheet.getName() + ' — ' + t.rows + ' baris');
      } catch(e) {
        hasil.push('❌ ' + t.sheet.getName() + ': ' + e.message);
        Logger.log('perbaruiRumusSemuaBaris error pada ' + t.sheet.getName() + ': ' + e.message);
      }
    }

    ui.alert('✅ Perbarui rumus selesai!\n\n' + hasil.join('\n'));
  } finally {
    lock.releaseLock();
  }
}

// ── _isSheetAbsensi — Cek sheet adalah sheet absensi asli ─────────────
// Validasi via anchor header baris 3 (A3='Tanggal', C3='Nama') yang diset
// Setup.js/Rekap.js saat membuat sheet divisi. Dipakai sebagai LAPIS KEDUA
// filter di refreshFormulaRegularHours() — jangan dipakai sendirian, lihat
// komentar panjang di sana.
function _isSheetAbsensi(sheet) {
  if (sheet.getLastRow() < 3 || sheet.getLastColumn() < COL_NAMA) return false;
  const head = sheet.getRange(3, 1, 1, COL_NAMA).getValues()[0];
  // Teks pembanding diambil dari HEADER_ABSENSI (Config.js) — sumber yang
  // sama dengan yang ditulis _tulisStrukturSheetAbsensi() saat sheet dibuat.
  const headerCocok =
       String(head[COL_TANGGAL - 1]).trim() === HEADER_ABSENSI[COL_TANGGAL - 1][0]
    && String(head[COL_NAMA    - 1]).trim() === HEADER_ABSENSI[COL_NAMA    - 1][0];
  if (!headerCocok) return false;

  // Guard tambahan: sheet absensi asli mengisi kolom A dengan NILAI tanggal
  // (setValues di _appendUntukTanggal), bukan rumus. Sheet hasil
  // buatSheetRentang() menaruh satu rumus array =IFERROR(QUERY(...)) di A4
  // yang spill ke A4:T(n) — header baris 3-nya identik sehingga lolos cek di
  // atas, dan namanya bebas (dari prompt admin) sehingga bisa saja berawalan
  // divisi dan lolos filter nama juga. Menulis ke M4 di sheet seperti itu
  // menabrak spill array → SELURUH sheet jadi #REF!.
  // JANGAN HAPUS: ini satu-satunya lapis yang menangkap sheet rentang yang
  // kebetulan diberi nama berprefix divisi.
  if (sheet.getLastRow() >= 4 && sheet.getRange(4, COL_TANGGAL).getFormula() !== '') {
    return false;
  }

  return true;
}

// ── refreshFormulaRegularHours — Re-pasang HANYA formula kolom M ───────
// Menu: "⏱️ Perbarui Rumus Regular Hours (Kolom M)".
// Beda dengan perbaruiRumusSemuaBaris(): tidak tanya scope/divisi dan TIDAK
// menyentuh L/N/O — hanya kolom M (Regular Hours) di semua sheet absensi valid
// di spreadsheet aktif. Dipakai untuk mendorong perubahan rumus Regular Hours
// ke baris-baris lama tanpa mengubah rumus lain.
// Data jam/status (E–K), Jam Efektif (L), OT (N–O) dan NOTE (P) tidak diubah.
function refreshFormulaRegularHours() {
  _requireAdmin();
  let ui;
  try { ui = SpreadsheetApp.getUi(); } catch(e) { return; }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    ui.alert('⚠ Sistem sedang sibuk. Coba lagi beberapa detik.');
    return;
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    // Step 1: Kumpulkan sheet absensi semua divisi, semua bulan.
    // Filter DUA lapis — keduanya WAJIB, jangan disederhanakan jadi satu:
    //   a. Nama = DIVISI atau DIVISI_* (mis. "STAFF - TESTING",
    //      "STAFF - TESTING_May_2026") — pola yang sama dengan
    //      perbaruiRumusSemuaBaris().
    //   b. _isSheetAbsensi() — header baris 3 benar (A3='Tanggal', C3='Nama').
    //
    // Kenapa lapis (a) TIDAK boleh dihapus: sheet hasil buatSheetRentang()
    // (Rekap.js) juga menulis header 'Tanggal'/'Hari'/'Nama'/... di baris 3,
    // jadi LOLOS pengecekan (b). Padahal isinya cuma SATU rumus array
    // =IFERROR(QUERY(...)) di A4 yang spill ke A4:T(n), dan namanya bebas
    // (diambil dari prompt admin) sehingga bisa saja berawalan divisi.
    // Menulis ke M4 di sheet seperti itu menabrak spill array → SELURUH sheet
    // jadi #REF!.
    // Kenapa lapis (b) juga tetap perlu: sheet lain (rekap bulanan, catatan
    // manual) bisa saja diberi nama berprefix divisi tanpa struktur absensi.
    const cocokNama = ss.getSheets().filter(sheet => {
      const nama = sheet.getName();
      return CONFIG.DIVISI.some(div => nama === div || nama.startsWith(div + '_'));
    });

    const targetSheets = [];
    const dilewati     = [];
    for (const sheet of cocokNama) {
      if (_isSheetAbsensi(sheet)) targetSheets.push(sheet);
      else                        dilewati.push(sheet.getName());
    }

    if (targetSheets.length === 0) {
      ui.alert('⚠ Tidak ada sheet absensi valid di spreadsheet ini.' +
        (dilewati.length
          ? '\n\nNama cocok tapi bukan sheet absensi:\n' + dilewati.join('\n')
          : ''));
      return;
    }

    // Step 2: Konfirmasi — tampilkan daftar sheet + jumlah baris terdampak
    const rincian = targetSheets.map(sheet => {
      const lastRow = sheet.getLastRow();
      const numRows = lastRow < 4 ? 0 : lastRow - 3;
      return { sheet: sheet, nama: sheet.getName(), numRows: numRows };
    });
    const totalBaris = rincian.reduce((sum, d) => sum + d.numRows, 0);

    const konfirmasi = ui.alert(
      '⏱️ Perbarui Rumus Regular Hours (Kolom M)',
      'Sheet : ' + targetSheets.length + ' sheet absensi\n' +
      'Baris : ' + totalBaris + ' baris total\n\n' +
      rincian.map(d => '• ' + d.nama + ' (' + d.numRows + ' baris)').join('\n') +
      (dilewati.length
        ? '\n\nDilewati (bukan sheet absensi):\n' + dilewati.map(n => '× ' + n).join('\n')
        : '') +
      '\n\nHANYA kolom M (Regular Hours) yang di-set ulang.\n' +
      'Kolom L (Jam Efektif), N (OT 1), O (OT 2) TIDAK diubah.\n' +
      'Data jam/status (E–K) & NOTE (P) TIDAK diubah.\n\nLanjutkan?',
      ui.ButtonSet.YES_NO
    );
    if (konfirmasi !== ui.Button.YES) return;

    // Step 3: Set formula kolom M per sheet.
    // Pakai setFormulas() sekali per sheet (bukan per cell) agar hemat kuota.
    // try/catch per sheet: satu sheet gagal tidak membatalkan sisanya.
    const hasil = [];
    let totalBerhasil = 0;
    for (const d of rincian) {
      if (d.numRows === 0) {
        hasil.push('⚠ ' + d.nama + ': kosong — skip');
        continue;
      }
      try {
        const formulas = [];
        for (let r = 4; r < 4 + d.numRows; r++) {
          formulas.push([_formulaRegularHours(r)]);
        }
        const range = d.sheet.getRange(4, COL_REGULAR_JAM, d.numRows, 1);
        range.setFormulas(formulas);
        range.setNumberFormat('[h]:mm');

        hasil.push('✓ ' + d.nama + ': ' + d.numRows + ' baris');
        totalBerhasil += d.numRows;
        Logger.log('refreshFormulaRegularHours: ' + d.nama + ' — ' + d.numRows + ' baris');
      } catch(err) {
        hasil.push('❌ ' + d.nama + ': ' + err.message);
        Logger.log('refreshFormulaRegularHours gagal di ' + d.nama + ': ' + err.message);
      }
    }

    SpreadsheetApp.flush();

    ui.alert(
      '✅ Rumus Regular Hours selesai diperbarui!\n\n' +
      'Total : ' + totalBerhasil + ' baris di ' + targetSheets.length + ' sheet\n\n' +
      hasil.join('\n')
    );
  } finally {
    lock.releaseLock();
  }
}

// ── _jalankanProteksiHariLewat — Satu lintasan proteksi hari lampau ───
// SATU sumber kebenaran untuk "kunci semua baris hari yang sudah lewat".
// Dipakai oleh _appendUntukTanggal() (otomatis, trigger 06:00) dan
// kunciBarisHariLewat() (menu manual) supaya keduanya tidak pernah beda
// versi.
//
// Per divisi mengerjakan dua hal:
//   1. _bersihkanProteksiLama() — sheet bulan BERJALAN: konsolidasi jadi satu
//      proteksi baris 4 s/d sebelum baris hari ini.
//   2. _segelSheetBulanLewat()  — sheet bulan LEWAT: segel penuh 4 s/d lastRow.
//
// try/catch per divisi: gagal di satu divisi (mis. kuota proteksi habis)
// tidak boleh membatalkan divisi lain.
// Return: array { divisi, ok, sheet, hapus, disegel, pesan } untuk dilaporkan
// pemanggilnya (Logger untuk trigger, dialog untuk menu manual).
function _jalankanProteksiHariLewat(today) {
  const hasil = [];

  for (const divisi of CONFIG.DIVISI) {
    try {
      const sheet = getSheetAktifDivisi(divisi, today);
      if (!sheet) {
        hasil.push({ divisi: divisi, ok: false, pesan: 'sheet bulan ini tidak ditemukan' });
        Logger.log('⚠ proteksi: sheet divisi ' + divisi + ' tidak ditemukan');
        continue;
      }

      const hapus = _bersihkanProteksiLama(sheet, today);
      if (hapus > 0) Logger.log('🗑 ' + divisi + ': hapus ' + hapus + ' proteksi hari lalu');

      const disegel = _segelSheetBulanLewat(divisi, today);
      if (disegel.length > 0) {
        Logger.log('🔒 ' + divisi + ': segel penuh sheet bulan lewat — ' + disegel.join(', '));
      }

      hasil.push({
        divisi : divisi,
        ok     : true,
        sheet  : sheet.getName(),
        hapus  : hapus,
        disegel: disegel,
      });
    } catch(e) {
      hasil.push({ divisi: divisi, ok: false, pesan: e.message });
      Logger.log('⚠ proteksi hari lalu gagal di ' + divisi + ': ' + e.message);
    }
  }

  return hasil;
}

// ── kunciBarisHariLewat — Menu manual: kunci baris hari lewat sekarang ─
// Menu: "🔒 Kunci Baris Hari Lewat (manual)".
// Menjalankan proteksi yang sama persis dengan trigger harian 06:00, tapi
// tanpa efek samping append: TIDAK menambah baris, TIDAK menyentuh rumus,
// TIDAK membaca Master_Data. Dipakai kalau trigger gagal atau admin ingin
// mengunci sekarang juga.
// Aman diulang — _segelSheetBulanLewat() idempoten, sheet yang sudah tersegel
// dilewati.
function kunciBarisHariLewat() {
  _requireAdmin();
  let ui;
  try { ui = SpreadsheetApp.getUi(); } catch(e) { return; }

  // Lock: cegah tabrakan dengan appendHariIni / trigger yang sedang jalan —
  // keduanya menulis proteksi di sheet yang sama.
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    ui.alert('⚠ Sistem sedang sibuk. Coba lagi beberapa detik.');
    return;
  }

  try {
    const today  = getToday();
    const tglStr = Utilities.formatDate(today, CONFIG.TIMEZONE, 'dd/MM/yyyy');

    const konfirmasi = ui.alert(
      '🔒 Kunci Baris Hari Lewat',
      'Semua baris SEBELUM ' + tglStr + ' akan dikunci (read-only untuk staf,\n' +
      'tetap bisa diedit owner + admin) di ' + CONFIG.DIVISI.length + ' divisi:\n\n' +
      CONFIG.DIVISI.map(d => '• ' + d).join('\n') + '\n\n' +
      'Sheet bulan yang sudah lewat dikunci penuh.\n' +
      'Baris hari ini TIDAK dikunci.\n\n' +
      'Tidak ada baris baru yang ditambahkan dan rumus tidak disentuh.\n' +
      'Lanjutkan?',
      ui.ButtonSet.YES_NO
    );
    if (konfirmasi !== ui.Button.YES) return;

    const hasil = _jalankanProteksiHariLewat(today);

    const baris = hasil.map(h => {
      if (!h.ok) return '❌ ' + h.divisi + ': ' + h.pesan;
      const rincian = [];
      rincian.push(h.sheet + ' dikunci s/d sebelum ' + tglStr);
      if (h.hapus > 0)         rincian.push(h.hapus + ' proteksi lama dikonsolidasi');
      if (h.disegel.length > 0) rincian.push('segel penuh: ' + h.disegel.join(', '));
      return '✓ ' + h.divisi + '\n    ' + rincian.join('\n    ');
    });

    const gagal = hasil.filter(h => !h.ok).length;

    ui.alert(
      (gagal === 0 ? '✅ Baris hari lewat sudah dikunci!' : '⚠ Selesai dengan sebagian gagal') +
      '\n\n' + baris.join('\n')
    );
  } finally {
    lock.releaseLock();
  }
}

// ── SEAL_DESC — Penanda proteksi "sheet bulan lewat sudah disegel" ────
// Dipakai _selaraskanSegmenProteksi() sebagai deskripsi dasar; segmen kedua dan
// seterusnya memakai akhiran ' (2)', ' (3)', … lewat _descSegmen().
const SEAL_DESC = 'Bulan lewat — terkunci penuh';

// ── _segelSheetBulanLewat — Kunci penuh sheet bulan yang sudah lewat ──
// Menambal lubang di _bersihkanProteksiLama(): fungsi itu hanya menyentuh
// sheet bulan BERJALAN (getSheetAktifDivisi memilih sheet sesuai bulan
// tanggal target). Akibatnya baris hari TERAKHIR tiap bulan tidak pernah
// terkunci — tanggal 31 Mei sheet Mei dikunci sampai baris 30 Mei, lalu
// tanggal 1 Juni script pindah ke sheet Juni dan sheet Mei tidak pernah
// disentuh lagi.
//
// Di sini: setiap sheet absensi milik divisi yang tanggal TERAKHIR-nya sudah
// lewat dikunci penuh (baris 4 s/d lastRow). Pemilihan berbasis ISI kolom A,
// bukan nama bulan di nama sheet — bebas masalah locale, dan sheet bulan
// depan yang dibuat appendBesok (tanggal terakhir = besok) otomatis tidak
// ikut tersegel.
//
// Seperti _bersihkanProteksiLama(), segel ini MELUBANGI baris yang jam
// pulangnya belum diisi — kalau tidak, staf yang lembur di hari terakhir bulan
// dan baru clock-out tanggal 1 akan terkunci dari barisnya. Alasan lengkapnya
// ada di catatan _bersihkanProteksiLama().
//
// Idempoten dan murah: _selaraskanSegmenProteksi() hanya menulis kalau rentang
// atau daftar editornya memang berubah, jadi aman dijalankan harian.
// Return: array nama sheet yang segelnya berubah pada pemanggilan ini.
function _segelSheetBulanLewat(divisi, today) {
  const ss      = SpreadsheetApp.getActiveSpreadsheet();
  const aktif   = getSheetAktifDivisi(divisi, today);
  const aktifId = aktif ? aktif.getSheetId() : -1;
  const disegel = [];

  const emailOwner = String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
  let emailPemilik = '';
  try {
    emailPemilik = String(ss.getOwner().getEmail() || '').toLowerCase();
  } catch(e) { /* Shared Drive tidak punya owner tunggal */ }
  const kebal = [emailOwner, emailPemilik];
  const admin = (CONFIG.ADMIN_EMAILS || []).map(e => String(e).trim().toLowerCase());

  for (const sheet of ss.getSheets()) {
    const nama = sheet.getName();

    // Lapis nama — sheet milik divisi ini saja
    if (!(nama === divisi || nama.startsWith(divisi + '_'))) continue;
    // Sheet bulan berjalan ditangani _bersihkanProteksiLama(), jangan disegel
    if (sheet.getSheetId() === aktifId) continue;
    // Lapis struktur — buang sheet rentang/rekap yang kebetulan berprefix divisi
    if (!_isSheetAbsensi(sheet)) continue;

    const lastRow = sheet.getLastRow();
    if (lastRow < 4) continue;

    // Tanggal baris terakhir harus benar-benar sudah lewat. Kalau bukan Date
    // (sel kosong/rusak), lewati saja — lebih baik tidak mengunci daripada
    // salah mengunci.
    const tglTerakhir = sheet.getRange(lastRow, COL_TANGGAL).getValue();
    if (!isPast(tglTerakhir, today)) continue;

    // Baris yang jam pulangnya belum diisi dilewati — lihat catatan di atas.
    // Hanya baris KEMARIN yang boleh dilubangi; yang lebih lama tetap disegel.
    const nilai   = sheet.getRange(4, 1, lastRow - 3, TOTAL_COL).getValues();
    const terbuka = _barisBelumTutupDi(nilai, 4, _tanggalKemarin(today));
    const segmen  = _hitungSegmenKunci(4, lastRow, terbuka);

    // Blok A:D dan L:Q TIDAK dibuang, tapi diperpanjang menutupi seluruh
    // data. Baris yang dilubangi segel (belum isi jam pulang) dengan begitu
    // tetap terkunci di kolom Tanggal/Nama/Email dan kolom rumus — staf
    // hanya bisa menyentuh E:K dan R:V miliknya. Cukup setRange, tanpa tulis
    // ACL, karena proteksinya sudah ada sejak sheet ini masih bulan berjalan.
    for (const prot of sheet.getProtections(SpreadsheetApp.ProtectionType.RANGE)) {
      const desc = prot.getDescription() || '';
      if (desc !== PROT_DESC.AD && desc !== PROT_DESC.LQ) continue;
      const kol   = desc === PROT_DESC.AD ? COL_TANGGAL : COL_EFEKTIF;
      const lebar = desc === PROT_DESC.AD
        ? _lebarKolom(COL_TANGGAL, COL_EMAIL)
        : _lebarKolom(COL_EFEKTIF, COL_SUNDAY);
      const rr = prot.getRange();
      if (rr.getRow() !== 4 || rr.getNumRows() !== lastRow - 3 ||
          rr.getColumn() !== kol || rr.getNumColumns() !== lebar) {
        prot.setRange(sheet.getRange(4, kol, lastRow - 3, lebar));
      }
    }

    // Segel DIPASANG DULU, baru proteksi lama dibuang. Versi lama membuang
    // dulu: kalau eksekusi terpotong (batas 6 menit; satu tulis ACL ~40 detik)
    // di antara keduanya, sheet bulan lalu terbuka tanpa proteksi sampai
    // lintasan berikutnya. Proteksi yang bertumpuk tidak melonggarkan apa pun —
    // editor harus lolos di SEMUA proteksi yang menutupi sel — jadi menyimpan
    // yang lama sebentar itu aman.
    const r = _selaraskanSegmenProteksi(sheet, SEAL_DESC, segmen, admin, kebal);

    // Bersihkan proteksi lama di area data supaya tidak menumpuk kuota, tapi
    // hanya kalau semua segmen segel sudah terpasang. Segel milik kita sendiri
    // dilewati — kalau ikut dihapus, tiap lintasan harian akan membuat ulang
    // proteksi seharga ~2 menit yang sebenarnya sudah benar.
    if (r.tertunda === 0) {
      for (const prot of sheet.getProtections(SpreadsheetApp.ProtectionType.RANGE)) {
        const desc = prot.getDescription() || '';
        if (desc.indexOf(SEAL_DESC) === 0) continue;
        if (desc === PROT_DESC.AD || desc === PROT_DESC.LQ) continue;
        const rp = prot.getRange();
        if (rp.getLastRow() <= 3) continue;                      // lewati header
        if (rp.getRow() >= 4 && rp.getLastRow() <= lastRow) prot.remove();
      }
    } else {
      Logger.log('⏳ ' + nama + ': ' + r.tertunda + ' segmen segel tertunda — ' +
                 'proteksi lama dipertahankan sampai lintasan berikutnya.');
    }

    if (terbuka.length) {
      Logger.log('🔓 ' + nama + ': ' + terbuka.length +
                 ' baris belum isi jam pulang tidak ikut disegel — baris ' +
                 terbuka.join(', '));
    }
    if (r.dibuat || r.digeser || r.diparkir) disegel.push(nama);
  }

  return disegel;
}

// ── _bersihkanProteksiLama — Konsolidasi proteksi hari lalu ──────────
// Dipanggil di awal appendHariIni() sebelum menambah baris baru.
// Strategi:
//   1. Temukan batas baris hari lalu (baris 4 s/d firstTodayRow-1)
//   2. Hapus semua range protection individual di area hari lalu
//   3. Buat SATU proteksi konsolidasi yang mengcover seluruh area hari lalu
//      → Baris hari lalu tetap terkunci (owner + admin only), hemat kuota protect
// Header (baris 1–3) dan proteksi hari ini tidak disentuh.
// Return: jumlah proteksi individual yang dihapus (untuk logging).
function _bersihkanProteksiLama(sheet, today) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 4) return 0;

  // Temukan baris pertama yang merupakan hari ini
  const dates = sheet.getRange(4, COL_TANGGAL, lastRow - 3, 1).getValues();
  let firstTodayRow = lastRow + 1; // default: belum ada baris hari ini
  for (let i = 0; i < dates.length; i++) {
    if (dates[i][0] instanceof Date && isSameDate(dates[i][0], today)) {
      firstTodayRow = i + 4; // 1-indexed
      break;
    }
  }

  const lastPastRow = firstTodayRow - 1;
  if (lastPastRow < 4) return 0; // tidak ada baris hari lalu sama sekali

  // Hapus semua range protection yang seluruhnya berada di area hari lalu
  const protections = sheet.getProtections(SpreadsheetApp.ProtectionType.RANGE);
  let removed = 0;
  for (const prot of protections) {
    const desc = prot.getDescription() || '';

    // JANGAN sentuh proteksi yang dikelola _pastikanProteksiSheet (blok A:D,
    // L:Q, E:K/R:V baris mendatang, dan proteksi per staf). Rentangnya adalah
    // jendela bergerak yang normalnya mulai di baris hari ini, jadi tidak akan
    // tertangkap filter di bawah — tapi pada sheet yang isinya tinggal baris
    // lampau, jendelanya bisa jatuh seluruhnya di area ini dan ikut terhapus,
    // lalu dibuat ulang dengan biaya ~2 menit per proteksi. Guard ini mencegah
    // siklus mahal itu.
    if (_isProteksiSistem(desc)) continue;

    const range  = prot.getRange();
    const pStart = range.getRow();
    const pEnd   = range.getLastRow();

    if (pEnd <= 3) continue;                    // lewati header
    if (pStart >= 4 && pEnd <= lastPastRow) {   // seluruhnya di area hari lalu
      prot.remove();
      removed++;
    }
  }

  // Proteksi konsolidasi (owner + admin only) menutupi area hari lalu → tetap
  // read-only meski grup baris dibuka.
  //
  // KECUALI baris yang jam pulangnya belum diisi. Staf yang lembur melewati
  // tengah malam kehilangan akses ke barisnya sendiri pukul 00:05 — proteksi
  // per staf sudah digeser ke baris hari baru, lalu baris kemarin ikut terkunci
  // di sini — padahal justru saat itulah ia hendak clock-out. Web App memang
  // sudah mengarahkannya ke baris kemarin (_findRowForUser di WebAppServer.js)
  // dan UI-nya sudah punya banner "shift kemarin", tapi tulisannya ditolak
  // proteksi karena Web App berjalan atas nama staf (executeAs USER_ACCESSING).
  //
  // Karena itu area hari lalu dipasang sebagai beberapa segmen bersambung yang
  // MELUBANGI baris belum-tutup, bukan satu proteksi utuh. Melubangi, bukan
  // sekadar memundurkan batas akhir: memundurkan akan ikut membuka semua baris
  // staf lain sesudahnya.
  //
  // Konsekuensi yang disengaja: baris yang dilubangi kehilangan proteksi KERAS
  // sampai jam pulangnya diisi. Penjagaannya jatuh ke lapis kode yang berbiaya
  // nol dan tetap berlaku — onEditInstalled (hanya baris sendiri) dan
  // _doSubmitAbsensi_ (verifikasi email dari sheet). Begitu jam pulang terisi,
  // lubangnya tertutup sendiri di lintasan berikutnya.
  // Lubang hanya untuk baris KEMARIN (staf shift malam yang belum clock-out).
  // Baris yang lebih lama tetap dikunci walau jam pulangnya kosong — koreksi
  // lewat admin. Lihat _barisBelumTutupDi() di Lock.js.
  const nilaiLampau = sheet.getRange(4, 1, lastPastRow - 3, TOTAL_COL).getValues();
  const terbuka     = _barisBelumTutupDi(nilaiLampau, 4, _tanggalKemarin(today));
  const segmen      = _hitungSegmenKunci(4, lastPastRow, terbuka);

  // Dicari dulu lewat deskripsinya, bukan dibuat ulang. Versi sebelumnya selalu
  // memanggil protect() + removeEditors() + addEditor() dari nol setiap hari =
  // 4 tulis ACL ≈ 160 detik per hari, padahal daftar editornya tidak pernah
  // berubah. Itu pola yang sama dengan yang kita hapus di _pastikanProteksiSheet,
  // cuma bersembunyi di fungsi lain. Sekarang rentangnya cukup digeser.
  const emailOwner = String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
  let emailPemilik = '';
  try {
    emailPemilik = String(SpreadsheetApp.getActiveSpreadsheet().getOwner().getEmail() || '').toLowerCase();
  } catch(e) { /* Shared Drive tidak punya owner tunggal */ }
  const kebal = [emailOwner, emailPemilik];
  const admin = (CONFIG.ADMIN_EMAILS || []).map(e => String(e).trim().toLowerCase());

  const r = _selaraskanSegmenProteksi(sheet, PROT_DESC.LAMPAU, segmen, admin, kebal);

  if (terbuka.length) {
    Logger.log('🔓 ' + sheet.getName() + ': ' + terbuka.length +
               ' baris belum isi jam pulang dibiarkan terbuka — baris ' +
               terbuka.join(', '));
  }
  if (r.tertunda) {
    Logger.log('⏸ ' + sheet.getName() + ': ' + r.tertunda +
               ' segmen proteksi lampau tertunda — akan dilanjutkan run berikutnya');
  }

  return removed;
}
