// ═══════════════════════════════════════════════════════════════════════
// WEBAPP.JS — Form absensi berbasis Web App untuk akses staf
//
// Deploy: Extensions → Apps Script → Deploy → New deployment
//         Type: Web App
//         Execute as: User accessing the web app  (USER_ACCESSING)
//         Access: Anyone with a Google Account    (ANYONE)
//
// Berisi:
//   doGet()           — serve halaman HTML form
//   getDataHariIni()  — baca data baris hari ini milik user yang login
//   submitAbsensi()   — simpan input form ke sheet
//   _webIsLocked()    — cek baris terkunci (delegasi ke _barisSudahTerkunci)
//   _webFmtTime()     — format nilai waktu dari sheet ke string "HH:mm"
//   _webSetTime()     — tulis string "HH:mm" ke sel sheet
// ═══════════════════════════════════════════════════════════════════════

// ── doGet — Entry point Web App ───────────────────────────────────────
// Dipanggil browser saat user membuka URL Web App.
// Mengembalikan halaman HTML dari file WebApp.html.
function doGet() {
  const t = HtmlService.createTemplateFromFile('WebApp');
  // Dipakai client untuk tombol "Ganti Akun" — perlu URL deployment ini
  // sebagai parameter continue ke Google AccountChooser. Tidak bisa
  // dibaca dari window.top.location.href karena cross-origin iframe.
  t.webAppUrl = ScriptApp.getService().getUrl();
  return t.evaluate()
    .setTitle('Absensi — ' + CONFIG.NAMA_INSTANSI)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ── getDataHariIni — Baca data baris hari ini milik user ──────────────
// Dipanggil client lewat google.script.run.getDataHariIni()
// USER_ACCESSING: getEffectiveUser() selalu mengembalikan email user yang login
// Return: objek { nama, divisi, email, tanggal, hari, rowIdx, locked, fields }
function getDataHariIni() {
  const email = Session.getEffectiveUser().getEmail().trim().toLowerCase();
  // Prefix [AUTH_*] dibaca client untuk menampilkan tombol "Ganti Akun"
  // hanya saat error memang related ke akun. Lihat fatalError() di WebApp.html.
  if (!email) throw new Error(
    '[AUTH_NO_EMAIL] Akun Google tidak terdeteksi.\n' +
    'Pastikan Anda sudah login dan Web App sudah di-redeploy setelah update manifest.'
  );

  // const ss = SpreadsheetApp.getActiveSpreadsheet();
  // if (!ss) throw new Error('Spreadsheet tidak ditemukan. Pastikan script terikat ke spreadsheet.');
  // const master = ss.getSheetByName(CONFIG.SHEET_MASTER);
  // if (!master) throw new Error('Sheet Master_Data tidak ditemukan.');
  // Versi lama menyisipkan ID spreadsheet ke pesan error (sisa debugging).
  // Detailnya tetap dicatat di log eksekusi untuk admin.
  var ss, master;
  try {
    ss = SpreadsheetApp.getActiveSpreadsheet();
    master = ss.getSheetByName(CONFIG.SHEET_MASTER);
    master.getRange('A4').getValue();
  } catch (e) {
    Logger.log('getDataHariIni: gagal membuka Master_Data sebagai ' + email + ': ' + e.message);
    throw new Error(
      'Tidak bisa membuka data absensi dengan akun ' + email + '.\n' +
      'Pastikan file absensi sudah di-share ke akun ini, atau hubungi HRD.'
    );
  }

  // Cari user di Master_Data — divisi di-uppercase agar cocok dengan nama sheet
  const masterRows = master.getRange(MASTER_RANGE).getValues();
  let userInfo = null;
  for (const r of masterRows) {
    if (
      String(r[MCOL_EMAIL]).trim().toLowerCase() === email &&
      String(r[MCOL_AKTIF]).trim().toUpperCase() === 'TRUE'
    ) {
      userInfo = {
        divisi: String(r[MCOL_DIVISI]).trim().toUpperCase(),
        nama  : String(r[MCOL_NAMA]).trim(),
        email
      };
      break;
    }
  }
  if (!userInfo) throw new Error(
    '[AUTH_NOT_REGISTERED] Email "' + email + '" tidak terdaftar di sistem.\n' +
    'Kemungkinan Anda login dengan akun Google yang salah.\n' +
    'Klik "Ganti Akun Google" di bawah untuk pilih akun lain,\n' +
    'atau hubungi HRD jika perlu pendaftaran akun baru.'
  );

  // Cari baris target — hari ini, atau fallback ke baris kemarin
  // jika shift lintas malam (kemarin masuk, hari ini belum masuk lagi).
  const target = _findRowForUser(userInfo);
  if (!target) throw new Error(
    'Baris hari ini belum tersedia.\n' +
    'Kemungkinan trigger belum jalan. Hubungi HRD.'
  );

  const { sheet, rowIdx, rowData, refDate, isYesterdayShift } = target;
  const pulangVal = rowData[COL_PULANG - 1];

  return {
    nama   : userInfo.nama,
    divisi : userInfo.divisi,
    email  : email,
    tanggal: Utilities.formatDate(refDate, CONFIG.TIMEZONE, 'dd/MM/yyyy'),
    hari   : String(rowData[COL_HARI - 1]),
    rowIdx : rowIdx,
    sheetName        : sheet.getName(),
    isYesterdayShift : isYesterdayShift,
    kemarinBelumPulang: target.kemarinBelumPulang || '',
    locked : _webIsLocked(pulangVal, rowData[COL_MASUK - 1], rowData[COL_TANGGAL - 1]),
    fields : {
      status          : String(rowData[COL_STATUS       - 1] || ''),
      masuk           : _webFmtTime(rowData[COL_MASUK    - 1]),
      ist1Mulai       : _webFmtTime(rowData[COL_IST1_M   - 1]),
      ist1Selesai     : _webFmtTime(rowData[COL_IST1_S   - 1]),
      ist2Mulai       : _webFmtTime(rowData[COL_IST2_M   - 1]),
      ist2Selesai     : _webFmtTime(rowData[COL_IST2_S   - 1]),
      pulang          : _webFmtTime(pulangVal),
      keterangan      : String(rowData[COL_KETERANGAN    - 1] || ''),
      catatanTelat    : String(rowData[COL_TELAT         - 1] || ''),
      catatanPulangAwal: String(rowData[COL_PULANG_AWAL  - 1] || ''),
    },
    plan        : String(rowData[COL_PLAN - 1] || ''),
    batasTelatMenit: BATAS_TELAT_MENIT,
  };
}

// ── getRiwayatAbsensi — Riwayat absensi user (bulan berjalan) ─────────
// Dipanggil client lewat google.script.run.getRiwayatAbsensi()
// Scan sheet bulan ini milik divisi user, ambil baris yang sudah terisi
// (status atau jam masuk ada) sampai hari ini, urutkan terbaru dulu.
// Return: array of { tanggal, hari, status, masuk, pulang, jamEfektif, keterangan }
function getRiwayatAbsensi() {
  const email = Session.getEffectiveUser().getEmail().trim().toLowerCase();
  if (!email) throw new Error('[AUTH_NO_EMAIL] Akun Google tidak terdeteksi.');

  const ss     = SpreadsheetApp.getActiveSpreadsheet();
  const master = ss.getSheetByName(CONFIG.SHEET_MASTER);
  if (!master) throw new Error('Master_Data tidak ditemukan.');

  const masterRows = master.getRange(MASTER_RANGE).getValues();
  let userInfo = null;
  for (const r of masterRows) {
    if (
      String(r[MCOL_EMAIL]).trim().toLowerCase() === email &&
      String(r[MCOL_AKTIF]).trim().toUpperCase() === 'TRUE'
    ) {
      userInfo = { divisi: String(r[MCOL_DIVISI]).trim().toUpperCase(), nama: String(r[MCOL_NAMA]).trim(), email };
      break;
    }
  }
  if (!userInfo) throw new Error(
    '[AUTH_NOT_REGISTERED] Email "' + email + '" tidak terdaftar di sistem.'
  );

  const today     = getToday();
  const todayNorm = new Date(today.getFullYear(), today.getMonth(), today.getDate());

  const sheet = getSheetAktifDivisi(userInfo.divisi, today);
  if (!sheet) throw new Error('Sheet bulan ini untuk divisi Anda tidak ditemukan.');

  const hasil    = [];
  const lastRow  = sheet.getLastRow();
  if (lastRow >= 4) {
    const data = sheet.getRange(4, 1, lastRow - 3, TOTAL_COL).getValues();
    for (const row of data) {
      // Milik user = email baris sama. Baris tanpa email (ditambah manual)
      // masih dicocokkan lewat nama seperti versi lama. Pencocokan nama saja
      // dulu mencampur riwayat dua staf yang namanya kembar.
      const emailBaris = String(row[COL_EMAIL - 1]).trim().toLowerCase();
      const milikUser  = emailBaris
        ? emailBaris === userInfo.email
        : String(row[COL_NAMA - 1]).trim() === userInfo.nama;
      if (!milikUser) continue;

      const tglRaw = row[COL_TANGGAL - 1];
      if (!(tglRaw instanceof Date)) continue;
      const tglNorm = new Date(tglRaw.getFullYear(), tglRaw.getMonth(), tglRaw.getDate());
      if (tglNorm.getTime() > todayNorm.getTime()) continue; // lewati baris masa depan

      const status = String(row[COL_STATUS - 1] || '').trim();
      const masuk  = _webFmtTime(row[COL_MASUK - 1]);
      if (!status && !masuk) continue; // baris belum diisi sama sekali

      hasil.push({
        sortKey: tglRaw.getTime(),
        entry: {
          tanggal   : Utilities.formatDate(tglRaw, CONFIG.TIMEZONE, 'dd/MM/yyyy'),
          hari      : String(row[COL_HARI - 1] || ''),
          status    : status,
          masuk     : masuk,
          pulang    : _webFmtTime(row[COL_PULANG - 1]),
          jamEfektif: decimalToHHMM(parseTimeFraction(row[COL_EFEKTIF - 1])),
          keterangan: String(row[COL_KETERANGAN - 1] || '').trim(),
        },
      });
    }
  }

  hasil.sort((a, b) => b.sortKey - a.sortKey);
  return hasil.map(h => h.entry);
}

// ── _findRowForUser — Tentukan baris yang harus dipakai user ──────────
// Prioritas:
//   1. Baris hari ini, JIKA sudah ada jam masuk → shift hari ini (default).
//   2. Baris kemarin, JIKA ada jam masuk DAN belum ada jam pulang
//      → user shift lintas malam, akan clock-out kemarin punya baris.
//   3. Baris hari ini (apa adanya) — fallback default jika kemarin tidak applicable.
// Return: { sheet, rowIdx, rowData, refDate, isYesterdayShift } atau null.
function _findRowForUser(userInfo) {
  const today     = getToday();
  const yesterday = new Date(today.getFullYear(), today.getMonth(), today.getDate() - 1, 12, 0, 0);

  const todaySheet = getSheetAktifDivisi(userInfo.divisi);
  const todayHit   = todaySheet ? _findRowByDateAndName(todaySheet, today, userInfo.nama, userInfo.email) : null;

  // Kasus 1: baris hari ini sudah ada DAN masuk sudah diisi → pakai hari ini.
  const hasMasukToday = todayHit && _isFilled(todayHit.rowData[COL_MASUK - 1]);
  if (hasMasukToday) {
    return { sheet: todaySheet, rowIdx: todayHit.rowIdx, rowData: todayHit.rowData,
             refDate: today, isYesterdayShift: false };
  }

  // Kasus 2: cek baris kemarin — shift lintas malam.
  // Hanya kalau jam masuk kemarin belum lewat BATAS_JAM_SHIFT jam. Versi lama
  // selalu mengarahkan ke baris kemarin selama jam pulangnya kosong, termasuk
  // staf shift pagi yang LUPA clock-out: besok paginya ia dipaksa mengisi jam
  // pulang kemarin dengan jam pagi itu, dan rumus L membacanya sebagai shift
  // lintas malam ~24 jam (+ OT besar). Sekarang staf seperti itu diarahkan ke
  // baris hari ini, dan baris kemarin dikoreksi admin.
  let kemarinBelumPulang = '';
  const yesterdaySheet = getSheetAktifDivisi(userInfo.divisi, yesterday);
  if (yesterdaySheet) {
    const yHit = _findRowByDateAndName(yesterdaySheet, yesterday, userInfo.nama, userInfo.email);
    if (yHit) {
      const hasMasukYday  = _isFilled(yHit.rowData[COL_MASUK  - 1]);
      const hasPulangYday = _isFilled(yHit.rowData[COL_PULANG - 1]);
      if (hasMasukYday && !hasPulangYday) {
        if (_jamSejakMasuk_(yHit.rowData) <= BATAS_JAM_SHIFT) {
          return { sheet: yesterdaySheet, rowIdx: yHit.rowIdx, rowData: yHit.rowData,
                   refDate: yesterday, isYesterdayShift: true };
        }
        kemarinBelumPulang = Utilities.formatDate(yesterday, CONFIG.TIMEZONE, 'dd/MM/yyyy');
      }
    }
  }

  // Kasus 3: pakai baris hari ini apa adanya (bisa kosong-kosongan).
  if (todayHit) {
    return { sheet: todaySheet, rowIdx: todayHit.rowIdx, rowData: todayHit.rowData,
             refDate: today, isYesterdayShift: false, kemarinBelumPulang };
  }

  return null;
}

// ── _findRowByDateAndName — Cari baris dengan tanggal milik user ──────
// Dicocokkan lewat EMAIL (kolom D) dulu, karena submitAbsensi juga menilai
// kepemilikan dari email. Versi lama hanya mencocokkan NAMA, sehingga:
//   - dua staf bernama sama → keduanya diarahkan ke baris yang pertama;
//   - nama diubah HR di tengah bulan → "baris belum tersedia".
// Kalau tidak ada baris dengan email itu (misalnya email staf baru diganti dan
// baris lama masih berisi email lama), jatuh kembali ke pencocokan nama seperti
// dulu, supaya pesan errornya tetap "baris bukan milik Anda" yang lebih jelas.
function _findRowByDateAndName(sheet, refDate, nama, email) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 4) return null;
  const data = sheet.getRange(4, 1, lastRow - 3, TOTAL_COL).getValues();
  const em   = String(email || '').trim().toLowerCase();
  let hitNama = null;
  for (let i = 0; i < data.length; i++) {
    if (!isSameDate(data[i][COL_TANGGAL - 1], refDate)) continue;
    if (em && String(data[i][COL_EMAIL - 1]).trim().toLowerCase() === em) {
      return { rowIdx: i + 4, rowData: data[i] };
    }
    if (!hitNama && String(data[i][COL_NAMA - 1]).trim() === nama) {
      hitNama = { rowIdx: i + 4, rowData: data[i] };
    }
  }
  return hitNama;
}

function _isFilled(v) {
  return v !== '' && v !== null && v !== undefined;
}

// Jam yang sudah lewat sejak jam masuk di baris tersebut (tanggal baris +
// jam masuk). Dipakai memutuskan apakah baris kemarin masih "shift berjalan".
function _jamSejakMasuk_(rowData) {
  const tgl = rowData[COL_TANGGAL - 1];
  if (!(tgl instanceof Date)) return 0;   // tidak bisa dihitung → perilaku lama
  const mulai = new Date(tgl.getFullYear(), tgl.getMonth(), tgl.getDate()).getTime() +
                parseTimeFraction(rowData[COL_MASUK - 1]) * 3600000;
  return (Date.now() - mulai) / 3600000;
}

// Durasi masuk→pulang dalam jam, dengan aturan yang SAMA dengan rumus kolom L:
// pulang lebih kecil dari masuk berarti pulang keesokan harinya. Hanya untuk
// validasi input — tidak dipakai menghitung jam kerja.
function _durasiShiftJam_(masukVal, pulangVal) {
  const m = parseTimeFraction(masukVal);
  const p = parseTimeFraction(pulangVal);
  return p >= m ? p - m : p + 24 - m;
}

// ── _resolveTargetSheet — Pilih sheet target untuk submit ────────────
// requestedName boleh kosong → fallback ke sheet hari ini.
// Jika diisi, harus cocok dengan sheet divisi hari ini ATAU kemarin
// (untuk shift lintas malam). Selain itu ditolak agar client tidak bisa
// menulis ke sheet sembarangan.
function _resolveTargetSheet(divisi, requestedName) {
  const todaySheet = getSheetAktifDivisi(divisi);
  if (!requestedName) return todaySheet;

  if (todaySheet && todaySheet.getName() === requestedName) return todaySheet;

  const today     = getToday();
  const yesterday = new Date(today.getFullYear(), today.getMonth(), today.getDate() - 1, 12, 0, 0);
  const yesterdaySheet = getSheetAktifDivisi(divisi, yesterday);
  if (yesterdaySheet && yesterdaySheet.getName() === requestedName) return yesterdaySheet;

  throw new Error('Sheet tidak valid untuk divisi Anda.');
}

// ── submitAbsensi — Simpan input form ke sheet ────────────────────────
// Dipanggil client lewat google.script.run.submitAbsensi(payload)
//
// Dua tipe payload:
//   { rowIdx, type: 'stamp',      action: 'masuk'|'ist1Mulai'|..., time: 'HH:mm' }
//   { rowIdx, type: 'tidakHadir', status: 'Izin'|'Sakit'|'Alpha' }
//
// Verifikasi ulang email di server — tidak percaya data dari client.
function submitAbsensi(payload) {
  const email = Session.getEffectiveUser().getEmail().trim().toLowerCase();
  if (!email) throw new Error('Akun Google tidak terdeteksi.');

  // Serialisasi akses spreadsheet agar tidak terjadi race condition
  // saat banyak staf submit bersamaan (misal 30 orang jam 07:30)
  const lock = LockService.getScriptLock();
  const acquired = lock.tryLock(10000); // tunggu max 10 detik
  if (!acquired) {
    throw new Error('Server sedang sibuk, coba lagi dalam beberapa detik.');
  }

  try {
    return _doSubmitAbsensi_(email, payload);
  } finally {
    lock.releaseLock();
  }
}

// ── _doSubmitAbsensi_ — Inti submit, HANYA dipanggil submitAbsensi() ──
// Nama WAJIB diakhiri garis bawah. Apps Script mengizinkan client memanggil
// fungsi global apa pun lewat google.script.run KECUALI yang namanya diakhiri
// "_". Versi lama bernama "_doSubmitAbsensi" (garis bawah di depan tidak
// berarti privat), sehingga staf bisa memanggilnya langsung dari devtools
// dengan email orang lain sebagai parameter dan menulis atas nama orang itu.
function _doSubmitAbsensi_(email, payload) {
  const ss     = SpreadsheetApp.getActiveSpreadsheet();
  const master = ss.getSheetByName(CONFIG.SHEET_MASTER);
  if (!master) throw new Error('Master_Data tidak ditemukan.');

  // Verifikasi user dari Master_Data (bukan dari payload client)
  const masterRows = master.getRange(MASTER_RANGE).getValues();
  let userInfo = null;
  for (const r of masterRows) {
    if (
      String(r[MCOL_EMAIL]).trim().toLowerCase() === email &&
      String(r[MCOL_AKTIF]).trim().toUpperCase() === 'TRUE'
    ) {
      userInfo = {
        divisi: String(r[MCOL_DIVISI]).trim().toUpperCase(),
        nama  : String(r[MCOL_NAMA]).trim()
      };
      break;
    }
  }
  if (!userInfo) throw new Error('Akses ditolak.');

  // Pilih sheet target: hari ini (default) atau kemarin jika client meminta
  // (shift lintas malam). Sheet name dari client harus cocok dengan salah
  // satu sheet divisi user — anti tampering.
  const sheet = _resolveTargetSheet(userInfo.divisi, payload.sheetName);
  if (!sheet) throw new Error('Sheet divisi tidak ditemukan.');

  const row = payload.rowIdx;
  if (!row || row < 4) throw new Error('Data baris tidak valid.');

  // Pastikan baris ini memang milik user yang login
  const rowEmail = String(sheet.getRange(row, COL_EMAIL).getValue()).trim().toLowerCase();
  if (rowEmail !== email) throw new Error('Akses ditolak — baris bukan milik Anda.');

  // Cek lock dari sheet langsung (bukan dari client) agar tidak bisa di-bypass.
  // Baca satu baris penuh supaya jam masuk & tanggal baris ikut dinilai —
  // keduanya dibutuhkan untuk menentukan tanggal kalender event pulang pada
  // shift malam (pulang < masuk berarti clock-out di hari berikutnya).
  const barisSekarang = sheet.getRange(row, 1, 1, TOTAL_COL).getValues()[0];

  // Hanya baris HARI INI atau KEMARIN (shift lintas malam) yang boleh ditulis
  // lewat Web App. Tanpa ini, payload yang dirakit manual bisa menulis ke baris
  // milik sendiri di tanggal mana pun pada sheet bulan ini/kemarin — misalnya
  // mengisi jam pulang yang lupa diisi seminggu lalu. Koreksi baris lama
  // tetap lewat admin.
  const tglBaris = barisSekarang[COL_TANGGAL - 1];
  const hariIni  = getToday();
  if (!isSameDate(tglBaris, hariIni) && !isSameDate(tglBaris, _tanggalKemarin(hariIni))) {
    throw new Error('Hanya baris hari ini atau kemarin yang bisa diisi lewat Web App. ' +
                    'Muat ulang halaman, atau hubungi admin untuk koreksi tanggal lain.');
  }

  const currentPulang = barisSekarang[COL_PULANG - 1];
  if (_webIsLocked(currentPulang, barisSekarang[COL_MASUK - 1],
                   barisSekarang[COL_TANGGAL - 1])) {
    throw new Error('Baris sudah terkunci (' + CONFIG.SELISIH_MENIT_LOCK +
                    ' menit setelah jam pulang).');
  }

  if (payload.type === 'tidakHadir') {
    // ── Lapor tidak hadir: tulis status, kosongkan semua waktu, simpan keterangan ──
    const allowed = ['Izin', 'Sakit', 'Alpha'];
    if (!allowed.includes(payload.status)) throw new Error('Status tidak valid.');
    sheet.getRange(row, COL_STATUS).setValue(payload.status);

    // Audit log: catat pembersihan jam (delete) untuk setiap kolom yang sebelumnya terisi
    const TIME_COLS = [COL_MASUK, COL_IST1_M, COL_IST1_S, COL_IST2_M, COL_IST2_S, COL_PULANG];
    const oldTimes = TIME_COLS.map(c => sheet.getRange(row, c).getValue());
    TIME_COLS.forEach((c, idx) => {
      sheet.getRange(row, c).clearContent();
      _logAuditJam_({
        email: email, sumber: 'webapp', targetSheet: sheet.getName(), row: row,
        kolomLabel: _kolomJamLabel(c), nilaiLama: oldTimes[idx], nilaiBaru: '',
      });
    });
    // Keterangan — string bebas, boleh kosong (cap 500 karakter, anti-rumus)
    const keterangan = typeof payload.keterangan === 'string'
      ? _teksAman(payload.keterangan, 500)
      : '';
    sheet.getRange(row, COL_KETERANGAN).setValue(keterangan);

  } else if (payload.type === 'stamp') {
    // ── Catat satu aksi: tulis jam ke kolom yang sesuai ──
    const ACTION_MAP = {
      masuk      : COL_MASUK,
      ist1Mulai  : COL_IST1_M,
      ist1Selesai: COL_IST1_S,
      ist2Mulai  : COL_IST2_M,
      ist2Selesai: COL_IST2_S,
      pulang     : COL_PULANG,
    };
    const col = ACTION_MAP[payload.action];
    if (!col) throw new Error('Aksi tidak valid: ' + payload.action);
    if (!payload.time) throw new Error('Jam tidak boleh kosong.');

    // Validasi format di SERVER — client memang sudah memvalidasi, tapi
    // payload bisa dirakit manual. Tanpa ini teks apa pun (termasuk "=..."
    // yang akan jadi rumus) tertulis ke kolom jam dan merusak rumus L–O.
    const jam = String(payload.time).trim();
    if (!/^([01]\d|2[0-3]):[0-5]\d$/.test(jam)) {
      throw new Error('Format jam tidak valid. Gunakan HH:MM, contoh: 07:30');
    }

    // Tolak kombinasi masuk→pulang yang melebihi BATAS_JAM_SHIFT. Rumus L
    // membaca pulang < masuk sebagai shift lintas malam, jadi salah ketik
    // (atau jam pagi untuk shift kemarin yang lupa ditutup) menjadi ~24 jam
    // kerja. Rumusnya tidak diubah; input yang jelas keliru dicegah di sini.
    if (col === COL_MASUK || col === COL_PULANG) {
      const masukBaru  = col === COL_MASUK  ? jam : barisSekarang[COL_MASUK  - 1];
      const pulangBaru = col === COL_PULANG ? jam : barisSekarang[COL_PULANG - 1];
      if (_isFilled(masukBaru) && _isFilled(pulangBaru)) {
        const durasi = _durasiShiftJam_(masukBaru, pulangBaru);
        if (durasi > BATAS_JAM_SHIFT) {
          throw new Error(
            'Durasi kerja menjadi ' + decimalToHHMM(durasi) + ' jam (masuk ' +
            _webFmtTime(masukBaru) + ', pulang ' + _webFmtTime(pulangBaru) + '), ' +
            'melebihi batas ' + BATAS_JAM_SHIFT + ' jam.\n' +
            'Periksa kembali jamnya. Kalau Anda lupa clock-out kemarin, hubungi admin untuk koreksi.'
          );
        }
      }
    }

    // Telat lebih dari BATAS_TELAT_MENIT dari jam mulai plan → alasan wajib.
    // Dulu hanya browser yang mewajibkan, jadi payload tanpa keterangan
    // (DevTools) lolos. Alasan yang sudah ada di kolom U ikut dihitung,
    // misalnya saat clock-in ulang setelah jam masuk dihapus.
    if (col === COL_MASUK) {
      const planBaris = barisSekarang[COL_PLAN - 1];
      const adaAlasan =
        (typeof payload.keterangan === 'string' && payload.keterangan.trim() !== '') ||
        String(barisSekarang[COL_TELAT - 1] || '').trim() !== '';
      if (_telatWajibAlasan_(planBaris, jam) && !adaAlasan) {
        throw new Error(_teksTelat_(planBaris, jam) + '.\nAlasan telat wajib diisi.');
      }
    }

    // Pulang lebih awal dari jam selesai plan → alasan pulang awal wajib.
    // Sama seperti telat: dulu hanya browser yang mewajibkan.
    if (col === COL_PULANG) {
      const planBaris = barisSekarang[COL_PLAN - 1];
      const adaAlasan =
        (typeof payload.keterangan === 'string' && payload.keterangan.trim() !== '') ||
        String(barisSekarang[COL_PULANG_AWAL - 1] || '').trim() !== '';
      if (_pulangAwalWajibAlasan_(planBaris, jam) && !adaAlasan) {
        throw new Error(_teksPulangAwal_(planBaris, jam) + '.\nAlasan pulang awal wajib diisi.');
      }
    }

    // Baca nilai lama SEBELUM overwrite untuk audit log
    const oldVal = sheet.getRange(row, col).getValue();
    _webSetTime(sheet, row, col, jam);
    _logAuditJam_({
      email: email, sumber: 'webapp', targetSheet: sheet.getName(), row: row,
      kolomLabel: _kolomJamLabel(col), nilaiLama: oldVal, nilaiBaru: jam,
    });

    // Stamp masuk → otomatis set Status = Hadir
    if (payload.action === 'masuk') {
      sheet.getRange(row, COL_STATUS).setValue('Hadir');
    }

    // Simpan catatan telat ke COL_TELAT, catatan pulang awal ke COL_PULANG_AWAL
    if (payload.action === 'masuk' &&
        typeof payload.keterangan === 'string' && payload.keterangan.trim()) {
      sheet.getRange(row, COL_TELAT).setValue(_teksAman(payload.keterangan, 500));
    }
    if (payload.action === 'pulang' &&
        typeof payload.keterangan === 'string' && payload.keterangan.trim()) {
      sheet.getRange(row, COL_PULANG_AWAL).setValue(_teksAman(payload.keterangan, 500));
    }

    // Stamp masuk/pulang → simpan status UPS & PC (replace, bukan append)
    if (payload.action === 'masuk' || payload.action === 'pulang') {
      const label = payload.action === 'masuk' ? 'ON' : 'OFF';
      const ups   = payload.ups  ? 'UPS:' + label : 'UPS:-';
      const pc    = payload.pc   ? 'PC:'  + label : 'PC:-';
      const newSegment = ups + ' ' + pc;

      const existing = String(sheet.getRange(row, COL_DEVICE).getValue() || '');
      const slots    = _parseDeviceStatus(existing);
      if (payload.action === 'masuk')  slots.masuk  = newSegment;
      else                              slots.pulang = newSegment;
      sheet.getRange(row, COL_DEVICE).setValue(_renderDeviceStatus(slots));
    }

  } else if (payload.type === 'plan') {
    // ── Input plan jam kerja (start - end) ──
    const plan = String(payload.plan || '').trim();
    if (!/^([01]\d|2[0-3]):[0-5]\d - ([01]\d|2[0-3]):[0-5]\d$/.test(plan)) {
      throw new Error('Format plan tidak valid. Gunakan HH:MM - HH:MM.');
    }
    // Plan terkunci setelah clock-in. Dulu staf bisa clock-in 08:32 dengan
    // plan 08:02 (tidak telat), lalu mengganti plan ke 08:00: catatan akhirnya
    // telat 32 menit tanpa alasan. Koreksi plan setelah clock-in lewat admin.
    if (_isFilled(barisSekarang[COL_MASUK - 1])) {
      throw new Error('Plan tidak bisa diubah setelah jam masuk tercatat.\n' +
                      'Kalau plan perlu dikoreksi, hubungi admin.');
    }
    const planLama = barisSekarang[COL_PLAN - 1];
    sheet.getRange(row, COL_PLAN).setValue(plan);
    _logAuditJam_({
      email: email, sumber: 'webapp', targetSheet: sheet.getName(), row: row,
      kolomLabel: _kolomJamLabel(COL_PLAN), nilaiLama: planLama, nilaiBaru: plan,
    });

  } else if (payload.type === 'deleteJam') {
    // ── Hapus satu kolom jam (untuk koreksi salah input) ──
    const ACTION_MAP = {
      masuk      : COL_MASUK,
      ist1Mulai  : COL_IST1_M,
      ist1Selesai: COL_IST1_S,
      ist2Mulai  : COL_IST2_M,
      ist2Selesai: COL_IST2_S,
      pulang     : COL_PULANG,
    };
    const col = ACTION_MAP[payload.action];
    if (!col) throw new Error('Aksi tidak valid: ' + payload.action);

    const oldVal = sheet.getRange(row, col).getValue();
    sheet.getRange(row, col).clearContent();

    // Kalau yang dihapus adalah Masuk dan tidak ada jam lain → reset Status juga
    if (payload.action === 'masuk') {
      const otherTimes = [COL_IST1_M, COL_IST1_S, COL_IST2_M, COL_IST2_S, COL_PULANG]
        .map(c => sheet.getRange(row, c).getValue())
        .some(v => v !== '' && v !== null);
      if (!otherTimes) sheet.getRange(row, COL_STATUS).clearContent();
    }

    // Hapus device segment yang bersangkutan (masuk → ON segment, pulang → OFF segment)
    if (payload.action === 'masuk' || payload.action === 'pulang') {
      const existing = String(sheet.getRange(row, COL_DEVICE).getValue() || '');
      const slots    = _parseDeviceStatus(existing);
      if (payload.action === 'masuk')  slots.masuk  = '';
      else                              slots.pulang = '';
      sheet.getRange(row, COL_DEVICE).setValue(_renderDeviceStatus(slots));
    }

    _logAuditJam_({
      email: email, sumber: 'webapp', targetSheet: sheet.getName(), row: row,
      kolomLabel: _kolomJamLabel(col), nilaiLama: oldVal, nilaiBaru: '',
    });

  } else {
    throw new Error('Tipe submit tidak valid.');
  }

  Logger.log('✓ Web submit: ' + email + ' baris ' + row +
    ' type=' + payload.type +
    (payload.action ? ' action=' + payload.action : '') +
    (payload.status ? ' status=' + payload.status : ''));
  return { ok: true };
}

// ── _webIsLocked — Cek apakah baris sudah dikunci ────────────────────
// Kini delegasi ke _barisSudahTerkunci() di Lock.js — SATU sumber kebenaran
// yang dipakai bersama onEditInstalled (edit langsung di sheet) supaya Web App
// dan sheet tidak pernah berbeda aturan.
//
// Dua perbaikan dibanding versi lama yang berdiri sendiri di sini:
//   1. Ambangnya sekarang CONFIG.SELISIH_MENIT_LOCK (Config.js), bukan
//      angka 30 yang ditulis mati.
//   2. Tanggal baris ikut dihitung. Versi lama selalu menganggap jam pulang
//      terjadi HARI INI, lalu kalau hasilnya di masa depan dimundurkan sehari.
//      Untuk shift malam yang barisnya milik kemarin, itu bisa salah kunci.
//
// masukVal & tglBaris opsional — kalau tidak diberikan, perilakunya kembali
// menganggap jam pulang terjadi hari ini.
function _webIsLocked(pulangVal, masukVal, tglBaris) {
  if (!pulangVal && pulangVal !== 0) return false;
  return _barisSudahTerkunci(pulangVal, masukVal, tglBaris, new Date());
}

// ── _webFmtTime — Format nilai waktu dari Sheets ke "HH:mm" ──────────
// Sheets menyimpan waktu sebagai fraksi hari (0.333 = 08:00),
// objek Date, atau kadang string "HH:mm". Fungsi ini menormalisasi ketiganya.
function _webFmtTime(val) {
  if (!val && val !== 0) return '';
  if (val instanceof Date) {
    return Utilities.formatDate(val, CONFIG.TIMEZONE, 'HH:mm');
  }
  if (typeof val === 'number' && val > 0) {
    const totalMenit = Math.round(val * 1440);
    const h = Math.floor(totalMenit / 60);
    const m = totalMenit % 60;
    return String(h).padStart(2, '0') + ':' + String(m).padStart(2, '0');
  }
  if (typeof val === 'string' && val.includes(':')) return val;
  return '';
}

// ── _webSetTime — Tulis string "HH:mm" ke sel sheet ──────────────────
// Sheets akan auto-konversi string waktu menjadi time serial.
// Jika timeStr kosong, sel dikosongkan.
function _webSetTime(sheet, row, col, timeStr) {
  const cell = sheet.getRange(row, col);
  if (!timeStr) {
    cell.clearContent();
    return;
  }
  cell.setValue(timeStr).setNumberFormat('HH:mm');
}

// ── Device status helpers ────────────────────────────────────────────
// Format kolom T (DEVICE):
//   "<masuk-segment> | <pulang-segment>"
//   contoh: "UPS:ON PC:ON | UPS:OFF PC:OFF"
// Masuk segment selalu mengandung "ON" (atau hanya "-" kalau dua-duanya unchecked)
// Pulang segment selalu mengandung "OFF" (atau hanya "-")
// Parser pakai presence ON/OFF dulu, fallback ke posisi (slot 0 = masuk, 1 = pulang).

function _parseDeviceStatus(existing) {
  const parts = String(existing || '').split('|').map(s => s.trim()).filter(Boolean);
  let masuk = '', pulang = '';
  const ambiguous = [];
  for (const p of parts) {
    const hasOn  = /\bON\b/.test(p);
    const hasOff = /\bOFF\b/.test(p);
    if (hasOn && !hasOff)      masuk  = p;
    else if (hasOff && !hasOn) pulang = p;
    else                        ambiguous.push(p); // "UPS:- PC:-" — pakai posisi
  }
  // Fallback posisi untuk segment ambigu (semua dash)
  for (let i = 0; i < ambiguous.length; i++) {
    if (!masuk)       masuk  = ambiguous[i];
    else if (!pulang) pulang = ambiguous[i];
  }
  return { masuk, pulang };
}

function _renderDeviceStatus(slots) {
  const out = [];
  if (slots.masuk)  out.push(slots.masuk);
  if (slots.pulang) out.push(slots.pulang);
  return out.join(' | ');
}
