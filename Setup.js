// ═══════════════════════════════════════════════════════════════════════
// SETUP.JS — Inisialisasi struktur sheet dan proteksi
//
// Berisi:
//   buatSheetBulanBaru()   — buat sheet kosong untuk bulan berjalan
//   setupProteksiMaster()  — kunci sheet Master_Data
//   setupValidasiBaris()   — pasang dropdown & validasi format jam per baris baru
//   setupValidasi()        — pasang validasi ke seluruh sheet yang sudah ada data
//   proteksiBarisBaru()    — pastikan proteksi permanen sheet (A:D, E:K, L:Q)
//   perbaikiProteksiSheet()— migrasi proteksi gaya lama + tambal yang kurang
// ═══════════════════════════════════════════════════════════════════════

// ── buatSheetBulanBaru — Buat sheet divisi bulan berjalan + append hari ini ─
// Dipanggil dari menu/owner dan trigger bulanan (tanggal 1 jam 05:00).
// Membuat struktur sheet bulan ini lalu langsung append baris hari ini.
function buatSheetBulanBaru() {
  _requireAdmin();
  const hasil = _buatSheetBulanUntuk(new Date());

  appendHariIni();

  const msg = '✅ Sheet bulan baru selesai!\n\n' +
    hasil.join('\n') + '\n\n' +
    'Baris hari ini sudah di-append otomatis.\n' +
    'Trigger harian akan append baris setiap pagi 06:00.';
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch(e) {}
}

// ── _buatSheetBulanUntuk — Buat sheet divisi untuk bulan dari refDate ──
// Membuat struktur header (baris 1–3) + formatting untuk setiap divisi pada
// bulan yang ditunjuk refDate. Idempotent: skip divisi yang sheet-nya sudah
// ada. TIDAK memanggil appendHariIni dan TIDAK menampilkan UI / guard admin —
// itu tanggung jawab pemanggil (buatSheetBulanBaru, appendBesok).
// Return: array string ringkasan hasil per divisi.
function _buatSheetBulanUntuk(refDate) {
  const ss        = SpreadsheetApp.getActiveSpreadsheet();
  const namaBulan = Utilities.formatDate(refDate, CONFIG.TIMEZONE, 'MMM_yyyy');
  const hasil     = [];

  for (const divisi of CONFIG.DIVISI) {
    const namaSheet = divisi + '_' + namaBulan;

    if (ss.getSheetByName(namaSheet)) {
      hasil.push('⚠ ' + namaSheet + ' sudah ada — skip');
      continue;
    }

    const sheet = ss.insertSheet(namaSheet);
    _tulisStrukturSheetAbsensi(sheet, divisi, refDate);
    _proteksiHeaderAbsensi(sheet);

    hasil.push('✓ ' + namaSheet + ' dibuat (kosong — baris diisi appendHariIni/appendBesok)');
  }

  return hasil;
}

// ── _tulisStrukturSheetAbsensi — Judul, legenda, header, lebar kolom ──
// SATU sumber tampilan baris 1–3 sheet absensi. Dipakai _buatSheetBulanUntuk()
// (di atas) dan generateFullMonth() (Rekap.js) — sebelumnya keduanya menyalin
// blok yang sama sehingga bisa berbeda diam-diam kalau hanya satu yang diubah.
// Teks & lebar kolom diambil dari HEADER_ABSENSI / LEBAR_KOLOM_ABSENSI
// (Config.js). Teks header kolom Tanggal & Nama juga dipakai _isSheetAbsensi()
// untuk mengenali sheet absensi.
function _tulisStrukturSheetAbsensi(sheet, divisi, refDate) {
  sheet.setTabColor('#1D9E75');
  sheet.setHiddenGridlines(true);

  // Baris 1: Judul
  sheet.getRange(1, 1, 1, TOTAL_COL).merge()
    .setValue('ABSENSI ' + divisi + ' — ' +
      Utilities.formatDate(refDate, CONFIG.TIMEZONE, 'MMMM yyyy').toUpperCase())
    .setBackground('#0F6E56').setFontColor('#FFFFFF')
    .setFontSize(12).setFontWeight('bold')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  sheet.setRowHeight(1, 28);

  // Baris 2: Legenda warna. Legenda terakhir melebar sampai kolom terakhir.
  const legends = [
    [1,  4, 'ABU = sudah lewat',    '#F1EFE8', '#5F5E5A'],
    [5,  4, 'PUTIH = bisa diedit',  '#FFFFFF',  '#2C2C2A'],
    [9,  4, 'UNGU = formula auto',  '#EEEDFE',  '#534AB7'],
    [13, _lebarKolom(13, TOTAL_COL), 'KUNING = hari ini', '#FFF9C4', '#633806'],
  ];
  for (const [startCol, span, text, bg, fg] of legends) {
    sheet.getRange(2, startCol, 1, span).merge()
      .setValue(text).setBackground(bg).setFontColor(fg)
      .setFontSize(9).setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setBorder(true,true,true,true,false,false,
        '#B0D9C8', SpreadsheetApp.BorderStyle.SOLID);
  }
  sheet.setRowHeight(2, 16);

  // Baris 3: Header kolom
  for (let col = 0; col < HEADER_ABSENSI.length; col++) {
    const [text, bg, fg] = HEADER_ABSENSI[col];
    sheet.getRange(3, col + 1)
      .setValue(text).setBackground(bg).setFontColor(fg)
      .setFontWeight('bold').setFontSize(9)
      .setHorizontalAlignment('center').setVerticalAlignment('middle')
      .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP)
      .setBorder(true,true,true,true,false,false,
        '#B0D9C8', SpreadsheetApp.BorderStyle.SOLID);
  }
  sheet.setRowHeight(3, 44);

  LEBAR_KOLOM_ABSENSI.forEach((w, i) => sheet.setColumnWidth(i + 1, w));
  sheet.setFrozenRows(3);
}

// ── _proteksiHeaderAbsensi — Kunci baris 1–3, hanya akun pemanggil ────
// Dipakai _buatSheetBulanUntuk() dan generateFullMonth() (Rekap.js).
// Proteksi segmen yang diparkir di _BARIS_PARKIR (lihat di bawah) sengaja
// bertumpuk dengan proteksi ini.
function _proteksiHeaderAbsensi(sheet) {
  const headerProt = sheet.getRange(1, 1, 3, TOTAL_COL).protect();
  headerProt.setDescription('Header — hanya owner yang bisa edit');
  headerProt.setWarningOnly(false);
  headerProt.removeEditors(headerProt.getEditors());
  if (headerProt.canDomainEdit()) headerProt.setDomainEdit(false);
  headerProt.addEditor(Session.getEffectiveUser());
  return headerProt;
}

// ── setupProteksiMaster — Kunci sheet Master_Data ─────────────────────
// Hapus proteksi lama lalu kunci seluruh sheet untuk owner + admin
// (CONFIG.ADMIN_EMAILS di Config.js).
function setupProteksiMaster() {
  _requireAdmin();
  const ss     = SpreadsheetApp.getActiveSpreadsheet();
  const master = ss.getSheetByName(CONFIG.SHEET_MASTER);
  if (!master) return;

  master.getProtections(SpreadsheetApp.ProtectionType.SHEET)
    .forEach(p => p.remove());

  const prot = master.protect();
  prot.setDescription('Hanya HRD/owner yang bisa edit Master_Data');
  prot.setWarningOnly(false);
  prot.removeEditors(prot.getEditors());
  if (prot.canDomainEdit()) prot.setDomainEdit(false);
  prot.addEditor(Session.getEffectiveUser());
  for (const adminEmail of CONFIG.ADMIN_EMAILS) {
    try { prot.addEditor(adminEmail); } catch(e) {}
  }
  Logger.log('Proteksi Master_Data selesai dengan ' +
             CONFIG.ADMIN_EMAILS.length + ' admin.');
}

// ── setupValidasiBaris — Pasang dropdown & validasi per baris baru ────
// Dipanggil setiap kali ada baris baru di-append atau sheet di-generate
function setupValidasiBaris(sheet, startRow, numRows) {
  if (!sheet || numRows <= 0) return;

  // E: Status (dropdown)
  sheet.getRange(startRow, COL_STATUS, numRows, 1).setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList(['Hadir', 'Sakit', 'Izin', 'Alpha', 'Red Day'], true)
      .setHelpText('Pilih: Hadir / Sakit / Izin / Alpha / Red Day')
      .setAllowInvalid(false).build()
  );

  // F: Masuk — wajib diisi dengan format HH:MM
  sheet.getRange(startRow, COL_MASUK, numRows, 1).setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireFormulaSatisfied('=ISNUMBER(TIMEVALUE(' + columnToLetter(COL_MASUK) + startRow + '))')
      .setHelpText('Format jam: HH:MM — contoh 07:30')
      .setAllowInvalid(false).build()
  );

  // G–K: opsional, jika diisi harus HH:MM
  [COL_IST1_M, COL_IST1_S, COL_IST2_M, COL_IST2_S, COL_PULANG].forEach(c => {
    const col = columnToLetter(c);
    sheet.getRange(startRow, c, numRows, 1).setDataValidation(
      SpreadsheetApp.newDataValidation()
        .requireFormulaSatisfied(
          '=OR(' + col + startRow + '="",ISNUMBER(TIMEVALUE(' + col + startRow + ')))'
        )
        .setHelpText('Kosongkan jika tidak ada. Format: HH:MM')
        .setAllowInvalid(false).build()
    );
  });

  // P: NOTE (admin only — dropdown)
  sheet.getRange(startRow, COL_NOTE, numRows, 1).setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList([
        'HALF DAY', 'HALF DAY RED DAY', 'RED DAY', 'RED DAY DOUBLE',
        'SAVING DAY RED DAY/SUNDAY', 'SWAP RED DAY', 'VACATION PAID',
        'FLEX DAY', 'ADDITIONAL PAID', 'MATERNITY LEAVE',
        'SICK PAID', 'SICK UNPAID', 'DAY OFF UNPAID',
      ], true)
      .setHelpText('Pilih jenis keterangan hari khusus')
      .setAllowInvalid(false).build()
  );

  // Q: SUNDAY/RED DAY (admin only — dropdown)
  sheet.getRange(startRow, COL_SUNDAY, numRows, 1).setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList(['SWAP', 'DOUBLE', 'HALF DAY SUNDAY'], true)
      .setHelpText('Pilih: SWAP / DOUBLE / HALF DAY SUNDAY')
      .setAllowInvalid(false).build()
  );

  // S: PLAN (admin only — input bebas start-end via WebApp, tanpa dropdown)
  sheet.getRange(startRow, COL_PLAN, numRows, 1).clearDataValidations();
}

// ── setupValidasi — Pasang validasi ke seluruh sheet ──────────────────
// Dipakai untuk sheet yang sudah ada datanya (retroactive)
function setupValidasi(sheet) {
  if (!sheet) return;
  const lastRow  = sheet.getLastRow();
  const dataRows = lastRow - 3;
  if (dataRows <= 0) return;
  setupValidasiBaris(sheet, 4, dataRows);
  Logger.log('Validasi selesai: ' + sheet.getName());
}

// ── PROT_DESC — Identitas proteksi permanen per sheet absensi ─────────
// Deskripsi dipakai sebagai KUNCI PENCARIAN: _pastikanProteksiSheet()
// menemukan kembali proteksinya lewat string ini untuk memutuskan "buat baru"
// vs "geser yang sudah ada". Jangan diubah tanpa menjalankan
// perbaikiProteksiSheet() sesudahnya — proteksi lama akan jadi yatim dan
// tetap mengunci sel tanpa ada yang mengelolanya.
const PROT_DESC = {
  AD       : 'Sistem — A:D terkunci (admin only)',
  LQ       : 'Sistem — L:Q formula & admin only',
  EK_DEPAN : 'Sistem — E:K baris mendatang (admin only)',
  RV_DEPAN : 'Sistem — R:V baris mendatang (admin only)',
  // Dipakai _bersihkanProteksiLama() di Append.js. Nilainya SAMA PERSIS dengan
  // deskripsi yang dipakai versi sebelumnya, supaya proteksi konsolidasi yang
  // sudah terpasang di sheet lama tetap dikenali dan tidak dibuat ulang.
  LAMPAU   : 'Hari lalu — terkunci (konsolidasi)',
};

// Proteksi per staf: satu baris miliknya sendiri di blok hari berjalan.
// Deskripsinya diakhiri email supaya bisa dicari kembali secara deterministik
// dan supaya pemiliknya terbaca langsung dari daftar proteksi Google Sheets.
const PROT_STAF_EK = 'Staf E:K — ';
const PROT_STAF_RV = 'Staf R:V — ';

// ── _isProteksiGayaLama — Kenali proteksi buatan desain sebelumnya ────
// Desain lama menaruh satu proteksi per staf per hari ('Nama — email (baris
// X–Y)') plus blok harian 'Admin only — A:D/P:Q ...'. Semuanya harus dibuang
// saat migrasi: kalau dibiarkan, ia tumpang tindih dengan proteksi permanen
// yang baru, dan sel di irisan dua proteksi hanya bisa diedit oleh orang yang
// jadi editor di KEDUANYA — staf akan terkunci dari barisnya sendiri.
function _isProteksiGayaLama(desc) {
  return /^Admin only — (P:Q|A:D)/.test(desc)      // blok harian gaya lama
      || / \(baris \d+–\d+\)$/.test(desc)          // 'Nama — email (baris X–Y)'
      || desc === 'Sistem — E:K input staf';       // blok E:K antara, tanpa isolasi
}

// ── _isProteksiSistem — Proteksi yang dikelola _pastikanProteksiSheet ─
// Rentangnya digeser tiap hari oleh fungsi itu, jadi tidak boleh dihapus pihak
// lain: membuat ulang satu proteksi memakan ~2 menit (dua tulis ACL). Dipakai
// _bersihkanProteksiLama() di Append.js sebagai guard.
function _isProteksiSistem(desc) {
  const d = desc || '';
  return d === PROT_DESC.AD
      || d === PROT_DESC.LQ
      || d === PROT_DESC.EK_DEPAN
      || d === PROT_DESC.RV_DEPAN
      // Awalan, bukan sama-dengan: proteksi hari lampau kini bisa terpecah jadi
      // beberapa segmen ('… (2)', '… (3)') supaya baris yang belum isi jam
      // pulang tidak ikut terkunci. Lihat _selaraskanSegmenProteksi() di bawah.
      || d.indexOf(PROT_DESC.LAMPAU) === 0
      || d.indexOf(PROT_STAF_EK) === 0
      || d.indexOf(PROT_STAF_RV) === 0;
}

// ── _emailStafAktif — Daftar email staf aktif untuk satu divisi ───────
function _emailStafAktif(divisi) {
  const master = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_MASTER);
  if (!master) return [];
  const target = String(divisi).trim().toUpperCase();
  return master.getRange(MASTER_RANGE).getValues()
    .filter(r => String(r[MCOL_DIVISI]).trim().toUpperCase() === target &&
                 String(r[MCOL_AKTIF]).trim().toUpperCase() === 'TRUE')
    .map(r => String(r[MCOL_EMAIL]).trim().toLowerCase())
    .filter(Boolean);
}

// ── _cariProteksi — Temukan proteksi berdasarkan deskripsi persis ─────
function _cariProteksi(sheet, desc) {
  for (const p of sheet.getProtections(SpreadsheetApp.ProtectionType.RANGE)) {
    if (p.getDescription() === desc) return p;
  }
  return null;
}

// ── _sinkronEditorProteksi — Samakan daftar editor, tulis seminimal mungkin ─
// INI operasi termahal di seluruh sistem. Pada spreadsheet ini satu tulis ACL
// memakan ~40 detik (terukur lewat Diagnostik.js: removeEditors 17 editor =
// 82 dtk, addEditor = 38–43 dtk). Karena itu fungsi ini membandingkan dulu dan
// hanya menulis kalau memang beda — pada hari biasa daftar editor tidak
// berubah sama sekali sehingga biayanya NOL. getEditors() sendiri cuma ~1 ms,
// jadi pengecekannya praktis gratis.
// Return: jumlah operasi tulis ACL yang benar-benar dilakukan.
function _sinkronEditorProteksi(prot, perluEmail, kebal) {
  const perlu = new Set(
    perluEmail.map(e => String(e || '').trim().toLowerCase()).filter(Boolean)
  );

  const ada = new Set(
    prot.getEditors()
      .map(u => { try { return String(u.getEmail() || '').toLowerCase(); } catch(e) { return ''; } })
      .filter(Boolean)
  );

  // kebal = alamat yang tidak boleh/tidak bisa dicabut: owner spreadsheet dan
  // akun yang menjalankan script. Google menolak pencabutan owner, dan owner
  // selalu ikut terbawa di daftar editor proteksi baru. Tanpa pengecualian ini
  // setiap pemanggilan akan mengira ada editor "berlebih" lalu menulis ulang
  // ACL sia-sia tiap hari — persis biaya yang sedang kita hilangkan.
  const kebalSet = new Set(
    (kebal || []).map(e => String(e || '').trim().toLowerCase()).filter(Boolean)
  );

  const lebih  = [...ada].filter(e => !kebalSet.has(e) && !perlu.has(e));
  const kurang = [...perlu].filter(e => !ada.has(e));

  let tulis = 0;

  // Kalau file di-share ke seluruh domain ("semua orang di <domain> bisa
  // edit"), proteksi baru ikut mewarisi izin domain itu dan SEMUA user domain
  // tetap bisa mengedit rentang ini walaupun tidak ada di daftar editor.
  // Matikan sekali; canDomainEdit() sendiri murah, jadi di hari biasa nol tulis.
  if (prot.canDomainEdit()) {
    try { prot.setDomainEdit(false); tulis++; }
    catch(e) { Logger.log('⚠ setDomainEdit(false) gagal: ' + e.message); }
  }

  if (lebih.length) {
    try { prot.removeEditors(lebih); tulis++; }
    catch(e) { Logger.log('⚠ removeEditors gagal: ' + e.message); }
  }

  // addEditors sekaligus = SATU tulis ACL (~40 dtk) untuk berapa pun jumlah
  // alamatnya — itu inti penghematannya. Tapi satu alamat tak valid akan
  // menggagalkan SELURUH batch, jadi kalau gagal diulang satu per satu supaya
  // alamat bermasalahnya terisolasi dan tercatat. Lebih mahal, tapi hanya
  // terjadi kalau memang ada email salah di Master_Data / ADMIN_EMAILS.
  if (kurang.length) {
    try {
      prot.addEditors(kurang);
      tulis++;
    } catch(e) {
      Logger.log('⚠ addEditors batch gagal (' + e.message + ') — ulangi satu per satu');
      for (const em of kurang) {
        try { prot.addEditor(em); tulis++; }
        catch(err) { Logger.log('   ✗ editor ditolak: ' + em + ' — ' + err.message); }
      }
    }
  }

  return tulis;
}

// ── _descSegmen — Deskripsi proteksi untuk segmen ke-i ────────────────
// Segmen pertama memakai deskripsi dasar apa adanya supaya proteksi yang sudah
// terpasang di sheet lama tetap dikenali dan tidak perlu dibuat ulang.
function _descSegmen(base, i) {
  return i === 0 ? base : base + ' (' + (i + 1) + ')';
}

// ── _BARIS_PARKIR — Tempat memarkir proteksi segmen yang tidak terpakai ─
// Baris 1 adalah header. Memarkir jauh lebih murah daripada remove + create
// (~2 menit per proteksi baru), dan baris header memang tidak boleh diedit
// staf, jadi proteksi yang mampir ke sana tidak pernah menghalangi siapa pun.
// Semua penyapu proteksi di sistem ini melewati baris ≤ 3, jadi yang terparkir
// juga tidak akan terhapus tanpa sengaja.
//
// Ini SATU-SATUNYA tempat di sistem yang sengaja membiarkan proteksi bertumpuk
// — dengan 'Header — hanya owner yang bisa edit' (dipasang saat sheet dibuat).
// Aman karena kedua proteksi sama-sama tidak memuat staf sebagai editor: apa
// pun aturan irisan yang dipakai Google, hasil untuk staf tetap "tertutup".
// Alternatifnya, memarkir di lastRow + 1, justru berbahaya: baris besok yang
// dibuat appendBesok pukul 22:00 akan tertimpa sampai lintasan berikutnya
// pukul 00:05.
const _BARIS_PARKIR = 1;

// ── _selaraskanSegmenProteksi — Satu deskripsi dasar, banyak segmen ───
// Memasang proteksi baris-penuh (A:V) untuk setiap segmen di `segmen`, lalu
// memarkir proteksi segmen berlebih dari pemanggilan sebelumnya.
//
// Dipakai proteksi hari lampau — baik konsolidasi bulan berjalan
// (_bersihkanProteksiLama) maupun segel bulan lewat (_segelSheetBulanLewat) —
// yang kini harus melompati baris yang jam pulangnya belum diisi.
//
// Idempoten dan murah: rentang hanya digeser kalau memang beda, daftar editor
// hanya ditulis kalau memang beda. Di hari yang tidak ada perubahan, biayanya
// nol tulis ACL.
//
// budgetMs membatasi pembuatan proteksi BARU (~2 tulis ACL ≈ 80 detik masing-
// masing). Segmen yang tidak kebagian anggaran dilaporkan lewat `tertunda` dan
// dikerjakan pemanggilan berikutnya — barisnya sementara tanpa proteksi keras,
// tapi tetap dijaga onEditInstalled dan Web App.
// Return: { acl, dibuat, digeser, diparkir, tertunda }
function _selaraskanSegmenProteksi(sheet, base, segmen, editor, kebal, budgetMs) {
  const mulai = Date.now();
  const batas = (typeof budgetMs === 'number') ? budgetMs : 120000; // ~2 menit
  const hasil = { acl: 0, dibuat: 0, digeser: 0, diparkir: 0, tertunda: 0 };

  for (let i = 0; i < segmen.length; i++) {
    const desc = _descSegmen(base, i);
    const s    = segmen[i];
    let prot   = _cariProteksi(sheet, desc);

    if (!prot) {
      if (Date.now() - mulai > batas) { hasil.tertunda++; continue; }
      prot = sheet.getRange(s.baris, 1, s.tinggi, TOTAL_COL).protect();
      prot.setDescription(desc);
      prot.setWarningOnly(false);
      hasil.dibuat++;
    } else {
      const r = prot.getRange();
      if (r.getRow()    !== s.baris || r.getNumRows()    !== s.tinggi ||
          r.getColumn() !== 1       || r.getNumColumns() !== TOTAL_COL) {
        prot.setRange(sheet.getRange(s.baris, 1, s.tinggi, TOTAL_COL));
        hasil.digeser++;
      }
    }

    hasil.acl += _sinkronEditorProteksi(prot, editor, kebal);
  }

  // Segmen berlebih — jumlah lubang berkurang sejak pemanggilan terakhir.
  // Diparkir, bukan dihapus, supaya tidak perlu dibayar ulang saat lubangnya
  // muncul lagi besok.
  for (let i = segmen.length; ; i++) {
    const prot = _cariProteksi(sheet, _descSegmen(base, i));
    if (!prot) break;
    const r = prot.getRange();
    if (r.getRow() !== _BARIS_PARKIR || r.getNumRows() !== 1) {
      prot.setRange(sheet.getRange(_BARIS_PARKIR, 1, 1, TOTAL_COL));
      hasil.diparkir++;
    }
  }

  return hasil;
}

// ── _pastikanProteksiSheet — Proteksi permanen per sheet, bukan per hari ──
//
// KENAPA DESAINNYA BEGINI
// Versi lama membuat proteksi BARU setiap hari: satu per staf (E:O) plus blok
// A:D dan P:Q. Padahal daftar editornya identik tiap hari. Dengan biaya ~40
// detik per tulis ACL, 18 tulis per hari ≈ 15 menit — jauh di atas batas 6
// menit Apps Script, sehingga appendBesok gagal 100% dan mati tepat di tahap
// proteksi.
//
// Sekarang: TIGA proteksi permanen per sheet bulan, dibuat sekali lalu tiap
// hari cuma digeser rentangnya dengan setRange() — operasi metadata rentang,
// bukan tulis ACL.
// TATA LETAK PROTEKSI (tidak ada rentang staf yang bertumpuk dengan rentang lain)
//
//   Jendela = baris pertama yang tanggalnya belum lewat s/d baris terakhir.
//   Baris lampau dikunci proteksi konsolidasi (_bersihkanProteksiLama).
//
//   ┌ seluruh baris data (4 s/d terakhir) ───────────────────────────┐
//   │ A:D  (1–4)   admin only — Tanggal/Hari/Nama/Email, diisi sistem │
//   │ L:Q  (12–17) admin only — rumus L:O + NOTE (P) + SUNDAY (Q)     │
//   └────────────────────────────────────────────────────────────────┘
//   Di baris lampau, A:D & L:Q bertumpuk dengan proteksi konsolidasi —
//   aman karena keduanya admin-only. Tujuannya: baris kemarin yang sengaja
//   dilubangi (belum isi jam pulang) tetap terkunci di kolom sistem.
//   ┌ blok HARI BERJALAN, per staf, satu baris masing-masing ────────┐
//   │ E:K  (5–11)  admin + staf pemilik baris itu saja                │
//   │ R:V  (18–22) admin + staf pemilik baris itu saja                │
//   └────────────────────────────────────────────────────────────────┘
//   ┌ baris bertanggal MENDATANG ────────────────────────────────────┐
//   │ E:K  (5–11)  admin only — harinya belum tiba                    │
//   │ R:V  (18–22) admin only                                         │
//   └────────────────────────────────────────────────────────────────┘
//
// KENAPA SALING LEPAS, BUKAN BERTUMPUK
// Cara paling ringkas sebenarnya satu blok E:K untuk semua staf, lalu proteksi
// per baris ditumpuk di atasnya. Itu ditolak karena bergantung pada asumsi
// bahwa sel di irisan dua proteksi hanya bisa diedit oleh editor KEDUANYA —
// perilaku yang tidak didokumentasikan Google. Dengan rentang saling lepas,
// isolasi per baris berlaku apa pun aturan irisannya.
//
// Web App berjalan atas nama staf (executeAs USER_ACCESSING), jadi staf harus
// jadi editor pada baris miliknya sendiri supaya submit-nya tidak ditolak.
// _doSubmitAbsensi_() hanya menulis ke E:K dan R:V — cocok dengan pembagian di
// atas, dan tidak pernah menyentuh L:Q.
//
// Proteksi per staf mengikuti blok hari berjalan lewat setRange() saja, jadi
// pergantian hari tidak memakan tulis ACL sama sekali. Supaya staf shift malam
// (00:00–06:00) langsung dapat akses ke baris hari barunya, geserProteksiHarian()
// dijadwalkan tiap tengah malam — lihat setupTrigger().
//
// PERUBAHAN PERILAKU yang disengaja: kolom L:O (rumus) kini benar-benar admin
// only. Sebelumnya ikut masuk rentang E:O per staf sehingga staf sebenarnya
// bisa menimpa rumus M/N/O.
//
// budgetMs membatasi pembuatan proteksi BARU (yang mahal) dalam satu eksekusi.
// Sisanya dikerjakan pemanggilan berikutnya — fungsi ini idempoten, jadi aman
// dan memang dirancang untuk dijalankan berulang sampai lengkap.
function _pastikanProteksiSheet(sheet, divisi, budgetMs) {
  const mulai   = Date.now();
  const batas   = (typeof budgetMs === 'number') ? budgetMs : 140000; // ~2.3 menit
  const lastRow = sheet.getLastRow();
  const hasil   = { dibuat: [], digeser: [], acl: 0, tertunda: [], pesan: '' };

  if (lastRow < 4) { hasil.pesan = 'belum ada baris data'; return hasil; }

  // Jendela: baris pertama yang tanggalnya BELUM lewat, s/d baris terakhir
  const today = getToday();
  const kolA  = sheet.getRange(4, COL_TANGGAL, lastRow - 3, 1).getValues();
  let barisMulai = -1;
  for (let i = 0; i < kolA.length; i++) {
    const d = kolA[i][0];
    if (d instanceof Date && !isPast(d, today)) { barisMulai = i + 4; break; }
  }
  if (barisMulai === -1) {
    hasil.pesan = 'tidak ada baris hari ini/mendatang — proteksi hari lampau menangani';
    return hasil;
  }

  // BLOK HARI BERJALAN = baris-baris bertanggal SAMA dengan baris pertama
  // jendela. Baris di blok inilah yang dilindungi per staf. Baris bertanggal
  // MENDATANG (dibuat appendBesok jam 22:00) belum boleh disentuh staf mana
  // pun — harinya belum tiba — jadi dikunci admin-only sampai bergeser.
  const idxMulai = barisMulai - 4;
  const tglBlok  = kolA[idxMulai][0];
  let blokAkhir  = barisMulai;
  for (let i = idxMulai + 1; i < kolA.length; i++) {
    const d = kolA[i][0];
    if (!(d instanceof Date) || !isSameDate(d, tglBlok)) break;
    blokAkhir = i + 4;
  }

  const emailOwner = String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
  const admin      = (CONFIG.ADMIN_EMAILS || []).map(e => String(e).trim().toLowerCase());

  // Pemilik file bisa berbeda dari akun yang menjalankan script (trigger jalan
  // atas nama pemasangnya). Keduanya kebal pencabutan.
  let emailPemilik = '';
  try {
    emailPemilik = String(SpreadsheetApp.getActiveSpreadsheet().getOwner().getEmail() || '').toLowerCase();
  } catch(e) { /* file di Shared Drive tidak punya owner tunggal */ }
  const kebal = [emailOwner, emailPemilik];

  // Isi blok hari berjalan. Diambil dari sheet, bukan dari urutan Master_Data,
  // supaya tetap benar kalau ada staf yang ditambah/dinonaktifkan di tengah
  // bulan dan urutan barisnya bergeser.
  const dataBlok  = sheet
    .getRange(barisMulai, 1, blokAkhir - barisMulai + 1, TOTAL_COL)
    .getValues();
  const emailBlok = dataBlok.map(r => String(r[COL_EMAIL - 1]).trim().toLowerCase());

  // CATATAN: daftar editor per staf TIDAK ikut memperhitungkan status terkunci
  // (≥ SELISIH_MENIT_LOCK menit setelah jam pulang). Pernah dicoba: mencabut
  // staf saat terkunci lalu mengembalikannya di baris hari berikutnya memakan
  // 4 tulis ACL per staf per hari ≈ 160 detik per staf. Untuk 2 staf masih
  // muat, 10 staf sudah melewati batas 6 menit — persis kegagalan yang sedang
  // kita perbaiki, cuma pindah tempat.
  // Penguncian setelah jam pulang tetap ditegakkan SEKETIKA dan berbiaya nol
  // oleh onEditInstalled (Triggers.js) dan _webIsLocked (WebAppServer.js).
  // Yang dijaga proteksi di sini adalah isolasi antar staf, dan itu tidak
  // pernah berubah sepanjang hari sehingga tidak memakan tulis ACL sama sekali.

  // Baris mendatang. Kalau belum ada, proteksinya "diparkir" di satu baris
  // kosong tepat di bawah data — memarkir jauh lebih murah (setRange, ~1 dtk)
  // daripada menghapus lalu membuat ulang saat besok muncul (~2 menit).
  const adaDepan     = (blokAkhir + 1) <= lastRow;
  const depanBaris   = adaDepan ? blokAkhir + 1 : lastRow + 1;
  const depanTinggi  = adaDepan ? (lastRow - blokAkhir) : 1;

  const spec = [
    // Seluruh baris data (4 s/d terakhir) — tidak pernah boleh disentuh staf.
    // Sengaja mulai dari baris 4, bukan dari jendela: baris kemarin yang
    // dilubangi proteksi hari lampau (staf belum isi jam pulang) dengan begitu
    // tetap terkunci di A:D dan L:Q. Di baris lampau lainnya blok ini
    // bertumpuk dengan proteksi hari lampau — aman, keduanya admin-only.
    { desc: PROT_DESC.AD, baris: 4, tinggi: lastRow - 3,
      kol: COL_TANGGAL, lebar: _lebarKolom(COL_TANGGAL, COL_EMAIL), editor: admin },
    { desc: PROT_DESC.LQ, baris: 4, tinggi: lastRow - 3,
      kol: COL_EFEKTIF, lebar: _lebarKolom(COL_EFEKTIF, COL_SUNDAY), editor: admin },

    // Baris bertanggal mendatang — admin-only sampai harinya tiba
    { desc: PROT_DESC.EK_DEPAN, baris: depanBaris, tinggi: depanTinggi,
      kol: COL_STATUS, lebar: _lebarKolom(COL_STATUS, COL_PULANG), editor: admin },
    { desc: PROT_DESC.RV_DEPAN, baris: depanBaris, tinggi: depanTinggi,
      kol: COL_KETERANGAN, lebar: _lebarKolom(COL_KETERANGAN, COL_PULANG_AWAL), editor: admin },
  ];

  // Satu pasang proteksi per staf, masing-masing HANYA menutupi barisnya
  // sendiri di blok hari berjalan. Rentangnya saling lepas — tidak ada yang
  // bertumpuk dengan proteksi blok di atas — sehingga isolasinya tidak
  // bergantung pada bagaimana Google memperlakukan proteksi yang beririsan.
  //   E:K (5–11)  jam masuk/istirahat/pulang + status
  //   R:V (18–22) keterangan, PLAN, device, catatan telat & pulang awal
  //               (Web App menulis ke kolom-kolom ini juga — lihat
  //                _doSubmitAbsensi_ di WebAppServer.js)
  for (let i = 0; i < emailBlok.length; i++) {
    const em = emailBlok[i];
    if (!em) continue;
    const baris  = barisMulai + i;
    const editor = admin.concat([em]);
    spec.push({ desc: PROT_STAF_EK + em, baris: baris, tinggi: 1,
                kol: COL_STATUS, lebar: _lebarKolom(COL_STATUS, COL_PULANG), editor: editor });
    spec.push({ desc: PROT_STAF_RV + em, baris: baris, tinggi: 1,
                kol: COL_KETERANGAN, lebar: _lebarKolom(COL_KETERANGAN, COL_PULANG_AWAL), editor: editor });
  }

  for (const s of spec) {
    try {
      let prot = _cariProteksi(sheet, s.desc);

      if (!prot) {
        // Pembuatan baru = 2 tulis ACL ≈ 2 menit. Hormati anggaran waktu:
        // lebih baik satu proteksi tertunda ke run berikutnya daripada seluruh
        // eksekusi mati kena batas 6 menit dan tidak ada yang tersimpan.
        if (Date.now() - mulai > batas) { hasil.tertunda.push(s.desc); continue; }

        prot = sheet.getRange(s.baris, s.kol, s.tinggi, s.lebar).protect();
        prot.setDescription(s.desc);
        prot.setWarningOnly(false);
        hasil.acl += _sinkronEditorProteksi(prot, s.editor, kebal);
        hasil.dibuat.push(s.desc);
        Logger.log('✓ proteksi dibuat: ' + sheet.getName() + ' — ' + s.desc);
        continue;
      }

      // Sudah ada → cukup geser rentangnya kalau perlu (murah, bukan tulis ACL)
      const r = prot.getRange();
      if (r.getRow()    !== s.baris || r.getNumRows()    !== s.tinggi ||
          r.getColumn() !== s.kol   || r.getNumColumns() !== s.lebar) {
        prot.setRange(sheet.getRange(s.baris, s.kol, s.tinggi, s.lebar));
        hasil.digeser.push(s.desc);
      }

      // Daftar editor ditulis ulang HANYA kalau berubah (staf masuk/keluar,
      // admin berubah, atau baris baru terkunci). Hari biasa: nol tulis ACL.
      //
      // Anggaran waktu dicek lebih dulu: begitu terlampaui — artinya sudah ada
      // tulis ACL mahal di iterasi sebelumnya — sisanya ditunda ke pemanggilan
      // berikutnya. Menunda sinkronisasi aman karena penguncian tetap ditegakkan
      // seketika oleh onEditInstalled dan Web App; proteksi hanya lapis kerasnya.
      if (Date.now() - mulai > batas) {
        hasil.tertunda.push('sinkron editor: ' + s.desc);
      } else {
        hasil.acl += _sinkronEditorProteksi(prot, s.editor, kebal);
      }
    } catch(e) {
      hasil.tertunda.push(s.desc + ' (' + e.message + ')');
      Logger.log('⚠ proteksi gagal di ' + sheet.getName() + ' — ' + s.desc + ': ' + e.message);
    }
  }

  // Proteksi milik staf yang sudah tidak punya baris di blok hari berjalan
  // (nonaktif / pindah divisi) dibuang. Kalau dibiarkan, rentangnya tertinggal
  // di baris lama dan bisa membuka kembali baris lampau yang mestinya terkunci
  // proteksi konsolidasi.
  const emailAktif = new Set(emailBlok.filter(Boolean));
  for (const p of sheet.getProtections(SpreadsheetApp.ProtectionType.RANGE)) {
    const d = p.getDescription() || '';
    let em = null;
    if (d.indexOf(PROT_STAF_EK) === 0) em = d.slice(PROT_STAF_EK.length);
    else if (d.indexOf(PROT_STAF_RV) === 0) em = d.slice(PROT_STAF_RV.length);
    if (em && !emailAktif.has(em)) {
      try { p.remove(); hasil.digeser.push('buang ' + d); } catch(e) {}
    }
  }

  hasil.pesan = 'baris ' + barisMulai + '–' + lastRow +
    (hasil.dibuat.length   ? ', ' + hasil.dibuat.length   + ' dibuat'   : '') +
    (hasil.digeser.length  ? ', ' + hasil.digeser.length  + ' digeser'  : '') +
    ', ' + hasil.acl + ' tulis ACL' +
    (hasil.tertunda.length ? ', ' + hasil.tertunda.length + ' TERTUNDA' : '');
  Logger.log('proteksi ' + sheet.getName() + ': ' + hasil.pesan +
             ' (' + Math.round((Date.now() - mulai) / 1000) + ' dtk)');
  return hasil;
}

// ── proteksiBarisBaru — Dipanggil setelah baris baru di-append ────────
// Nama dipertahankan supaya call site di Append.js / Rekap.js tetap terbaca,
// tapi isinya kini delegasi ke _pastikanProteksiSheet() yang bekerja per
// SHEET, bukan per baris. Parameter startRow/numRows tidak lagi dibutuhkan
// karena proteksi permanen selalu menutupi seluruh jendela baris aktif.
function proteksiBarisBaru(sheet, divisi) {
  return _pastikanProteksiSheet(sheet, divisi);
}

// ── geserProteksiHarian — Pindahkan proteksi per staf ke baris hari baru ──
// Dijadwalkan tiap tengah malam oleh setupTrigger(). Isinya praktis hanya
// setRange() — tidak ada tulis ACL — jadi selesai dalam hitungan detik.
//
// Tanpa ini ada lubang nyata: baris untuk besok dibuat appendBesok jam 22:00
// dan dikunci admin-only karena harinya belum tiba. Begitu lewat tengah malam
// baris itu menjadi "hari ini", tapi proteksi per staf masih menempel di baris
// kemarin sampai appendHariIni jalan jam 06:00. Staf shift malam yang mengisi
// absen pukul 00:00–06:00 akan ditolak selama jeda itu.
function geserProteksiHarian() {
  // Trigger jalan atas nama pemasangnya (admin). Guard ini mencegah fungsi
  // dipanggil staf dari Web App lewat google.script.run.
  _requireAdmin();
  const today = getToday();

  for (const divisi of CONFIG.DIVISI) {
    const sheet = getSheetAktifDivisi(divisi);
    if (!sheet) continue;
    try {
      // URUTANNYA PENTING. Geser dulu proteksi per staf ke baris hari baru,
      // BARU kunci baris kemarin. Kalau dibalik, proteksi konsolidasi (baris 4
      // s/d kemarin) sesaat bertumpang tindih dengan proteksi per staf yang
      // masih menempel di baris kemarin — dan efek irisan proteksi tidak
      // didokumentasikan Google, jadi lebih baik tidak pernah terjadi.
      const r = _pastikanProteksiSheet(sheet, divisi);

      // Tanpa langkah ini ada lubang enam jam tiap malam: proteksi per staf
      // dan blok A:D/L:Q sudah pindah ke baris hari baru pukul 00:05, sementara
      // konsolidasi baru menyusul di appendHariIni pukul 06:00. Di antaranya,
      // baris kemarin tidak ditutupi proteksi apa pun dan bisa diubah oleh
      // siapa saja yang punya akses editor ke file.
      const hapus = _bersihkanProteksiLama(sheet, today);

      Logger.log('geserProteksiHarian ' + divisi + ': ' + r.pesan +
                 (hapus ? ' | ' + hapus + ' proteksi lampau dikonsolidasi' : ''));
    } catch(e) {
      Logger.log('⚠ geserProteksiHarian gagal di ' + divisi + ': ' + e.message);
    }
  }
}

// ── perbaikiProteksiSheet — Migrasi + tambal proteksi semua sheet divisi ──
// Menu manual. Tiga tugas, semuanya idempoten:
//   1. Buang proteksi gaya lama (per staf per hari) yang kalau dibiarkan akan
//      tumpang tindih dengan proteksi permanen dan justru mengunci staf.
//   2. Pasang / geser proteksi permanen di tiap sheet divisi: 4 blok +
//      2 proteksi per staf aktif.
//   3. Laporkan apa yang masih tertunda.
//
// Jalankan berulang sampai laporannya bersih. Pembuatan proteksi baru memakan
// ~2 menit masing-masing, jadi satu kali jalan mungkin belum menuntaskan semua
// sheet — itu normal dan bukan error.
function perbaikiProteksiSheet() {
  _requireAdmin();
  let ui;
  try { ui = SpreadsheetApp.getUi(); } catch(e) { return; }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) { ui.alert('⚠ Sistem sedang sibuk. Coba lagi.'); return; }

  try {
    const ss    = SpreadsheetApp.getActiveSpreadsheet();
    const mulai = Date.now();
    const BATAS = 240000; // 4 menit, sisakan ruang untuk dialog hasil
    const baris = [];

    for (const divisi of CONFIG.DIVISI) {
      const sheets = ss.getSheets().filter(s => {
        const n = s.getName();
        return (n === divisi || n.startsWith(divisi + '_')) && _isSheetAbsensi(s);
      });

      for (const sheet of sheets) {
        if (Date.now() - mulai > BATAS) {
          baris.push('⏸ ' + sheet.getName() + ': ditunda — anggaran waktu habis');
          continue;
        }

        // 1. Buang proteksi gaya lama
        let dibuang = 0;
        try {
          for (const p of sheet.getProtections(SpreadsheetApp.ProtectionType.RANGE)) {
            if (_isProteksiGayaLama(p.getDescription() || '')) { p.remove(); dibuang++; }
          }
        } catch(e) {
          baris.push('⚠ ' + sheet.getName() + ': gagal buang proteksi lama — ' + e.message);
        }

        // 2. Pasang / geser proteksi permanen
        const sisa = Math.max(0, BATAS - (Date.now() - mulai));
        const r    = _pastikanProteksiSheet(sheet, divisi, sisa);

        baris.push((r.tertunda.length ? '⏸ ' : '✓ ') + sheet.getName() + ': ' +
                   (dibuang ? dibuang + ' proteksi lama dibuang, ' : '') + r.pesan);
      }
    }

    const adaTertunda = baris.some(b => b.startsWith('⏸'));
    ui.alert(
      (adaTertunda ? '⏸ Sebagian selesai — jalankan lagi' : '✅ Proteksi rapi'),
      baris.join('\n') +
      (adaTertunda
        ? '\n\nPembuatan proteksi baru memakan ~2 menit masing-masing.\n' +
          'Jalankan menu ini lagi untuk melanjutkan sisanya.'
        : ''),
      ui.ButtonSet.OK
    );
  } finally {
    lock.releaseLock();
  }
}

// ── perbaruiEditorAdmin — Tambahkan admin baru ke semua proteksi ──────
// Jalankan sekali dari menu Admin setiap kali ada admin baru ditambahkan
// ke CONFIG.ADMIN_EMAILS agar langsung punya akses ke seluruh sheet.
function perbaruiEditorAdmin() {
  _requireAdmin();
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const owner = Session.getEffectiveUser();

  let totalSheet = 0, totalProt = 0, totalGagal = 0;

  for (const divisi of CONFIG.DIVISI) {
    const sheets = ss.getSheets().filter(s =>
      s.getName().startsWith(divisi + '_') || s.getName() === divisi
    );

    for (const sheet of sheets) {
      totalSheet++;
      const prots = sheet.getProtections(SpreadsheetApp.ProtectionType.RANGE);

      for (const prot of prots) {
        // Pastikan owner selalu ada
        try { prot.addEditor(owner); } catch(e) {}

        for (const adminEmail of CONFIG.ADMIN_EMAILS) {
          try {
            prot.addEditor(adminEmail);
            totalProt++;
          } catch(e) {
            totalGagal++;
            Logger.log('⚠ Gagal: ' + adminEmail + ' — ' + e.message);
          }
        }
      }
    }
  }

  // Re-apply proteksi Master_Data — ini adalah SHEET protection (bukan RANGE),
  // jadi tidak ter-cover loop di atas. Tanpa baris ini, admin baru di Config.js
  // tidak akan bisa edit Master_Data sampai setupAwal dijalankan ulang.
  try { setupProteksiMaster(); } catch(e) { Logger.log('⚠ Master_Data: ' + e.message); }

  const msg = '✅ Selesai!\n\n' +
    'Sheet diproses : ' + totalSheet + '\n' +
    'Proteksi update: ' + totalProt + '\n' +
    'Master_Data    : proteksi di-refresh\n' +
    (totalGagal > 0 ? '⚠ Gagal        : ' + totalGagal + '\n' : '') +
    '\nSemua admin di CONFIG.ADMIN_EMAILS sudah ditambahkan.';
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch(e) {}
}
