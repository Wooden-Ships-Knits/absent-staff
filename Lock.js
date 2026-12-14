// ═══════════════════════════════════════════════════════════════════════
// LOCK.JS — Aturan "baris terkunci setelah pulang" + pengingat jam pulang
//
// Berisi:
//   _extractHM()             — normalisasi nilai jam dari Sheets → {h, m}
//   _menitSejakPulang()      — berapa menit sejak event pulang terjadi
//   _barisSudahTerkunci()    — SATU sumber kebenaran aturan penguncian
//   _belumTutupShift()       — baris yang jam pulangnya belum diisi
//   _barisBelumTutupDi()     — cari baris belum tutup di sepotong data sheet
//   _hitungSegmenKunci()     — pecah rentang baris jadi segmen, lewati yang terbuka
//   cekBelumIsiPulang()      — reminder sore untuk staf yang belum isi pulang
//
// DUA titik penegakan memakai _barisSudahTerkunci() yang sama:
//   1. Web App — _webIsLocked() di WebAppServer.js menolak submit
//   2. Sheet   — onEditInstalled() di Triggers.js menolak edit, seketika
// Keduanya berbiaya nol. Lihat catatan di bagian bawah file soal kenapa tidak
// ada lapis ketiga berbasis proteksi range.
// ═══════════════════════════════════════════════════════════════════════

// ── _extractHM — Normalisasi nilai jam dari sel Sheets ────────────────
// Sheets menyimpan jam dalam tiga bentuk berbeda tergantung bagaimana nilainya
// masuk: objek Date, angka fraksi hari (0.708 = 17:00), atau string "HH:mm".
// Versi lama fungsi ini TIDAK menangani angka fraksi — padahal itu bentuk
// paling umum untuk sel berformat jam — sehingga baris yang jamnya tersimpan
// sebagai angka selalu dianggap "format tidak valid" dan tidak pernah dikunci.
// Return: { h, m } atau null kalau nilainya bukan jam yang bisa dibaca.
function _extractHM(val) {
  if (val instanceof Date) return { h: val.getHours(), m: val.getMinutes() };

  if (typeof val === 'number' && val > 0 && val < 2) {
    const totalMenit = Math.round(val * 1440);
    return { h: Math.floor(totalMenit / 60) % 24, m: totalMenit % 60 };
  }

  if (typeof val === 'string' && val.includes(':')) {
    const parts = val.split(':');
    const h = parseInt(parts[0], 10);
    const m = parseInt(parts[1], 10);
    if (isNaN(h) || isNaN(m)) return null;
    return { h: h, m: m };
  }

  return null;
}

// ── _menitSejakPulang — Berapa menit sejak event pulang benar-benar terjadi ─
// tglBaris dipakai sebagai jangkar tanggal, bukan "hari ini", supaya baris
// lama tetap dihitung benar. Untuk shift malam (jam pulang < jam masuk),
// clock-out terjadi di hari BERIKUTNYA setelah tanggal baris.
// Return: jumlah menit (>= 0), atau null kalau jam pulang belum diisi / tidak
// terbaca / event-nya masih di masa depan (mis. jam diisi maju).
function _menitSejakPulang(pulangVal, masukVal, tglBaris, now) {
  const pulangHM = _extractHM(pulangVal);
  if (!pulangHM) return null;

  const dasar = (tglBaris instanceof Date) ? tglBaris : now;
  const tgl   = new Date(dasar.getFullYear(), dasar.getMonth(), dasar.getDate());

  const masukHM = _extractHM(masukVal);
  if (masukHM) {
    const pMin = pulangHM.h * 60 + pulangHM.m;
    const mMin = masukHM.h  * 60 + masukHM.m;
    if (pMin < mMin) tgl.setDate(tgl.getDate() + 1);   // lintas tengah malam
  }

  const jamPulang = new Date(
    tgl.getFullYear(), tgl.getMonth(), tgl.getDate(), pulangHM.h, pulangHM.m, 0
  );

  if (jamPulang > now) return null;   // diisi maju — event-nya belum terjadi
  return (now - jamPulang) / 60000;
}

// ── _barisSudahTerkunci — Aturan penguncian, satu sumber kebenaran ────
// Ambang waktunya CONFIG.SELISIH_MENIT_LOCK (Config.js).
function _barisSudahTerkunci(pulangVal, masukVal, tglBaris, now) {
  const menit = _menitSejakPulang(pulangVal, masukVal, tglBaris, now || new Date());
  return menit !== null && menit >= CONFIG.SELISIH_MENIT_LOCK;
}

// ── _belumTutupShift — Baris yang shift-nya belum ditutup ────────────
// True kalau jam masuk sudah diisi tapi jam pulang masih kosong — staf sedang
// atau baru selesai bekerja dan belum sempat clock-out.
//
// Predikat ini dipakai proteksi hari lampau (_bersihkanProteksiLama dan
// _segelSheetBulanLewat di Append.js) untuk MELEWATI baris tersebut saat
// mengunci. Tanpa itu, staf yang lembur melewati tengah malam kehilangan
// aksesnya ke barisnya sendiri pukul 00:05 — persis sebelum ia sempat mengisi
// jam pulang. Setiap baris yang diarahkan _findRowForUser() (WebAppServer.js)
// ke "shift kemarin" memenuhi predikat ini, jadi kalau Web App menyuruh
// menulis ke suatu baris, proteksi pasti mengizinkannya. Kebalikannya tidak:
// Web App juga membatasi BATAS_JAM_SHIFT jam sejak masuk, sedangkan lubang
// proteksi tetap terbuka sehari penuh supaya jam pulang yang benar masih bisa
// diisi langsung di sheet.
//
// Nilai 0 (tengah malam sebagai fraksi hari) dihitung TERISI — karena itu
// pengecekannya membandingkan ke '', null, dan undefined, bukan falsy.
function _belumTutupShift(masukVal, pulangVal) {
  const terisi = v => v !== '' && v !== null && v !== undefined;
  return terisi(masukVal) && !terisi(pulangVal);
}

// ── _barisBelumTutupDi — Nomor baris sheet yang belum tutup shift ────
// data          : hasil getValues() satu blok baris penuh (A s/d V)
// barisPertama  : nomor baris SHEET untuk data[0]
// sejakTanggal  : opsional. Baris bertanggal SEBELUM tanggal ini tidak
//                 dihitung "belum tutup" — tetap dikunci walau jam pulangnya
//                 kosong. Pemanggil mengisinya dengan tanggal KEMARIN.
//
// Kenapa dibatasi: tujuan lubang proteksi hanya memberi staf shift malam
// kesempatan clock-out di baris kemarin (sama dengan _findRowForUser di
// WebAppServer.js yang hanya melihat baris kemarin). Tanpa batas ini, baris
// mana pun yang lupa diisi jam pulang — termasuk dari minggu atau bulan lalu —
// terbuka selamanya dan bisa diubah staf kapan saja.
// Return: array nomor baris sheet (bukan indeks array).
function _barisBelumTutupDi(data, barisPertama, sejakTanggal) {
  const hasil = [];
  for (let i = 0; i < data.length; i++) {
    if (sejakTanggal && isPast(data[i][COL_TANGGAL - 1], sejakTanggal)) continue;
    if (_belumTutupShift(data[i][COL_MASUK - 1], data[i][COL_PULANG - 1])) {
      hasil.push(barisPertama + i);
    }
  }
  return hasil;
}

// ── _tanggalKemarin — Tanggal kemarin relatif terhadap `today` (jam 12:00) ─
function _tanggalKemarin(today) {
  return new Date(today.getFullYear(), today.getMonth(), today.getDate() - 1, 12, 0, 0);
}

// ── _hitungSegmenKunci — Pecah rentang baris jadi segmen bersambung ──
// Mengembalikan potongan-potongan [barisMulai..barisAkhir] yang TIDAK memuat
// satu pun baris di `dikecualikan`. Dipakai untuk memasang proteksi hari lampau
// sebagai beberapa proteksi bersambung yang "melubangi" baris belum-tutup,
// bukan satu proteksi utuh.
//
// Kenapa dilubangi, bukan sekadar memundurkan batas akhir: memundurkan batas
// akan ikut membuka SEMUA baris sesudah baris terbuka pertama — termasuk baris
// staf lain yang sudah tutup. Dengan melubangi, yang kehilangan proteksi keras
// hanya baris yang memang masih perlu diisi.
// Return: [{ baris, tinggi }, ...] — kosong kalau rentangnya habis / tak valid.
function _hitungSegmenKunci(barisMulai, barisAkhir, dikecualikan) {
  const lewati = new Set(dikecualikan || []);
  const segmen = [];
  let awal = null;

  for (let r = barisMulai; r <= barisAkhir; r++) {
    if (lewati.has(r)) {
      if (awal !== null) { segmen.push({ baris: awal, tinggi: r - awal }); awal = null; }
      continue;
    }
    if (awal === null) awal = r;
  }
  if (awal !== null) segmen.push({ baris: awal, tinggi: barisAkhir - awal + 1 });

  return segmen;
}

// ── cekBelumIsiPulang — Reminder sore ────────────────────────────────
// Cari staf yang status = Hadir, sudah isi masuk, tapi belum isi pulang.
function cekBelumIsiPulang() {
  _requireAdmin();
  const today = getToday();
  const hasil = [];

  for (const divisi of CONFIG.DIVISI) {
    const sheet = getSheetAktifDivisi(divisi);
    if (!sheet) continue;

    const data = sheet.getDataRange().getValues();
    for (let i = 3; i < data.length; i++) {
      const tgl    = data[i][0];
      const nama   = String(data[i][COL_NAMA   - 1]).trim();
      const status = String(data[i][COL_STATUS - 1]).trim();
      const masuk  = String(data[i][COL_MASUK  - 1]).trim();
      const pulang = String(data[i][COL_PULANG - 1]).trim();

      if (!isSameDate(tgl, today)) continue;
      if (status !== 'Hadir' || masuk === '' || pulang !== '') continue;
      hasil.push(divisi + ' — ' + nama);
    }
  }

  if (hasil.length === 0) {
    Logger.log('Semua sudah isi jam pulang.');
    return;
  }

  try {
    SpreadsheetApp.getUi().alert(
      '⚠ Belum isi jam pulang (' + hasil.length + ' orang):\n\n' +
      hasil.join('\n')
    );
  } catch(e) {
    Logger.log('Belum isi pulang: ' + hasil.join(', '));
  }
}

// ── CATATAN: lockBarisWebSudahPulang() SUDAH DIHAPUS ───────────────
//
// Penguncian setelah jam pulang kini ditegakkan seluruhnya oleh dua titik di
// atas — _webIsLocked() untuk Web App dan onEditInstalled() untuk edit langsung
// di sheet. Keduanya berbiaya nol dan berlaku SEKETIKA, bukan menunggu jadwal.
//
// Fungsi lamanya memasang proteksi range per baris dan mengandung lima bug yang
// membuatnya gagal setiap kali jalan: snapshot proteksi basi lalu di-remove dua
// kali, find() yang membuang proteksi salah sehingga menumpuk tiap jam,
// penghapusan kunci hari lampau, tanpa LockService padahal jadwalnya bentrok
// dengan append, dan tidak idempoten. Trigger-nya sendiri ternyata tidak pernah
// terpasang, jadi fitur itu memang tidak pernah berjalan sekali pun.
//
// Sempat ditulis ulang agar proteksi per staf mencabut izin staf saat barisnya
// terkunci. Itu dibatalkan setelah dihitung: mencabut lalu mengembalikan izin
// memakan 4 tulis ACL per staf per hari (~160 detik per staf) — muat untuk 2
// staf, melewati batas 6 menit di sekitar 10 staf. Menukar kegagalan lama
// dengan kegagalan yang sama di tempat berbeda bukan perbaikan.
//
// Kalau suatu saat lapis proteksi keras untuk penguncian ini benar-benar
// dibutuhkan, prasyaratnya adalah menurunkan biaya tulis ACL lebih dulu —
// misalnya lewat executeAs USER_DEPLOYING sehingga staf tidak perlu jadi
// editor file sama sekali.
