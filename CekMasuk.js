// ═══════════════════════════════════════════════════════════════════════
// CEKMASUK.JS — Checker staff yang belum mengisi jam Masuk + notif email
//
// Berisi:
//   cekBelumIsiMasuk()       — scan baris hari ini, kirim email summary/divisi
//   _kirimEmailBelumMasuk()  — susun & kirim email (To + Cc fleksibel)
// ═══════════════════════════════════════════════════════════════════════

// ── cekBelumIsiMasuk — Cek harian staff belum absen masuk ─────────────
// Dipanggil via trigger pukul CONFIG.JAM_CEK_MASUK (default 09:00), kecuali
// hari Minggu.
// Untuk tiap divisi di CONFIG.DIVISI: cari staff dengan status Hadir/kosong
// DAN kolom Masuk kosong, lalu kirim 1 email summary.
//   - Divisi yang punya email di EMAIL_DIVISI → To: email divisi, Cc: EMAIL_HR
//   - Divisi yang TIDAK terdaftar             → To: EMAIL_HR saja (tanpa Cc)
function cekBelumIsiMasuk() {
  _requireAdmin();
  const today = getToday();

  // Hari Minggu tidak dikirim (diputuskan 13 Nov 2026). Baris Minggu
  // tetap dibuat, sehingga dulu semua staf yang libur ikut terdaftar
  // "belum absen masuk" setiap Minggu.
  if (today.getDay() === 0) {
    Logger.log('cekBelumIsiMasuk: hari Minggu — email tidak dikirim.');
    return;
  }

  for (const divisi of CONFIG.DIVISI) {
    // Tentukan tujuan email: pakai email divisi bila ada, jika tidak fallback HR.
    const emailDivisi = CONFIG.EMAIL_DIVISI[divisi];
    let to, cc;
    if (emailDivisi && emailDivisi.length > 0) {
      to = emailDivisi;
      cc = CONFIG.EMAIL_HR;
    } else {
      to = CONFIG.EMAIL_HR;
      cc = [];
    }
    if (!to || to.length === 0) {
      Logger.log('• Divisi "' + divisi + '" tidak ada tujuan email (EMAIL_HR kosong) — skip.');
      continue;
    }

    const sheet = getSheetAktifDivisi(divisi);
    if (!sheet) {
      Logger.log('• Sheet divisi "' + divisi + '" tidak ditemukan — skip.');
      continue;
    }

    const data  = sheet.getDataRange().getValues();
    const hasil = [];
    for (let i = 3; i < data.length; i++) {
      const tgl    = data[i][COL_TANGGAL - 1];
      const nama   = String(data[i][COL_NAMA   - 1]).trim();
      const status = String(data[i][COL_STATUS - 1]).trim();
      const masuk  = String(data[i][COL_MASUK  - 1]).trim();

      if (!isSameDate(tgl, today)) continue;
      if (status !== '' && status !== 'Hadir') continue; // Sakit/Izin/Cuti aman
      if (masuk !== '') continue;                         // sudah absen masuk
      if (!nama) continue;                                // baris kosong
      hasil.push(nama);
    }

    if (hasil.length === 0) {
      Logger.log('✓ ' + divisi + ': semua sudah isi jam masuk.');
      continue;
    }

    _kirimEmailBelumMasuk(divisi, hasil, to, cc, today);
    Logger.log('✉ ' + divisi + ': ' + hasil.length + ' staff belum masuk — email terkirim.');
  }
}

// ── _kirimEmailBelumMasuk — Susun & kirim email summary ───────────────
// to/cc : array email. Cc dihilangkan bila kosong. Pakai GmailApp (scope gmail.send).
function _kirimEmailBelumMasuk(divisi, daftarNama, to, cc, today) {
  const tanggalStr = Utilities.formatDate(today, CONFIG.TIMEZONE, 'EEEE, dd MMMM yyyy');
  const subject = '[' + CONFIG.NAMA_INSTANSI + '] Staff belum absen masuk — ' +
    divisi + ' (' + tanggalStr + ')';

  const baris = daftarNama.map((n, idx) => (idx + 1) + '. ' + n).join('\n');
  const body =
    'Halo,\n\n' +
    'Berikut staff divisi ' + divisi + ' yang BELUM mengisi jam Masuk per ' +
    tanggalStr + ':\n\n' +
    baris + '\n\n' +
    'Mohon ditindaklanjuti.\n\n' +
    '— Sistem Absensi ' + CONFIG.NAMA_INSTANSI;

  const options = {};
  if (cc && cc.length > 0) options.cc = cc.join(',');

  try {
    GmailApp.sendEmail(to.join(','), subject, body, options);
  } catch (e) {
    Logger.log('❌ Gagal kirim email divisi ' + divisi + ': ' + e.message);
  }
}
