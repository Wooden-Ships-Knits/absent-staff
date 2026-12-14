# Skenario Uji End-to-End — Sistem Absensi

File ini tidak ikut ter-push ke Apps Script (`clasp` hanya mengirim `.js`, `.html`, `.json`).

## 0. Sebelum mulai

**JANGAN uji pakai `deploy.sh`.** Script itu langsung push + deploy ke 11 spreadsheet produksi.

- `.clasp.json` saat ini mengarah ke project testing (`scriptId 1HCMUqL3…`, `DIVISI ['STAFF - TESTING']`). Pastikan dulu dengan `clasp open`.
- Push ke project testing saja: `clasp push --force`.
- Uji Web App lewat **Deploy → Test deployments** (URL `/dev`, deployment `@HEAD`, menjalankan kode terbaru tanpa bikin versi). Deployment bernomor ("TESTING - V…") tetap menjalankan versi lama sampai di-deploy ulang. **Per 18 Nov 2026:** link yang dulu "TESTING - V6" sudah diperbarui ke versi @9 ("TESTING - V9 - ALASAN PULANG AWAL"), jadi link itu menjalankan kode putaran 1–5. V1 (@4) dan V2 (@3) masih kode lama. Setiap push baru ke project testing **tidak** otomatis masuk ke link itu; untuk itu perlu `clasp deploy -i <id> -d "<keterangan>"` lagi.
- Trigger di project testing selalu menjalankan kode terbaru hasil push. Jadi setelah push, trigger 22:00 / 00:05 / 06:00 di spreadsheet testing ikut memakai kode baru.
- **Rollback** ke kode asli: `cd /Users/ws/Documents/automation-prada/absent-staff.backup-20261113 && clasp push --force` (`.clasp.json` di folder backup juga mengarah ke project testing).
- **Rollback** ke kode putaran 3 (sebelum aturan telat/plan): `cd /Users/ws/Documents/automation-prada/absent-staff-tools/snapshot-r3 && clasp push --force`. Ke kode putaran 4 (yang di-deploy ke produksi 18 Nov 2026): folder `snapshot-r4`. Ke kode putaran 5 (sebelum file Settings dilepas): folder `snapshot-r5`. Setelah rollback apa pun, link deployment bernomor perlu di-deploy ulang juga.
- Siapkan 3 akun: **ADMIN** (ada di `ADMIN_EMAILS`), **STAF-A**, dan **STAF-B** (keduanya ada di Master_Data dengan Aktif = TRUE). Ketiganya Editor file testing.

Pemeriksaan otomatis (tanpa spreadsheet), wajib lolos sebelum push:

```
cd /Users/ws/Documents/automation-prada/absent-staff-tools
TZ=Asia/Makassar node golden-master.js <folder-kode-lama> /Users/ws/Documents/automation-prada/absent-staff
```

Baris terakhir harus `0 berbeda TIDAK diharapkan | rumus/rekap berbeda: 0` dan exit code 0. Skenario bertanda `BEDA*` adalah perubahan perilaku yang disengaja (perbaikan bug); cek detailnya dengan `DETAIL=1`. Per putaran 5: 111 skenario, 51 `BEDA*` dibanding kode asli. Harness menyamakan baris `DIVISI` semua versi ke `IF - TESTING` sebelum menjalankan, jadi perbedaan nama divisi di `Config.js` tidak memengaruhi hasil. `SHOW=<potongan nama skenario>` menampilkan rekaman lengkap satu skenario.

---

## A. Verifikasi refactor (kontrak kolom / Master_Data / header)

| ID | Langkah (sebagai ADMIN) | Hasil yang diharapkan | ✓ |
|---|---|---|---|
| A1 | Hapus/rename sheet bulan depan kalau ada, lalu jalankan `appendBesok` dari menu pada tanggal terakhir bulan, atau `_buatSheetBulanUntuk(new Date(2026,11,1))` dari editor | Sheet baru: judul, 4 legenda, 22 header, lebar kolom, freeze 3 baris **sama persis** dengan sheet bulan sebelumnya | |
| A2 | Menu **Append Hari Ini** | Baris per staf aktif terbentuk, 22 kolom. Rumus L/M/N/O di baris baru **teksnya identik** dengan baris lama (bandingkan di formula bar, beda nomor baris saja) | |
| A3 | Isi jam masuk dengan teks `abc` di kolom F baris hari ini | Ditolak validasi (format HH:MM). Kolom G–K kosong boleh, isi `abc` ditolak | |
| A4 | Menu **Rekap Per Bulan** → sheet bulan ini → periode `UJI` → SEMUA | Sheet `Rekap_IF - TESTING_UJI` terbentuk. Angka sama dengan rekap yang dibuat dari kode lama untuk sheet yang sama | |
| A5 | Menu **Tarik Data Lintas Bulan** dengan rentang 2 bulan | Data muncul urut tanggal + nama, kolom A–T, hari Minggu merah | |
| A6 | Menu **Perbaiki Proteksi Sheet** | Data → Protected sheets & ranges: blok A:D (4 kolom), L:Q (6), E:K (7), R:V (5), dan proteksi per staf hanya di baris hari ini | |
| A7 | Web App sebagai STAF-A | Nama, divisi, tanggal tampil benar (pembacaan Master_Data) | |

## B. Alur harian (urutan trigger)

Jalankan manual dari editor sesuai urutan. Perhatikan **Executions** untuk durasi dan error.

| ID | Langkah | Hasil yang diharapkan | ✓ |
|---|---|---|---|
| B1 | `appendBesok` | Baris besok terbentuk. E:K & R:V baris besok **admin-only** (STAF-A tidak bisa mengetik di sana) | |
| B2 | `appendBesok` sekali lagi | Tidak ada baris dobel. Log: "sudah ada — baris dilewati" | |
| B3 | `geserProteksiHarian` (idealnya setelah 00:00) | Proteksi per staf pindah ke baris hari ini. Baris kemarin terkunci kecuali baris yang masuk-nya terisi tapi pulang kosong | |
| B4 | `appendHariIni` | Tidak dobel. Baris hari lalu terkunci. Durasi < 6 menit | |
| B5 | `cekBelumIsiMasuk` | 1 email per divisi berisi staf yang belum isi masuk | |
| B6 | Jalankan `laporanTrigger` sebagai owner **dan** sebagai admin lain | Catat apakah ada trigger ganda (lihat bug #9) | |

## C. Web App (sebagai staf)

| ID | Langkah | Hasil yang diharapkan | ✓ |
|---|---|---|---|
| C1 | STAF-A buka Web App, simpan Plan `08:00 - 17:00` | Kolom S baris STAF-A terisi | |
| C2 | Stamp Masuk (jam sekarang, UPS & PC dicentang) | F terisi, E = Hadir, T = `UPS:ON PC:ON` | |
| C3 | Stamp Masuk dengan jam > plan + 30 menit | Wajib isi alasan telat. Alasan tersimpan di U | |
| C4 | Stamp Pulang | K terisi, T = `UPS:ON PC:ON \| UPS:OFF PC:OFF` | |
| C5 | Tunggu > `SELISIH_MENIT_LOCK` menit, reload | Status terkunci, tidak bisa edit | |
| C6 | STAF-B: Tidak Hadir → Sakit + keterangan | E = Sakit, F–K kosong, R terisi | |
| C7 | STAF-B: hapus jam (🗑️) | Kolom jam kosong. Kalau Masuk dihapus & jam lain kosong, Status ikut kosong | |
| C8 | Tab Riwayat | Riwayat bulan ini tampil, urut terbaru | |
| C9 | Akun yang tidak terdaftar / Aktif = FALSE | Pesan "tidak terdaftar" + tombol Ganti Akun | |
| C10 | Hari berikutnya: STAF-A **sengaja tidak isi pulang** kemarin (masuk pagi), buka Web App pagi | **Sejak putaran 3:** Web App membuka baris **hari ini** + banner kuning "Jam pulang Anda tanggal … belum diisi". Baris kemarin tidak lagi terisi ~24 jam (lihat I2–I3) | |

## D. Edit langsung di sheet (onEditInstalled)

| ID | Langkah | Hasil yang diharapkan | ✓ |
|---|---|---|---|
| D1 | STAF-A edit jam di baris sendiri hari ini | Berhasil | |
| D2 | STAF-A edit baris STAF-B | Dibatalkan + alert | |
| D3 | STAF-A edit kolom A–D / L / P / Q | Dibatalkan + alert | |
| D4 | STAF-A ketik angka di kolom L, M, N, atau O baris sendiri yang tidak terproteksi | Ditolak + alert. **Rumusnya kembali**: cek formula bar, bukan angka mati | |
| D5 | ADMIN edit kolom mana pun | Berhasil, tercatat di `_AuditLog` kalau kolom jam | |
| D6 | Setelah C2–C7, owner menjalankan `rawatServer` dari editor (atau tunggu trigger 2 jam), lalu cek `_AuditLog` | **Sejak putaran 3:** ada baris Sumber `webapp` untuk setiap perubahan jam C2–C7 | |
| D7 | STAF-A paste 2 baris sekaligus yang mencakup baris STAF-B (di area tanpa proteksi) | Ditolak, data **tidak** dikosongkan, ada baris "DITOLAK…" di `_AuditLog` | |

## E. Kasus perubahan data staf (peta dampak)

| ID | Langkah | Yang dicatat | ✓ |
|---|---|---|---|
| E1 | Tambah staf baru di Master_Data siang hari, jalankan Append Hari Ini | Staf baru tidak dapat baris hari ini (perilaku saat ini) | |
| E2 | Ubah email STAF-B di Master_Data | Web App STAF-B ditolak untuk baris hari ini/besok | |
| E3 | Ubah nama STAF-B di Master_Data | **Sejak putaran 2:** Web App tetap menemukan baris STAF-B (dicocokkan lewat email), stamp berhasil, riwayat tetap tampil. Catatan: rekap tetap mengelompokkan per nama (tidak diubah) | |
| E4 | Set Aktif STAF-B = FALSE | Web App langsung menolak | |

Kembalikan data Master_Data setelah E1–E4.

## G. Verifikasi perbaikan bug (round 1)

Untuk G2–G4, buka Web App sebagai STAF-A, lalu buka DevTools → Console. Pilih konteks iframe
`userCodeAppPanel` di dropdown konteks Console, lalu jalankan potongan kode di kolom Langkah.

| ID | Langkah | Hasil yang diharapkan | ✓ |
|---|---|---|---|
| G1 | Biarkan satu baris STAF-A berisi jam masuk tanpa jam pulang, **2 hari lalu**. Jalankan `appendHariIni` | Baris itu ikut terkunci (sebelumnya dibiarkan terbuka selamanya) | |
| G2 | `google.script.run.withFailureHandler(e=>console.log(e.message)).submitAbsensi({rowIdx:<baris 2 hari lalu>, sheetName:'<sheet>', type:'stamp', action:'pulang', time:'17:00'})` | Gagal: "Hanya baris hari ini atau kemarin…" | |
| G3 | Sama seperti G2 tapi baris hari ini dan `time:'=1+1'` | Gagal: "Format jam tidak valid" | |
| G4 | `google.script.run.withFailureHandler(e=>console.log(e.message))._doSubmitAbsensi_('emailstafB', {})` | Gagal: fungsi tidak ditemukan (private) | |
| G5 | Tidak Hadir dengan keterangan `=1+1` | Kolom R menampilkan teks `=1+1`, bukan angka 2 | |
| G6 | Data → Protected ranges: proteksi "Sistem — A:D" dan "Sistem — L:Q" | Mulai dari **baris 4**, bukan dari baris hari ini | |
| G7 | Rekap Per Bulan untuk sheet yang sama dengan kode lama vs baru | **Angka identik** | |

## H. Verifikasi perbaikan bug (round 2)

| ID | Langkah | Hasil yang diharapkan | ✓ |
|---|---|---|---|
| H1 | ADMIN yang **bukan** owner file menjalankan **⚙️ Admin → ⏰ Setup Trigger** | Ditolak: "Trigger hanya boleh dipasang oleh owner file". Tidak ada trigger yang dihapus/dibuat | |
| H2 | Owner menjalankan **🔑 Owner → 🔧 Setup Trigger**, lalu `laporanTrigger` dari editor | 7 trigger (termasuk `rawatServer`), tanpa "TERDAFTAR GANDA" | |
| H3 | ADMIN non-owner menjalankan `laporanTrigger` | Muncul peringatan "Anda bukan owner file… trigger milik owner tidak terlihat dari sini" | |
| H4 | Sementara hapus email owner dari `ADMIN_EMAILS` di `Config.js`, push ke project testing, lalu owner menjalankan `appendHariIni` dari editor | Berjalan normal (dulu: "Akses ditolak"). Kembalikan `Config.js` dan push lagi | |
| H5 | Dua staf dengan **nama sama** (ubah nama STAF-A di Master_Data **dan** di baris hari ini menjadi nama STAF-B). STAF-B buka Web App | STAF-B melihat baris miliknya sendiri, bukan baris STAF-A. Riwayat hanya berisi riwayat STAF-B. Kembalikan nama setelahnya | |
| H6 | Rename sementara sheet `Master_Data`, buka Web App sebagai STAF-A | Pesan "Tidak bisa membuka data absensi dengan akun …", **tanpa** ID spreadsheet. Kembalikan nama sheet | |

Urutan segel sheet bulan lalu (segel dipasang dulu, proteksi lama dibuang sesudahnya) hanya diuji di golden-master, karena di spreadsheet asli baru terjadi saat pergantian bulan.

## I. Verifikasi perbaikan bug (round 3)

| ID | Langkah | Hasil yang diharapkan | ✓ |
|---|---|---|---|
| I1 | Hari Minggu: jalankan `cekBelumIsiMasuk` (atau biarkan trigger jalan) | Tidak ada email. Log: "hari Minggu — email tidak dikirim". Hari Senin–Sabtu tetap terkirim | |
| I2 | Shift malam: isi jam masuk STAF-A kemarin `22:00`, pulang kosong. Buka Web App sebelum 18:00 hari ini | Banner "🌙 shift kemarin". Stamp pulang `06:30` berhasil, jam efektif 8:30 | |
| I3 | Lupa clock-out: isi jam masuk STAF-A kemarin `08:00`, pulang kosong. Buka Web App pagi ini (lewat 20 jam dari 08:00 kemarin) | Web App membuka baris hari ini + banner "Jam pulang … belum diisi". Stamp masuk hari ini normal | |
| I4 | Baris hari ini masuk `08:00`, coba stamp pulang `07:00` | Ditolak: "Durasi kerja menjadi 23:00 jam … melebihi batas 20 jam" | |
| I5 | *(Tidak berlaku lagi sejak putaran 6: file Settings tidak dibaca. Lihat L1–L2)* | – | |
| I6 | Setelah trigger 06:00 milik owner jalan, owner menjalankan `laporanTrigger` | `rawatServer` sudah terpasang otomatis walau Setup Trigger tidak dijalankan ulang | |

## J. Verifikasi perbaikan telat & plan (round 4)

Aturan: jam masuk lebih dari **30 menit** (`BATAS_TELAT_MENIT` di `Config.js`) setelah jam mulai plan wajib punya alasan telat, dan plan terkunci untuk staf setelah jam masuk terisi. Plan tetap fleksibel dan boleh diisi kapan saja sebelum clock-in.

| ID | Langkah | Hasil yang diharapkan | ✓ |
|---|---|---|---|
| J1 | STAF-A (belum clock-in) simpan plan `08:02 - 17:02`, stamp masuk `08:32`, lalu coba simpan plan `08:00 - 17:00` | Setelah clock-in, kotak plan nonaktif dengan catatan "🔒 Plan terkunci…". Kasus asli yang dilaporkan sudah tidak bisa terjadi | |
| J2 | Sama seperti J1, tapi lewat DevTools: `google.script.run.withFailureHandler(e=>console.log(e.message)).submitAbsensi({rowIdx:<baris>, sheetName:'<sheet>', type:'plan', plan:'08:00 - 17:00'})` | Gagal: "Plan tidak bisa diubah setelah jam masuk tercatat" | |
| J3 | STAF-B plan `08:00 - 17:00`, stamp masuk `08:29` | Diterima, kolom alasan tidak muncul (tidak telat) | |
| J4 | STAF-B plan `08:00 - 17:00`, stamp masuk `08:32` | Kolom alasan telat muncul dan wajib diisi. Setelah diisi, tersimpan di kolom U | |
| J5 | Seperti J4, tapi lewat DevTools tanpa `keterangan` (`type:'stamp', action:'masuk', time:'08:32'`) | Gagal: "Jam masuk 08:32 telat 32 menit dari plan 08:00 (batas 30 menit). Alasan telat wajib diisi." | |
| J6 | STAF-A hapus jam masuk (🗑️), ganti plan ke `08:00 - 17:00`, stamp masuk `08:32` lagi | Kolom alasan telat muncul dan wajib diisi | |
| J7 | Edit langsung di sheet: STAF-A yang sudah clock-in mengubah kolom PLAN di barisnya | Dibatalkan, plan kembali ke nilai lama, muncul alert "Plan tidak bisa diubah setelah jam masuk diisi" | |
| J8 | Edit langsung di sheet: STAF-B (plan `08:00 - 17:00`, alasan telat kosong) mengetik jam masuk `08:36` | Dibatalkan, jam masuk kosong lagi, alert minta isi CATATAN TELAT dulu. Setelah kolom U diisi, ketik ulang `08:36` → diterima | |
| J9 | Edit langsung di sheet: STAF-B menghapus isi kolom CATATAN TELAT pada baris J8 | Dibatalkan, alasan kembali, alert "Alasan telat tidak boleh dikosongkan" | |
| J10 | ADMIN mengubah plan baris STAF-A yang sudah clock-in | Berhasil | |
| J11 | Owner jalankan `rawatServer`, lalu buka `_AuditLog` | Ada baris Kolom `Plan` untuk setiap perubahan plan (Sumber `webapp` dan `sheet`), termasuk dari J1 dan J10 | |

## K. Verifikasi alasan pulang awal (round 5)

Aturan: jam pulang yang lebih awal dari jam selesai plan wajib punya alasan pulang awal (kolom V). Dihitung dari lama kerja sejak jam mulai plan, jadi shift malam dan lembur lewat tengah malam terbaca benar.

| ID | Langkah | Hasil yang diharapkan | ✓ |
|---|---|---|---|
| K1 | STAF-A (plan `08:00 - 17:00`, sudah clock-in) stamp pulang `16:00` | Kolom alasan pulang awal muncul dan wajib diisi. Setelah diisi, tersimpan di kolom V | |
| K2 | Seperti K1 lewat DevTools tanpa `keterangan` (`type:'stamp', action:'pulang', time:'16:00'`) | Gagal: "Jam pulang 16:00 lebih awal 60 menit dari plan 17:00. Alasan pulang awal wajib diisi." | |
| K3 | STAF-A stamp pulang `17:00` atau `18:30` | Diterima, kolom alasan tidak muncul | |
| K4 | STAF-A (plan `08:00 - 17:00`) ketik jam pulang `00:30` (lembur lewat tengah malam) | Kolom alasan **tidak** muncul (dulu muncul). Stamp diterima | |
| K5 | Shift malam: STAF-B plan `22:00 - 06:00`, masuk `22:00`. Esok paginya stamp pulang `05:00` | Kolom alasan pulang awal muncul dan wajib diisi. Pulang `06:30` diterima tanpa alasan | |
| K6 | Edit langsung di sheet: STAF-B (plan `08:00 - 17:00`, alasan pulang awal kosong) ketik jam pulang `16:00` | Dibatalkan, jam pulang kosong lagi, alert minta isi CATATAN PULANG AWAL dulu. Setelah kolom V diisi, ketik ulang `16:00` → diterima | |
| K7 | Edit langsung di sheet: STAF-B menghapus isi kolom CATATAN PULANG AWAL pada baris K6 | Dibatalkan, alasan kembali, alert "Alasan pulang awal tidak boleh dikosongkan" | |
| K8 | ADMIN mengetik jam pulang lebih awal di baris staf mana pun tanpa alasan | Berhasil | |

## F. Setelah semua lolos

1. Jalankan ulang golden-master (langkah 0).
2. Baru jalankan `./deploy.sh`.
3. Cek ringkasan di akhir output: semua divisi `push + deploy live` berhasil. Kalau ada yang "push OK tapi deploy GAGAL", Web App dan trigger divisi itu menjalankan versi kode yang berbeda, jadi ulangi untuk divisi itu.

## L. Verifikasi pelepasan file Settings (round 6)

Sejak 14 Des 2026 daftar admin dan batas kunci hanya diatur di `Config.js` (`ADMIN_EMAILS`, `SELISIH_MENIT_LOCK`). File Google Sheets "Staff - Settings" tidak dibaca lagi oleh kode ini, tetapi **jangan dihapus** sebelum semua divisi produksi memakai putaran 6.

| ID | Langkah | Hasil yang diharapkan | ✓ |
|---|---|---|---|
| L1 | STAF-A stamp pulang, lalu reload Web App 31 menit setelah jam pulang | Belum terkunci | |
| L2 | Reload lagi 120 menit setelah jam pulang | Terkunci, di Web App dan saat edit langsung di sheet | |
| L3 | Muat ulang spreadsheet testing sebagai ADMIN, lalu sebagai owner | Menu ⚙️ Admin tanpa "Buka Settings"; menu 🔑 Owner tanpa "Inisialisasi Settings" | |
| L4 | `hrd@pt-infashion.com` menjalankan **⚙️ Admin → ➕ Append Hari Ini (manual)** | Berjalan normal | |
| L5 | Akun yang bukan admin dan bukan owner menjalankan menu yang sama | Ditolak: "Akses ditolak — fitur ini hanya untuk admin" | |
| L6 | STAF-A buka Web App, stamp masuk dan pulang, lalu owner menjalankan `rawatServer` | Semua berhasil, perubahan jam masuk ke `_AuditLog` | |
