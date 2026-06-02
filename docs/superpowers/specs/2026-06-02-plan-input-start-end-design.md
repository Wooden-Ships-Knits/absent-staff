# Plan Input: Dropdown → 2 Input Waktu (Start & End)

Tanggal: 2026-06-02

## Tujuan
Mengganti cara input "Plan Jam Kerja Hari Ini" dari dropdown (pilih dari daftar `CONFIG.PLAN_JAM`) menjadi dua input waktu terpisah — **Start** dan **End** — mengikuti pola input jam in/out yang sudah ada.

## Keputusan
- **Format simpan:** tetap satu sel string `"HH:MM - HH:MM"` di kolom S (`COL_PLAN`). Tidak ada perubahan struktur sheet.
- **Validasi:** start & end wajib diisi, keduanya format `HH:MM` (24 jam). Tidak ada syarat start < end → shift lewat tengah malam (mis. `22:00 - 06:00`) diperbolehkan.
- **Preset lama:** validasi daftar `PLAN_JAM` di backend dihapus; dropdown validation di sel sheet dihapus. Input full bebas. `CONFIG.PLAN_JAM` dibiarkan di Config (harmless, perubahan minimal).

## Perubahan

### Frontend — WebApp.html
- **HTML plan-card (≈ baris 448-455):** ganti `<select id="sel-plan">` dengan dua `<input type="time">`: `inp-plan-start` & `inp-plan-end`, beri label "Start" dan "End".
- **`renderPlanCard(d)` (≈ baris 601-615):** tidak lagi membangun option list. Pecah `d.plan` (mis. `"08:00 - 17:00"`) dengan split `" - "`, isikan ke kedua input bila ada. Card tampil bila `!d.locked`.
- **`submitPlan()` (≈ baris 906-927):** baca kedua input, validasi keduanya terisi & format `HH:MM`, gabung jadi `"HH:MM - HH:MM"`, kirim sebagai `payload.plan`.

### Backend — WebAppServer.js
- **Handler `type === 'plan'` (≈ baris 348-352):** hapus pengecekan `allowed.includes(payload.plan)`. Ganti dengan validasi regex format `"HH:MM - HH:MM"`, lalu simpan ke `COL_PLAN`.
- **`planOptions` di payload (baris 121):** hapus karena tidak dipakai frontend lagi.

### Sheet validation — Setup.js
- **Kolom S (≈ baris 211-217):** hapus `requireValueInList(CONFIG.PLAN_JAM)` agar teks bebas tidak memunculkan tanda peringatan di sel. (Untuk `setupValidasi` retroaktif jika ada, lakukan hal serupa.)

## Yang tidak berubah
- Format `"HH:MM - HH:MM"` di kolom S → recap, append, tampilan tetap konsisten.
- Nilai plan tidak diparse untuk perhitungan keterlambatan di mana pun.
