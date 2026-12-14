# Staff Attendance System

An employee attendance and work-hour tracking system built on **Google Apps Script** and **Google Sheets**. Handles clock-in/out recording, automatic overtime calculation, meal allowances, and monthly payroll summaries.

Employees can log attendance directly via the Google Sheet menu or through a browser-based **Web App**. Rows are automatically locked 120 minutes after the recorded departure time to prevent unauthorized edits.

---

## Features

- **Daily auto-append** — next-day attendance rows for all active staff are created every evening at 22:00 (so night/early-morning shifts already have a row before midnight), with a 06:00 safety-net run that fills anything missed
- **Clock-in/out stamping** — staff record times via menu or Web App; email validation ensures each person can only edit their own row
- **Automatic hour calculations** — effective hours, regular hours, OT Tier 1 & OT Tier 2 computed via spreadsheet formulas
- **Sunday & public holiday support** — DOUBLE, SWAP, and HALF DAY SUNDAY modes
- **Meal allowances** — automatically determined based on overtime hours and day type
- **Payroll recap** — per-staff summary using SUMIFS formulas linked directly to the source data sheet
- **Auto-lock** — rows lock 120 minutes after departure, enforced immediately by the Web App and the sheet's edit trigger
- **Missing clock-in email** — emails the division and HR each morning (08:30, except Sunday) listing staff who have not clocked in
- **Per-row protection** — NOTE and SUNDAY/RED DAY columns are admin-only

---

## Architecture

```
absent-staff/
├── Config.js          # Global config (sheet names, column indices, default settings)
├── Utils.js           # Helpers: time parsing, date math, admin email detection
├── Triggers.js        # onEdit(), onOpen(), setupTrigger(), setupAwal()
├── Setup.js           # Sheet creation, protections, dropdown validation
├── Append.js          # appendHariIni(), full-month generation, row grouping
├── Stamp.js           # Staff actions: navigate to row, record times, view personal recap
├── Lock.js            # Row-lock rule, past-day row locking
├── CekMasuk.js        # Morning email: staff who have not clocked in
├── Diagnostik.js      # Trigger and protection diagnostics
├── Rekap.js           # Payroll recap: hitungRekap(), generateTemplateRekap(), buatSheetRentang()
├── WebApp.html        # Web App UI (mobile-first HTML + CSS + JS)
├── WebAppServer.js    # doGet(), getDataHariIni(), submitAbsensi()
├── appsscript.json    # Manifest: timezone, OAuth scopes, Web App execution config
├── .clasp.json        # clasp config (target script ID)
└── deploy.sh          # Push codebase to multiple spreadsheets at once
```

### Data Flow

```
22:00 → appendBesok()        → next-day row per staff → formulas L–O → per-email protection
06:00 → appendHariIni()      → safety-net for today's rows (skips if already created)
Staff → onEdit / Web App     → email validation  → write time   → formula auto-recalculates
08:30 → cekBelumIsiMasuk()   → scan today's rows → email division + HR if clock-in missing
00:05 → geserProteksiHarian()→ move per-staff protection to the new day's rows
2-hourly → rawatServer()     → move queued Web App audit entries to _AuditLog
Admin  → generateTemplateRekap() → SUMIFS to source sheet → payroll summary
```

---

## Column Structure

| Column | Content | Access |
|--------|---------|--------|
| A | Date | Auto (locked) |
| B | Name | Auto (locked) |
| C | Email | Auto (locked) |
| D | Division | Auto (locked) |
| E | Status (Present / Sick / Leave / Absent) | Staff |
| F | Clock-in time | Staff |
| G | Break out 1 | Staff |
| H | Break in 1 | Staff |
| I | Break out 2 | Staff |
| J | Break in 2 | Staff |
| K | Clock-out time | Staff |
| L | Effective hours | Formula (locked) |
| M | Regular hours | Formula (locked) |
| N | OT Tier 1 | Formula (locked) |
| O | OT Tier 2 | Formula (locked) |
| P | Note | Admin only |
| Q | Day type (SUNDAY / RED DAY) | Admin only |
| R | Shift | Staff |
| S | Device | Staff |
| T | Absence reason | Staff |
| U | Late arrival reason | Staff |
| V | Early departure reason | Staff |

---

## Roles & Permissions

| Role | Capabilities |
|------|-------------|
| **Staff** | Edit own row (columns E–V), stamp via menu or Web App |
| **Admin / HR** | Edit all rows, access columns P & Q, run all menu functions |
| **Owner** | One-time initial setup, trigger registration, full access |

Access control is enforced in `onEdit()` — the active user's email is compared against column C of the edited row. Emails listed in `ADMIN_EMAILS` bypass this restriction.

---

## Configuration

All settings live in `Config.js`; changes require a redeploy via `clasp`. The external Settings spreadsheet is no longer read.

| Constant | Description |
|----------|-------------|
| `NAMA_INSTANSI` | Institution / company name |
| `SHEET_MASTER` | Name of the Master_Data sheet |
| `DIVISI` | Division name; `deploy.sh` sets it per target |
| `TIMEZONE` | Timezone, default `Asia/Makassar` |
| `DAYS_HOUR` | Regular working hours per workday |
| `ADMIN_EMAILS` | Admin emails. After changing it, deploy and run `perbaruiEditorAdmin()` in each spreadsheet |
| `SELISIH_MENIT_LOCK` | Minutes after departure before the row locks (120) |
| `BATAS_TELAT_MENIT` | Minutes after the planned start before a late reason is required (30) |
| `JAM_CEK_MASUK`, `MENIT_CEK_MASUK` | Time of the missing clock-in email (08:30) |
| `EMAIL_HR`, `EMAIL_DIVISI` | Recipients of that email |

---

## Initial Setup

### Prerequisites

- A Google account with access to Google Sheets
- [clasp](https://github.com/google/clasp) installed: `npm install -g @google/clasp`
- Logged in to clasp: `clasp login`

### Installation Steps

1. **Create a new spreadsheet** in Google Sheets for each division.

2. **Open Apps Script** — Extensions → Apps Script inside that spreadsheet.

3. **Push the code** to the target spreadsheet:
   ```bash
   # Edit deploy.sh — set TARGETS to each division's script ID
   bash deploy.sh
   ```

4. **Run initial setup** — in the spreadsheet, open the menu:
   ```
   🔑 Owner → Setup Awal
   ```
   This will:
   - Create the Master_Data sheet and the current month's sheet
   - Register all time-based triggers
   - Apply admin-only column protections

5. **Populate Master_Data** — add active staff (name, email, division).

6. **Share the spreadsheet** with each staff member as Editor, using the same email as in Master_Data. The Web App runs as the staff member, so it fails without this.

7. **Share the Web App URL** (optional) — Deploy → New deployment → Web App → Anyone with Google Account.

### Deploying to Multiple Divisions

Edit the `TARGETS` array in `deploy.sh`:

```bash
TARGETS=(
  "DIVISION NAME:scriptId:deploymentId"
)
```

Then run:

```bash
bash deploy.sh
```

The script swaps `.clasp.json` and `DIVISI`, pushes the codebase to each target, and updates its live deployment. **It changes production immediately.** For testing, use `clasp push` instead: the committed `.clasp.json` points to the test project. See `TEST_PLAN.md`.

---

## Automated Triggers

| Trigger | Schedule | Function |
|---------|----------|----------|
| Next-day append | Every day at 22:00 | `appendBesok()` |
| Daily append (safety net) | Every day at 06:00 | `appendHariIni()` |
| Monthly sheet | 1st of month at 05:00 | `buatSheetBulanBaru()` |
| Missing clock-in email | Every day at 08:30 (skips Sunday) | `cekBelumIsiMasuk()` |
| Protection shift | Every day at 00:05 | `geserProteksiHarian()` |
| Audit queue | Every 2 hours | `rawatServer()` |
| Edit guard | On edit | `onEditInstalled()` |

---

## Payroll Recap

Four recap methods are available via the **Admin → Rekap** menu:

| Function | Description |
|----------|-------------|
| `hitungRekap()` | On-demand calculation from source data |
| `buatSheetRekap()` | Static aggregation written to a Rekap sheet |
| `generateTemplateRekap()` | Dynamic SUMIFS formulas — auto-updates when source data changes |
| `buatSheetRentang()` | Extracts data for a specific date range via QUERY formula |

---

## Tech Stack

- **Google Apps Script** — backend logic (JavaScript)
- **Google Sheets** — primary data store
- **HTML / CSS / JS** — Web App UI (embedded in `.html`)
- **clasp** — Apps Script deployment CLI
