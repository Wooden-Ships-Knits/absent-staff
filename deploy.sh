#!/bin/bash
# ═══════════════════════════════════════════════════════════════════════
# deploy.sh — Push codebase ke semua spreadsheet divisi sekaligus,
#             lalu update deployment live-nya (bikin versi baru) supaya
#             perubahan HTML/JS langsung kelihatan di Web App.
#
# Cara pakai:
#   chmod +x deploy.sh    (sekali saja)
#   ./deploy.sh
#
# Cara dapat scriptId:
#   Buka spreadsheet divisi → Extensions → Apps Script
#   → Project Settings (⚙️) → IDs → Script ID
#
# Cara dapat deploymentId (punya deployment yang jadi URL live):
#   clasp deployments   (jalankan setelah scriptId di .clasp.json diisi
#   scriptId divisi tsb) → ambil ID yang BUKAN "@HEAD"
# ═══════════════════════════════════════════════════════════════════════

set -euo pipefail

# ── Daftar divisi: "NAMA:scriptId:deploymentId" ─────────────────────────
# Tambah baris baru untuk setiap divisi baru
TARGETS=(
  "IF - STAFF - HR:13rbBtFNyiQSHUYtRY19jnH5EZcJ3iOclyvSJ-7Is6KFNLX0VOsADa3S2:AKfycbxGz01vdHiyUsBkPB6xMfK1D6exlIemj1OvNjYk4yv2ac24J6k6iAfP-JArCgvm05iy"
  "IF - STAFF - WEB:1w_k-vX_Rlx9pN6VfIIVe5Ua553HLjyFjolovs1oRwA4M1AwGqYt9lLDQ:AKfycbxaBMQlIlOAfzLpeKha6inTdJDMiCi453U0RMhyYMgDsRR13zgQ0Nh-RFmHzOBce060"
  "IF - STAFF - PPIC:1a9kCvIAlKNxd5SV4HEbMVGAQFwPM0rYXzHL64zdS8O_YolOgLvEl5ACo:AKfycbzQzERve1-lPLnIsSPpa0zfQolRq7NdgETza_dT9TwBC2ZtajfrO6hqobBOHVM18in1Rw"
  "IF - STAFF - R&D:1P5uhQ612M-XV9LBogZe9ohpzf1eiz-_2g-KVinRirBDPNi3ash6-ZA5p:AKfycbxIacCQGEfpszVTvPk7OPJ2urG6EdOhk8L5y_fvkhaZFV_7zOWAha5k9ckQ0RuXEdEJ"
  "IF - STAMPER:1bFfYmBvZSazWKQQrQt12Mtmcu2UCtJigImm0ADh60fehfrBd_KkET5kW:AKfycbwtfT_Y25oVPRMrbi0QApA_MHeJT7UDpHH0Z9tjxSUdeLbm1LC1a51gpnPxXcLwU2nf"
  "IF - ST5:1s_s45nl_XUVvu-BUs_HHc_XH1Tj2gKPWGFJvFljzD6TvzVZGYnvUWSKr:AKfycbzNko9j4P1x6s9XLpgjuJG5XRxSjV9tB6kc-ox1rWej69-1n0h7D0zYLQowGvCMNmfNiw"
  "IF - SATPAM:10wYmcIGPcdmA-7QE4IRiFE32Iagw4Dq1Q0Bg9XxJQR3kyr6JrUnj63_e:AKfycbwpeFo0QeQ7D1rkF6ix7Zex1k0c9RXQdAVg_HLW4X4J1195DGDUq2QFRLc-lB_Wc_t6"
  "IF - MECHANIC:1QipA_Nw5OwUUrK23aaiwnzj1Pv_4u-Ga4URJmwtjvyg9q7QRkSOdGVoZ:AKfycbzWVWtrWzX-VpAOBW5qfsD4_quyo8P6X5OLF3gXTG4sMbRSQsXQtczFuAVjfjHWfq5s"
  "IF - CS:16eGjkM4ciAgvpTsvI5JH5XOKddtrShMvyKg4Uvgum-9Bg5lqD7fOHjx3:AKfycbxQegkRBHCd-PA-Oe2ITUZeX5bpmY7qot_tdRpNZqRTB-8M5jTQqvPYRw_Fiae9oBZ6"
  "DEV:1FVp18iBxrTmIjS9MoC_f-DUGPn9odkYLmkkxu8Z9GhEcvOUQN5vb7xjH:AKfycbyzGkjf42HoY39XZpdbbWRQfIEcvbIRsxlFZqdzdwXiRj_l-BhSc9Y7L_YYESyhsSM5Sw"
  "IF - STAFF - AI:1nj-srlwowsyRE-fHKPCNQi3EGrkz8qur7y34cIN16N9eatrJAAGMzClM:AKfycbxAzJn5Yk9Brq0ix2smgebffBsOcUlTiO1DuYfvas9iSWoVwl074_0uyMiIqG58l9znbA"
)

# ── Validasi ─────────────────────────────────────────────────────────────
if ! command -v clasp &> /dev/null; then
  echo "❌ clasp tidak ditemukan. Install dulu: npm install -g @google/clasp"
  exit 1
fi

if [ ! -f ".clasp.json" ]; then
  echo "❌ File .clasp.json tidak ditemukan. Jalankan dari folder project."
  exit 1
fi

# ── Backup & restore otomatis jika script crash ───────────────────────────
CLASP_BACKUP=$(cat .clasp.json)
CONFIG_BACKUP=$(cat Config.js)

restore_all() {
  echo "$CLASP_BACKUP" > .clasp.json
  echo "$CONFIG_BACKUP" > Config.js
}
trap restore_all EXIT

# ── Push ke tiap divisi ───────────────────────────────────────────────────
SUCCESS=0
FAILED=()

echo ""
echo "🚀 Push ke ${#TARGETS[@]} divisi..."
echo "════════════════════════════════════════"

for entry in "${TARGETS[@]}"; do
  NAMA="${entry%%:*}"
  REST="${entry#*:}"
  SCRIPT_ID="${REST%%:*}"
  DEPLOYMENT_ID="${REST#*:}"

  # Peringatan jika scriptId belum diganti
  if [[ "$SCRIPT_ID" == GANTI_* ]]; then
    echo "⚠  [$NAMA] Dilewati — scriptId belum diisi"
    FAILED+=("$NAMA (scriptId kosong)")
    echo ""
    continue
  fi

  echo "→  [$NAMA] scriptId: ${SCRIPT_ID:0:28}…"

  # Tulis .clasp.json sementara dengan scriptId divisi ini
  sed "s|\"scriptId\": *\"[^\"]*\"|\"scriptId\": \"$SCRIPT_ID\"|" \
    <<< "$CLASP_BACKUP" > .clasp.json

  # Tulis Config.js sementara dengan DIVISI hanya untuk divisi ini
  # NOTE: escape karakter spesial sed di replacement: & = whole match,
  # | = delimiter, \ = escape. Tanpa ini, nama divisi seperti "R&D" rusak.
  ESCAPED_NAMA=$(printf '%s' "$NAMA" | sed 's/[\\&|]/\\&/g')
  sed "s|DIVISI *:.*\[.*\]|DIVISI        : ['$ESCAPED_NAMA']|" \
    <<< "$CONFIG_BACKUP" > Config.js

  if clasp push --force 2>&1; then
    # Bikin versi baru & update deployment live supaya perubahan
    # HTML/JS langsung tayang di Web App (clasp push saja tidak cukup).
    if clasp deploy -i "$DEPLOYMENT_ID" -d "Auto-deploy $(date '+%Y-%m-%d %H:%M')" 2>&1; then
      echo "   ✅ [$NAMA] berhasil (push + deploy live)"
      SUCCESS=$((SUCCESS + 1))
    else
      echo "   ❌ [$NAMA] push OK tapi deploy live GAGAL"
      FAILED+=("$NAMA (deploy gagal)")
    fi
  else
    echo "   ❌ [$NAMA] GAGAL"
    FAILED+=("$NAMA")
  fi
  echo ""
done

# ── Ringkasan ─────────────────────────────────────────────────────────────
echo "════════════════════════════════════════"
echo "✅ Berhasil : $SUCCESS divisi"

if [ ${#FAILED[@]} -gt 0 ]; then
  echo "❌ Gagal    : ${FAILED[*]}"
  echo ""
  echo "Cek scriptId di bagian TARGETS dan pastikan clasp sudah login."
  exit 1
fi

echo "🎉 Semua divisi terupdate!"
