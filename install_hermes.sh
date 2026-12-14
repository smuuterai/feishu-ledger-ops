#!/usr/bin/env bash
set -euo pipefail

# One-command installer for Hermes Agent Linux server (/opt/data)
SKILL_SRC="$(cd "$(dirname "$0")" && pwd)"
SKILL_DST="${HERMES_SKILL_DST:-/opt/data/skills/productivity/feishu-ledger-ops}"
SCRIPTS_DST="${HERMES_SCRIPTS_DST:-/opt/data/scripts}"
STAMP="$(date +%Y%m%d_%H%M%S)"

echo "=== 1. Installing feishu-ledger-ops skill to ${SKILL_DST} ==="
mkdir -p "$(dirname "$SKILL_DST")"
if [ -d "$SKILL_DST" ]; then
  cp -a "$SKILL_DST" "${SKILL_DST}.bak_${STAMP}"
  echo "  Backed up existing skill to ${SKILL_DST}.bak_${STAMP}"
fi
mkdir -p "$SKILL_DST"
cp -a "${SKILL_SRC}/SKILL.md" "${SKILL_DST}/SKILL.md"
cp -a "${SKILL_SRC}/references" "${SKILL_DST}/"
cp -a "${SKILL_SRC}/scripts" "${SKILL_DST}/"

echo "=== 2. Updating shared Hermes scripts in ${SCRIPTS_DST} ==="
if [ -d "$SCRIPTS_DST" ] && [ -d "${SKILL_SRC}/hermes_shared" ]; then
  for f in public_pickup_sheet.py ledger_views.py; do
    if [ -f "${SKILL_SRC}/hermes_shared/${f}" ]; then
      if [ -f "${SCRIPTS_DST}/${f}" ]; then
        cp -a "${SCRIPTS_DST}/${f}" "${SCRIPTS_DST}/${f}.bak_${STAMP}"
      fi
      cp -a "${SKILL_SRC}/hermes_shared/${f}" "${SCRIPTS_DST}/${f}"
      echo "  Updated ${SCRIPTS_DST}/${f} (backup saved)"
    fi
  done
fi

echo "=== 3. Compiling Python scripts ==="
PY="${HERMES_XLSX_PYTHON:-/opt/data/.venvs/xlsx/bin/python}"
[ -x "$PY" ] || PY="$(command -v python3)"
"$PY" -m py_compile \
  "${SKILL_DST}/scripts/ledger_env.py" \
  "${SKILL_DST}/scripts/book_intake.py" \
  "${SKILL_DST}/scripts/fetch_native_messages.py" \
  "${SKILL_DST}/scripts/find_native_image_by_hash.py" \
  "${SKILL_DST}/scripts/scan_public_privacy.py" \
  "${SKILL_DST}/scripts/verify_text_noncard_sale.py"
if [ -f "${SCRIPTS_DST}/public_pickup_sheet.py" ]; then
  "$PY" -m py_compile "${SCRIPTS_DST}/public_pickup_sheet.py" "${SCRIPTS_DST}/ledger_views.py"
fi
echo "INSTALL_COMPLETE"
