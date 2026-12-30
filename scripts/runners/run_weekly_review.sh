#!/bin/zsh
set -euo pipefail

export PATH="/Users/jeongwoo/.local/bin:/opt/homebrew/bin:/usr/local/bin:/usr/bin:/bin:/usr/sbin:/sbin"
export LANG="ko_KR.UTF-8"
export LC_ALL="ko_KR.UTF-8"

WORKDIR="$(cd "$(dirname "$0")/../.." && pwd)"
LOGDIR="${WORKDIR}/scripts/logs"
PROMPT_FILE="${WORKDIR}/scripts/prompts/weekly_review_prompt.txt"
TODAY="$(date +%Y%m%d)"
YEAR_WEEK="$(date +%G_W%V)"
LOG_FILE="${LOGDIR}/weekly_review_${TODAY}.log"
LOCKDIR="/tmp/com.jeongwoo.weekly-ic-review.lock"
AGY_BIN="/Users/jeongwoo/.local/bin/agy"

mkdir -p "${LOGDIR}"
cd "${WORKDIR}"
source "${WORKDIR}/scripts/runners/lib_common.sh"

# 중복 실행 방지 락
if ! mkdir "${LOCKDIR}" 2>/dev/null; then
  echo "[$(date '+%Y-%m-%d %H:%M:%S')] [SKIP] Weekly IC review already running." >> "${LOG_FILE}"
  exit 0
fi
trap 'rmdir "${LOCKDIR}" 2>/dev/null || true' EXIT

# 이미 이번 주 완료된 경우 중복 실행 방지 (수동 강제 시 FORCE_RUN=1)
if [[ "${FORCE_RUN:-0}" != "1" && -f "${STATE_DIR}/weekly_review_${YEAR_WEEK}.done" ]]; then
  echo "[$(date '+%Y-%m-%d %H:%M:%S')] [SKIP] Weekly review (${YEAR_WEEK}) already completed." >> "${LOG_FILE}"
  exit 0
fi

# 네트워크 연결 확인 (오프라인이면 pending 기록 후 재연결 시 즉시 실행)
if ! check_network; then
  mark_pending "weekly_review" "offline"
  echo "[$(date '+%Y-%m-%d %H:%M:%S')] [OFFLINE] Network unavailable. Marked pending for immediate retry upon reconnect." >> "${LOG_FILE}"
  exit 0
fi

{
  echo "[STEP 0-A0] Syncing Google Sheet portfolio SSOT -> universe_registry.json..."
  python3 "${WORKDIR}/scripts/data/sync_google_sheet.py" && python3 "${WORKDIR}/scripts/data/build_universe_registry.py" || echo "[WARN] google sheet sync failed (continuing weekly review)"
  echo "[STEP 0] Running weekly quant snapshot collector..."
  python3 "${WORKDIR}/scripts/data/fetch_quant_snapshot.py" || echo "[WARN] quant snapshot failed (continuing weekly review)"
  echo "[STEP 0-B] Refreshing latest prices in 5 sector + portfolio Excel workbooks..."
  python3 "${WORKDIR}/scripts/excel/refresh_excel_prices.py" || echo "[WARN] excel price refresh failed (continuing weekly review)"
  log_active_agy_account
} >> "${LOG_FILE}" 2>&1

{
  echo "============================================================"
  echo "[START] $(date '+%Y-%m-%d %H:%M:%S %Z') - Weekly IC Post-Mortem & Red-Team"
  echo "============================================================"
} >> "${LOG_FILE}"

PROMPT_CONTENT="$(cat "${PROMPT_FILE}")"

EXIT_CODE=0
"${AGY_BIN}" \
  --mode auto \
  --model gemini-helium-high \
  --effort high \
  --print-timeout 1800s \
  --dangerously-skip-permissions \
  --print "${PROMPT_CONTENT}" >> "${LOG_FILE}" 2>&1 || EXIT_CODE=$?

if [[ ${EXIT_CODE} -eq 0 ]]; then
  clear_pending "weekly_review"
  mark_done "weekly_review_${YEAR_WEEK}"
else
  mark_pending "weekly_review" "exit_${EXIT_CODE}"
fi

{
  echo "============================================================"
  echo "[END] $(date '+%Y-%m-%d %H:%M:%S %Z') - Exit Code: ${EXIT_CODE}"
  echo "============================================================"
} >> "${LOG_FILE}"

exit ${EXIT_CODE}
