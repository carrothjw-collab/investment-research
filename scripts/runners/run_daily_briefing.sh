#!/bin/zsh
set -euo pipefail

export PATH="/Users/jeongwoo/.local/bin:/opt/homebrew/bin:/usr/local/bin:/usr/bin:/bin:/usr/sbin:/sbin"
export LANG="ko_KR.UTF-8"
export LC_ALL="ko_KR.UTF-8"

WORKDIR="$(cd "$(dirname "$0")/../.." && pwd)"
LOGDIR="${WORKDIR}/scripts/logs"
DOW="$(date +%u)"  # 1=Mon ... 6=Sat, 7=Sun
PROMPT_FILE="${WORKDIR}/scripts/prompts/daily_briefing_prompt.txt"
TODAY="$(date +%Y%m%d)"
LOG_FILE="${LOGDIR}/daily_briefing_${TODAY}.log"
LOCKDIR="/tmp/com.jeongwoo.daily-sector-briefing.lock"
AGY_BIN="/Users/jeongwoo/.local/bin/agy"

mkdir -p "${LOGDIR}"
cd "${WORKDIR}"
source "${WORKDIR}/scripts/runners/lib_common.sh"

# 일요일(7)은 05:10 데일리 브리핑을 생략하고 09:00 주간 IC 복기·지식 증류 통합본에 집중 (수동 강제 FORCE_RUN=1)
if [[ "${FORCE_RUN:-0}" != "1" && "${DOW}" -eq 7 ]]; then
  echo "[$(date '+%Y-%m-%d %H:%M:%S')] [SKIP] Sunday 05:10 briefing skipped (consolidated into 09:00 weekly IC review)." >> "${LOG_FILE}"
  clear_pending "daily_briefing"
  mark_done "daily_briefing_${TODAY}"
  exit 0
fi

# 토요일(6)은 미국 금요일 마감 기준 1분 초압축 Lite 브리핑 모드 사용
MODE_LABEL="Daily 5-Sector Briefing"
if [[ "${DOW}" -eq 6 ]]; then
  PROMPT_FILE="${WORKDIR}/scripts/prompts/daily_briefing_saturday_lite_prompt.txt"
  MODE_LABEL="Saturday 1-Min Global Lite Briefing"
fi

# 중복 실행 방지 락
if ! mkdir "${LOCKDIR}" 2>/dev/null; then
  echo "[$(date '+%Y-%m-%d %H:%M:%S')] [SKIP] Daily briefing already running." >> "${LOG_FILE}"
  exit 0
fi
trap 'rmdir "${LOCKDIR}" 2>/dev/null || true' EXIT

# 이미 오늘 완료된 경우 중복 실행 방지 (수동 강제 시 FORCE_RUN=1)
if [[ "${FORCE_RUN:-0}" != "1" && -f "${STATE_DIR}/daily_briefing_${TODAY}.done" ]]; then
  echo "[$(date '+%Y-%m-%d %H:%M:%S')] [SKIP] Daily briefing (${TODAY}) already completed." >> "${LOG_FILE}"
  exit 0
fi

# 네트워크 연결 확인 (오프라인이면 pending 기록 후 재연결 시 즉시 실행)
if ! check_network; then
  mark_pending "daily_briefing" "offline"
  echo "[$(date '+%Y-%m-%d %H:%M:%S')] [OFFLINE] Network unavailable. Marked pending for immediate retry upon reconnect." >> "${LOG_FILE}"
  exit 0
fi

{
  echo "[STEP 0-A0] Syncing Google Sheet portfolio SSOT -> universe_registry.json..."
  python3 "${WORKDIR}/scripts/data/sync_google_sheet.py" && python3 "${WORKDIR}/scripts/data/build_universe_registry.py" || echo "[WARN] google sheet sync failed (continuing briefing)"
  echo "[STEP 0-A1] Running cross-sector quant snapshot + flow collector..."
  python3 "${WORKDIR}/scripts/data/fetch_quant_snapshot.py" || echo "[WARN] quant snapshot failed (continuing briefing)"
  echo "[STEP 0-A2] Running InvestBot OpenDART filings scanner (Telegram ON)..."
  python3 "${WORKDIR}/scripts/data/fetch_dart_filings.py" --days 4 --notify-telegram || echo "[WARN] dart filings scan failed (continuing briefing)"
  echo "[STEP 0-B] Scanning 인뎁스리포트/inbox/ via Hydrogen PDF extractor..."
  python3 "${WORKDIR}/scripts/indepth/extract_indepth_pdf.py" --scan-inbox || echo "[WARN] Hydrogen inbox scan failed (continuing briefing)"
  log_active_agy_account
} >> "${LOG_FILE}" 2>&1

{
  echo "============================================================"
  echo "[START] $(date '+%Y-%m-%d %H:%M:%S %Z') - ${MODE_LABEL}"
  echo "============================================================"
} >> "${LOG_FILE}"

PROMPT_CONTENT="$(cat "${PROMPT_FILE}")"
RUN_OUT_FILE="$(mktemp /tmp/daily_briefing_out.XXXXXX)"
trap 'rm -f "${RUN_OUT_FILE}" 2>/dev/null || true; rmdir "${LOCKDIR}" 2>/dev/null || true' EXIT

EXIT_CODE=0
"${AGY_BIN}" \
  --mode auto \
  --model gemini-helium-high \
  --effort high \
  --print-timeout 1800s \
  --dangerously-skip-permissions \
  --print "${PROMPT_CONTENT}" > "${RUN_OUT_FILE}" 2>&1 || EXIT_CODE=$?

cat "${RUN_OUT_FILE}" >> "${LOG_FILE}"

NOTION_UPLOAD_OK=1
if grep -qE "Notion 업로드 보류|Notion MCP 미연결|No MCP servers configured|You are not logged into Antigravity" "${RUN_OUT_FILE}" 2>/dev/null; then
  NOTION_UPLOAD_OK=0
fi

if [[ ${EXIT_CODE} -eq 0 ]]; then
  if [[ ! -f "${STATE_DIR}/daily_print_${TODAY}.done" ]]; then
    if python3 "${WORKDIR}/scripts/media/print_daily_briefing.py" --date "${TODAY}" >> "${LOG_FILE}" 2>&1; then
      mark_done "daily_print_${TODAY}"
    else
      echo "[WARN] Daily briefing print failed (check printer/Chrome status)." >> "${LOG_FILE}"
    fi
  fi
fi

if [[ ${EXIT_CODE} -eq 0 && ${NOTION_UPLOAD_OK} -eq 1 ]]; then
  clear_pending "daily_briefing"
  mark_done "daily_briefing_${TODAY}"
  python3 "${WORKDIR}/scripts/indepth/sync_indepth_to_oracle.py" >> "${LOG_FILE}" 2>&1 || true
elif [[ ${EXIT_CODE} -eq 0 ]]; then
  mark_pending "daily_briefing" "notion_mcp_unavailable"
  echo "[WARN] Local briefing finished but Notion upload was deferred; kept pending instead of marking done." >> "${LOG_FILE}"
else
  mark_pending "daily_briefing" "exit_${EXIT_CODE}"
fi

{
  echo "============================================================"
  echo "[END] $(date '+%Y-%m-%d %H:%M:%S %Z') - Exit Code: ${EXIT_CODE}"
  echo "============================================================"
} >> "${LOG_FILE}"

exit ${EXIT_CODE}
