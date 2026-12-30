#!/bin/zsh
set -euo pipefail

export PATH="/Users/jeongwoo/.local/bin:/opt/homebrew/bin:/usr/local/bin:/usr/bin:/bin:/usr/sbin:/sbin"
export LANG="ko_KR.UTF-8"
export LC_ALL="ko_KR.UTF-8"

WORKDIR="$(cd "$(dirname "$0")/../.." && pwd)"
LOGDIR="${WORKDIR}/scripts/logs"
PROMPT_FILE="${WORKDIR}/scripts/prompts/indepth_auto_prompt.txt"
TODAY="$(date +%Y%m%d)"
LOG_FILE="${LOGDIR}/wisereport_indepth_${TODAY}.log"
LOCKDIR="/tmp/com.jeongwoo.wisereport-indepth.lock"
AGY_BIN="/Users/jeongwoo/.local/bin/agy"

mkdir -p "${LOGDIR}"
cd "${WORKDIR}"
source "${WORKDIR}/scripts/runners/lib_common.sh"

# 중복 실행 방지 락 (이전 인뎁스 분석이 진행 중이면 스킵)
if ! mkdir "${LOCKDIR}" 2>/dev/null; then
  echo "[$(date '+%Y-%m-%d %H:%M:%S')] [SKIP] Previous WiseReport in-depth run still active." >> "${LOG_FILE}"
  exit 0
fi
trap 'rmdir "${LOCKDIR}" 2>/dev/null || true' EXIT

# 1단계: 초경량 Python 감지기 (신규 산업 인뎁스 없으면 2초 내 종료 · LLM 비용 0)
DETECT_OUT="$(python3 "${WORKDIR}/scripts/indepth/detect_wisereport_indepth.py" 2>&1)" || {
  echo "[$(date '+%Y-%m-%d %H:%M:%S')] [ERROR] detect_wisereport_indepth.py failed: ${DETECT_OUT}" >> "${LOG_FILE}"
  exit 1
}

COUNT="$(echo "${DETECT_OUT}" | grep -Eo 'NEW_INDEPTH_COUNT=[0-9]+' | tail -n 1 | cut -d= -f2 || echo 0)"
INBOX_PDFS=("${WORKDIR}/리서치/인뎁스리포트/inbox"/*.pdf(N))
HAS_PENDING=0
[[ -f "${STATE_DIR}/wisereport_indepth.pending" ]] && HAS_PENDING=1

if [[ ( -z "${COUNT}" || "${COUNT}" -eq 0 ) && ${#INBOX_PDFS[@]} -eq 0 && ${HAS_PENDING} -eq 0 ]]; then
  echo "[$(date '+%Y-%m-%d %H:%M:%S')] [IDLE] No new WiseReport industry in-depth PDF." >> "${LOG_FILE}"
  exit 0
fi

# 네트워크 연결 확인 (오프라인이면 pending 기록 후 재연결 시 즉시 실행)
if ! check_network; then
  mark_pending "wisereport_indepth" "offline"
  echo "[$(date '+%Y-%m-%d %H:%M:%S')] [OFFLINE] Network unavailable (new=${COUNT}, inbox=${#INBOX_PDFS[@]}). Marked pending for reconnect." >> "${LOG_FILE}"
  exit 0
fi

{
  echo "============================================================"
  echo "[START] $(date '+%Y-%m-%d %H:%M:%S %Z') - WiseReport In-Depth Auto Pipeline (count=${COUNT}, inbox=${#INBOX_PDFS[@]})"
  echo "${DETECT_OUT}"
  echo "[STEP 1] Running Hydrogen PDF extractor..."
  python3 "${WORKDIR}/scripts/indepth/extract_indepth_pdf.py" --scan-inbox
  log_active_agy_account
  echo "[STEP 2] Running Hydrogen -> Neon -> Notion/InvestBot agent..."
} >> "${LOG_FILE}" 2>&1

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
  clear_pending "wisereport_indepth"
  python3 "${WORKDIR}/scripts/indepth/sync_indepth_to_oracle.py" >> "${LOG_FILE}" 2>&1 || true
else
  mark_pending "wisereport_indepth" "exit_${EXIT_CODE}"
fi

{
  echo "============================================================"
  echo "[END] $(date '+%Y-%m-%d %H:%M:%S %Z') - Exit Code: ${EXIT_CODE}"
  echo "============================================================"
} >> "${LOG_FILE}"

exit ${EXIT_CODE}
