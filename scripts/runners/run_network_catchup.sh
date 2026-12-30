#!/bin/zsh
set -euo pipefail

export PATH="/Users/jeongwoo/.local/bin:/opt/homebrew/bin:/usr/local/bin:/usr/bin:/bin:/usr/sbin:/sbin"
export LANG="ko_KR.UTF-8"
export LC_ALL="ko_KR.UTF-8"

WORKDIR="$(cd "$(dirname "$0")/../.." && pwd)"
LOGDIR="${WORKDIR}/scripts/logs"
TODAY="$(date +%Y%m%d)"
YEAR_WEEK="$(date +%G_W%V)"
HHMM=$((10#$(date +%H%M)))
DOW="$(date +%w)"
LOG_FILE="${LOGDIR}/network_catchup_${TODAY}.log"
LOCKDIR="/tmp/com.jeongwoo.network-catchup.lock"
AGY_BIN="/Users/jeongwoo/.local/bin/agy"

mkdir -p "${LOGDIR}"
cd "${WORKDIR}"
source "${WORKDIR}/scripts/runners/lib_common.sh"

# 중복 실행 방지 락
if ! mkdir "${LOCKDIR}" 2>/dev/null; then
  exit 0
fi
trap 'rmdir "${LOCKDIR}" 2>/dev/null || true' EXIT

# 네트워크 인터페이스 변경 직후 DNS 안정화 대기 후 연결 확인
sleep 2
if ! check_network; then
  exit 0
fi

# 1) 데일리 브리핑 누락/실패 복구 (당일 05:10 이후 미완료 또는 pending 존재 시)
DAILY_LOG="${LOGDIR}/daily_briefing_${TODAY}.log"
if [[ -f "${STATE_DIR}/daily_briefing.pending" ]] || {
  [[ ${HHMM} -ge 510 ]] && [[ ! -f "${STATE_DIR}/daily_briefing_${TODAY}.done" ]] && ! grep -q "Exit Code: 0" "${DAILY_LOG}" 2>/dev/null
}; then
  echo "[$(date '+%Y-%m-%d %H:%M:%S')] [CATCHUP] Triggering run_daily_briefing.sh (online, current agy account)" >> "${LOG_FILE}"
  "${WORKDIR}/scripts/runners/run_daily_briefing.sh" || true
fi

# 2) 주간 IC 복기 누락/실패 복구 (일요일 09:00 이후 미완료 또는 pending 존재 시)
WEEKLY_LOG="${LOGDIR}/weekly_review_${TODAY}.log"
if [[ -f "${STATE_DIR}/weekly_review.pending" ]] || {
  [[ "${DOW}" -eq 0 ]] && [[ ${HHMM} -ge 900 ]] && [[ ! -f "${STATE_DIR}/weekly_review_${YEAR_WEEK}.done" ]] && ! grep -q "Exit Code: 0" "${WEEKLY_LOG}" 2>/dev/null
}; then
  echo "[$(date '+%Y-%m-%d %H:%M:%S')] [CATCHUP] Triggering run_weekly_review.sh (online, current agy account)" >> "${LOG_FILE}"
  "${WORKDIR}/scripts/runners/run_weekly_review.sh" || true
fi

# 3) 와이즈리포트 인뎁스 감시/미처리 재시도
INBOX_PDFS=("${WORKDIR}/리서치/인뎁스리포트/inbox"/*.pdf(N))
NEED_INDEPTH=0
if [[ -f "${STATE_DIR}/wisereport_indepth.pending" ]] || [[ ${#INBOX_PDFS[@]} -gt 0 ]]; then
  NEED_INDEPTH=1
else
  DRY_OUT="$(python3 "${WORKDIR}/scripts/indepth/detect_wisereport_indepth.py" --dry-run 2>/dev/null || true)"
  DRY_CNT="$(echo "${DRY_OUT}" | grep -Eo 'NEW_INDEPTH_COUNT=[0-9]+' | tail -n 1 | cut -d= -f2 || echo 0)"
  if [[ -n "${DRY_CNT}" && "${DRY_CNT}" -gt 0 ]]; then
    NEED_INDEPTH=1
  fi
fi

if [[ ${NEED_INDEPTH} -eq 1 ]]; then
  echo "[$(date '+%Y-%m-%d %H:%M:%S')] [CATCHUP] Triggering watch_wisereport_indepth.sh (online, current agy account)" >> "${LOG_FILE}"
  "${WORKDIR}/scripts/runners/watch_wisereport_indepth.sh" || true
fi
