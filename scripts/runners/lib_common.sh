#!/bin/zsh
# 공통 유틸리티: 네트워크 연결 확인, 현재 로그인된 agy 계정 확인, Notion MCP 확인, 상태 마커 관리

STATE_DIR="${WORKDIR}/scripts/logs/state"
mkdir -p "${STATE_DIR}"

check_network() {
  # DNS + HTTPS 연결 확인 (오프라인/캡티브 포털 판별)
  curl -fsI --max-time 5 https://www.google.com >/dev/null 2>&1 && return 0
  curl -fsI --max-time 5 https://api.notion.com >/dev/null 2>&1 && return 0
  return 1
}

check_notion_mcp() {
  local out=""
  out="$("${AGY_BIN}" mcp list 2>&1 || true)"
  if echo "${out}" | grep -qi "No MCP servers configured"; then
    return 1
  fi
  echo "${out}" | grep -qi "notion"
}

log_active_agy_account() {
  echo "[AUTH] Checking active agy session & quota..."
  local out=""
  out="$("${AGY_BIN}" usage 2>&1 | tr '\r' '\n' | grep -E 'Quota:|Gemini|Claude|not logged|login|error' | tail -n 6 || true)"
  if [[ -n "${out}" ]]; then
    echo "${out}"
  else
    echo "[AUTH] agy usage returned no summary (will run with current logged-in session)."
  fi
}

mark_pending() {
  local job_name="$1"
  local reason="${2:-unknown}"
  echo "$(date '+%Y-%m-%d %H:%M:%S %Z') | ${reason}" > "${STATE_DIR}/${job_name}.pending"
}

clear_pending() {
  local job_name="$1"
  rm -f "${STATE_DIR}/${job_name}.pending"
}

mark_done() {
  local job_key="$1"
  date '+%Y-%m-%d %H:%M:%S %Z' > "${STATE_DIR}/${job_key}.done"
}
