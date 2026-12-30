#!/usr/bin/env python3
"""
Google Sheet(`(2026) 포트폴리오 이력` · `현재 포트폴리오` 탭) 단일 SSOT 읽기 전용 동기화기.

- 1순위: InvestBot/config/sheets_handler.py 재사용 (InvestBot/.env · google_credentials.json 공유 — 키 복사 금지)
- 2순위(폴백): 네트워크/인증 실패 시 InvestBot/downloads/research_portfolio.json 사용
- 출력: scripts/logs/google_sheet_portfolio_latest.json
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import sys
from pathlib import Path
from typing import Any, Dict
from zoneinfo import ZoneInfo

WORKDIR = Path(__file__).resolve().parents[2]
INVESTBOT_DIR = WORKDIR.parent / "InvestBot"
OUT_PATH = WORKDIR / "scripts" / "logs" / "google_sheet_portfolio_latest.json"
FALLBACK_JSON = INVESTBOT_DIR / "downloads" / "research_portfolio.json"
KST = ZoneInfo("Asia/Seoul")


def _normalize_payload(raw: Dict[str, Any], *, origin: str) -> Dict[str, Any]:
    held_companies = list(raw.get("held_companies") or [])
    weights = dict(raw.get("portfolio_weights") or {})
    if not held_companies and weights:
        held_companies = [k for k, v in weights.items() if k != "현금" and v is not None]
    active_held = [name for name in held_companies if float(weights.get(name, 0.0) or 0.0) > 0.0]
    return {
        "origin": origin,
        "synced_at": dt.datetime.now(KST).isoformat(timespec="seconds"),
        "source": raw.get("source") or {},
        "held_companies": held_companies,
        "active_held_companies": active_held,
        "portfolio_weights": weights,
        "cash_weight": float(raw.get("cash_weight", 0.0) or 0.0),
        "watch_companies": list(raw.get("companies") or []),
        "company_codes": dict(raw.get("company_codes") or {}),
        "company_markets": dict(raw.get("company_markets") or {}),
        "company_tickers": dict(raw.get("company_tickers") or {}),
        "industries": list(raw.get("industries") or []),
        "customs_companies": list(raw.get("customs_companies") or []),
        "custom_keywords": dict(raw.get("custom_keywords") or {}),
        "custom_keywords_list": list(raw.get("custom_keywords_list") or []),
    }


def fetch_sheet_payload() -> Dict[str, Any]:
    if str(INVESTBOT_DIR) not in sys.path:
        sys.path.insert(0, str(INVESTBOT_DIR))
    from config.sheets_handler import get_portfolio_data

    raw = get_portfolio_data(include_source=True)
    return _normalize_payload(raw, origin="google_sheet_live")


def load_fallback_payload() -> Dict[str, Any]:
    if not FALLBACK_JSON.is_file():
        raise FileNotFoundError(f"Fallback portfolio json not found: {FALLBACK_JSON}")
    raw = json.loads(FALLBACK_JSON.read_text(encoding="utf-8"))
    return _normalize_payload(raw, origin="investbot_local_fallback")


def main() -> int:
    parser = argparse.ArgumentParser(description="Sync Google Sheet portfolio SSOT into investment-research")
    parser.add_argument("--dry-run", action="store_true", help="Print result without writing JSON")
    args = parser.parse_args()

    try:
        payload = fetch_sheet_payload()
    except Exception as exc:
        print(f"[SYNC_SHEET] Live read failed ({exc}); falling back to InvestBot local cache.")
        try:
            payload = load_fallback_payload()
        except Exception as fb_exc:
            print(f"[SYNC_SHEET] Fallback failed: {fb_exc}")
            return 0

    print(
        f"[SYNC_SHEET] origin={payload['origin']} | "
        f"active_held={len(payload['active_held_companies'])} ({', '.join(payload['active_held_companies'])}) | "
        f"cash={payload['cash_weight']}% | watch={len(payload['watch_companies'])} | "
        f"industries={len(payload['industries'])} | customs={len(payload['customs_companies'])}"
    )
    if not args.dry_run:
        OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
        OUT_PATH.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"[SYNC_SHEET] Wrote {OUT_PATH}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
