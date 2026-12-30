#!/usr/bin/env python3
"""주간 정기 리서치(매주 월요일 자정 00:00 KST) 미실행(Catch-up) 감지 및 상태 기록 스크립트."""
from __future__ import annotations

import argparse
import datetime as dt
import json
import pathlib
import sys

KST = dt.timezone(dt.timedelta(hours=9))
STATE_PATH = pathlib.Path(__file__).resolve().parent / ".weekly_research_state.json"

# 기준 슬롯: 매주 월요일(weekday == 0) 자정 00:00 KST
TARGET_WEEKDAY = 0
TARGET_HOUR = 0
TARGET_MINUTE = 0


def latest_scheduled_slot(now_kst: dt.datetime) -> dt.datetime:
    """현재 시각(KST) 이전(또는 동일)의 가장 최근 월요일 00:00 KST 시각을 반환한다."""
    days_since_monday = (now_kst.weekday() - TARGET_WEEKDAY) % 7
    monday = (now_kst - dt.timedelta(days=days_since_monday)).replace(
        hour=TARGET_HOUR, minute=TARGET_MINUTE, second=0, microsecond=0
    )
    if now_kst < monday:
        monday -= dt.timedelta(days=7)
    return monday


def load_state() -> dict:
    if not STATE_PATH.exists():
        return {}
    try:
        return json.loads(STATE_PATH.read_text(encoding="utf-8"))
    except Exception:
        return {}


def save_state(state: dict) -> None:
    tmp = STATE_PATH.with_suffix(".tmp")
    tmp.write_text(json.dumps(state, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    tmp.replace(STATE_PATH)


def main() -> int:
    parser = argparse.ArgumentParser(description="주간 리서치 미실행 감지 및 완료 기록")
    parser.add_argument("--mark-done", action="store_true", help="이번 주 실행 완료 시각을 기록")
    parser.add_argument("--notion-url", default="", help="업로드된 노션 페이지 URL")
    parser.add_argument("--now", default="", help="테스트용 KST ISO 시각 (예: 2026-12-14T10:00:00+09:00)")
    args = parser.parse_args()

    now_kst = dt.datetime.fromisoformat(args.now).astimezone(KST) if args.now else dt.datetime.now(KST)
    slot = latest_scheduled_slot(now_kst)
    state = load_state()

    if args.mark_done:
        state.update(
            {
                "last_success_at": now_kst.isoformat(timespec="seconds"),
                "last_covered_slot": slot.isoformat(timespec="seconds"),
                "last_notion_url": args.notion_url or state.get("last_notion_url", ""),
                "schedule": "Every Monday 00:00 KST (auto catch-up if missed)",
            }
        )
        save_state(state)
        print(f"MARKED_DONE last_success_at={state['last_success_at']} covered_slot={state['last_covered_slot']}")
        return 0

    last_at_raw = state.get("last_success_at")
    if not last_at_raw:
        print(f"STATUS=DUE reason=no_prior_run latest_slot={slot.isoformat(timespec='seconds')} now={now_kst.isoformat(timespec='seconds')}")
        return 0

    last_at = dt.datetime.fromisoformat(last_at_raw).astimezone(KST)
    if last_at >= slot:
        next_slot = slot + dt.timedelta(days=7)
        print(
            f"STATUS=UP_TO_DATE last_success_at={last_at.isoformat(timespec='seconds')} "
            f"latest_slot={slot.isoformat(timespec='seconds')} next_slot={next_slot.isoformat(timespec='seconds')}"
        )
        return 0

    print(
        f"STATUS=DUE reason=missed_slot latest_slot={slot.isoformat(timespec='seconds')} "
        f"last_success_at={last_at.isoformat(timespec='seconds')} now={now_kst.isoformat(timespec='seconds')}"
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
