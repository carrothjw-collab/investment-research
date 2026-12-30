#!/usr/bin/env python3
"""
지난 1달 핵심 8개 섹터 산업 인뎁스 리포트(58편) 체크포인트 기반 백그라운드 일괄 처리기.

특징:
  - 리포트 1편당 독립 `agy --print` 실행으로 컨텍스트 누적/초과 원천 차단.
  - 매 편 완료 즉시 `인뎁스리포트/backfill_progress.json`에 체크포인트 저장 (중단 시 언제든 이어받기 가능).
  - 원본 Google Drive WiseReport PDF는 절대 이동/수정하지 않고 읽기 전용 추출.
  - 사용법:
      python3 scripts/run_indepth_backfill_batch.py --limit 1   # 1편 실전 검증
      python3 scripts/run_indepth_backfill_batch.py             # 남은 전체 순차 실행
      python3 scripts/run_indepth_backfill_batch.py --retry-failed
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import os
import re
import subprocess
import sys
import time
from pathlib import Path
from typing import Any, Dict, List

WORKDIR = Path(__file__).resolve().parents[2]
INDEPTH_DIR = WORKDIR / "리서치" / "인뎁스리포트"
QUEUE_FILE = INDEPTH_DIR / "backfill_1month_queue.json"
PROGRESS_FILE = INDEPTH_DIR / "backfill_progress.json"
CURRENT_ITEM_FILE = INDEPTH_DIR / "backfill_current_item.json"
PROMPT_FILE = WORKDIR / "scripts" / "prompts" / "backfill_single_prompt.txt"
LOG_FILE = WORKDIR / "scripts" / "logs" / "backfill_1month.log"
DAILY_LOG_FILE = WORKDIR / "대시보드" / "daily_briefing_log.md"
LOCK_DIR = Path("/tmp/com.jeongwoo.indepth-backfill.lock")
AGY_BIN = "/Users/jeongwoo/.local/bin/agy"

sys.path.insert(0, str(WORKDIR / "scripts" / "indepth"))
import extract_indepth_pdf as hydrogen_extractor


def log(msg: str) -> None:
    LOG_FILE.parent.mkdir(parents=True, exist_ok=True)
    line = f"[{dt.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] {msg}"
    print(line, flush=True)
    with LOG_FILE.open("a", encoding="utf-8") as f:
        f.write(line + "\n")


def load_progress() -> Dict[str, Any]:
    if not PROGRESS_FILE.exists():
        return {"started_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "items": {}}
    try:
        return json.loads(PROGRESS_FILE.read_text(encoding="utf-8"))
    except Exception:
        return {"started_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "items": {}}


def save_progress(data: Dict[str, Any]) -> None:
    PROGRESS_FILE.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def append_daily_log(date_str: str, sector: str, broker: str, title: str, notion_url: str, status: str) -> None:
    ts = dt.datetime.now().strftime("%Y-%m-%d %H:%M KST")
    short_title = title[:42]
    row = f"| {ts} | [1달 인뎁스 백필 · {status}] ({date_str}) [{sector}] {broker} `{short_title}` → {notion_url or '실패'} |\n"
    try:
        with DAILY_LOG_FILE.open("a", encoding="utf-8") as f:
            f.write(row)
    except Exception:
        pass


def parse_quota_wait_seconds(text: str) -> int:
    """RESOURCE_EXHAUSTED / 'Resets in XhYmZs' 문자열에서 대기 시간(초)을 파싱함."""
    if not any(k in text for k in ("RESOURCE_EXHAUSTED", "Individual quota reached", "code 429", "quota reached")):
        return 0
    m = re.search(r"Resets in\s+(?:(\d+)h)?\s*(?:(\d+)m)?\s*(?:(\d+)s)?", text, re.IGNORECASE)
    if m and any(m.groups()):
        h = int(m.group(1) or 0)
        mins = int(m.group(2) or 0)
        secs = int(m.group(3) or 0)
        wait = h * 3600 + mins * 60 + secs
        if wait > 0:
            return min(wait + 60, 7200)  # +60초 버퍼, 최대 2시간
    return 1800  # 파싱 불가 시 기본 30분 대기


def process_one(idx: int, total: int, item: Dict[str, Any], prompt_text: str, effort: str, timeout_sec: int) -> Dict[str, Any]:
    t0 = time.time()
    rel = item["rel_path"]
    pdf_path = Path(item["full_path"])
    log(f"=== [{idx}/{total}] START | {item['date']} | {item['investbot_sector']} | {item['pages']}p | {item['broker']} | {item['title']} ===")

    if not pdf_path.exists():
        return {"status": "failed", "error": f"PDF missing: {pdf_path}", "elapsed_sec": 0}

    # 1) Hydrogen 1차 텍스트 + 후보 페이지 추출 (원본 파일 이동 금지)
    try:
        manifest = hydrogen_extractor.extract_pdf(pdf_path, move_to_processed=False)
    except Exception as exc:
        return {"status": "failed", "error": f"extract_pdf error: {exc}", "elapsed_sec": round(time.time() - t0, 1)}

    slug = manifest["slug"]
    manifest_file = str(Path(manifest["text_file"]).with_name("manifest.json"))
    current_payload = {
        **item,
        "yyyymmdd": item["date"].replace("-", ""),
        "slug": slug,
        "text_file": manifest["text_file"],
        "manifest_file": manifest_file,
        "embedded_count": len(manifest.get("embedded_images", [])),
        "chart_page_count": len(manifest.get("chart_page_renders", [])),
    }
    CURRENT_ITEM_FILE.write_text(json.dumps(current_payload, ensure_ascii=False, indent=2), encoding="utf-8")

    # 2) agy --print 단일 리포트 처리 실행 (쿼터 한도 시 리셋까지 자동 대기 후 재시도)
    env = os.environ.copy()
    env["PATH"] = "/Users/jeongwoo/.local/bin:/opt/homebrew/bin:/usr/local/bin:/usr/bin:/bin:/usr/sbin:/sbin"
    env["LANG"] = "ko_KR.UTF-8"
    env["LC_ALL"] = "ko_KR.UTF-8"

    cmd = [
        AGY_BIN,
        "--mode",
        "auto",
        "--model",
        f"gemini-helium-{effort}",
        "--effort",
        effort,
        "--print-timeout",
        f"{timeout_sec}s",
        "--dangerously-skip-permissions",
        "--print",
        prompt_text,
    ]
    item_log_path = WORKDIR / "scripts" / "logs" / f"backfill_item_{idx:02d}_{item['date'].replace('-', '')}.log"

    max_quota_retries = 4
    for attempt in range(1, max_quota_retries + 1):
        try:
            proc = subprocess.run(
                cmd,
                cwd=str(WORKDIR),
                env=env,
                capture_output=True,
                text=True,
                timeout=timeout_sec + 120,
            )
            combined = (proc.stdout or "") + "\n" + (proc.stderr or "")
            item_log_path.write_text(combined, encoding="utf-8")
            elapsed = round(time.time() - t0, 1)

            m = re.search(r"NOTION_PAGE_URL=(https?://\S+)", combined)
            if not m:
                m = re.search(r"(https://app\.notion\.com/p/[0-9a-fA-F]{32})", combined)
            notion_url = m.group(1) if m else ""

            if proc.returncode == 0 and notion_url:
                log(f"=== [{idx}/{total}] DONE ({elapsed}s) | {notion_url} ===")
                return {
                    "status": "done",
                    "notion_url": notion_url,
                    "elapsed_sec": elapsed,
                    "finished_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    "item_log": str(item_log_path),
                }

            wait_sec = parse_quota_wait_seconds(combined)
            if wait_sec > 0 and attempt < max_quota_retries:
                resume_at = (dt.datetime.now() + dt.timedelta(seconds=wait_sec)).strftime("%H:%M:%S")
                log(f"=== [{idx}/{total}] QUOTA_WAIT (attempt {attempt}/{max_quota_retries}) | sleeping {wait_sec}s (~{resume_at} KST) ===")
                time.sleep(wait_sec)
                continue

            tail = combined.strip()[-400:].replace("\n", " ")
            log(f"=== [{idx}/{total}] FAILED rc={proc.returncode} ({elapsed}s) | {tail[:200]} ===")
            return {
                "status": "failed",
                "returncode": proc.returncode,
                "notion_url": notion_url,
                "error": tail[:300],
                "elapsed_sec": elapsed,
                "finished_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "item_log": str(item_log_path),
            }
        except subprocess.TimeoutExpired:
            elapsed = round(time.time() - t0, 1)
            log(f"=== [{idx}/{total}] TIMEOUT ({elapsed}s) ===")
            return {
                "status": "failed",
                "error": "timeout",
                "elapsed_sec": elapsed,
                "finished_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            }
        except Exception as exc:
            elapsed = round(time.time() - t0, 1)
            log(f"=== [{idx}/{total}] EXCEPTION ({elapsed}s): {exc} ===")
            return {
                "status": "failed",
                "error": str(exc),
                "elapsed_sec": elapsed,
                "finished_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            }
    return {"status": "failed", "error": "max_quota_retries_exceeded", "elapsed_sec": round(time.time() - t0, 1)}


def main() -> int:
    parser = argparse.ArgumentParser(description="1달 핵심 섹터 인뎁스 리포트 백그라운드 일괄 처리기")
    parser.add_argument("--limit", type=int, default=0, help="이번 실행에서 최대 처리 건수 (0 = 전체)")
    parser.add_argument("--effort", default="medium", choices=["low", "medium", "high"], help="agy 추론 강도")
    parser.add_argument("--timeout", type=int, default=900, help="리포트 1편당 최대 시간(초)")
    parser.add_argument("--retry-failed", action="store_true", help="이전 실패 건 재시도")
    args = parser.parse_args()

    try:
        LOCK_DIR.mkdir()
    except FileExistsError:
        log("[SKIP] Another backfill batch process is already running (lock exists).")
        return 0

    try:
        queue: List[Dict[str, Any]] = json.loads(QUEUE_FILE.read_text(encoding="utf-8"))
        prompt_text = PROMPT_FILE.read_text(encoding="utf-8")
        progress = load_progress()
        items_state: Dict[str, Any] = progress.setdefault("items", {})

        total = len(queue)
        done_before = sum(1 for v in items_state.values() if v.get("status") == "done")
        log(f"[BATCH START] queue={total} | already_done={done_before} | limit={args.limit or 'ALL'} | effort={args.effort}")

        processed_now = 0
        for idx, item in enumerate(queue, 1):
            rel = item["rel_path"]
            prev = items_state.get(rel, {})
            if prev.get("status") == "done":
                continue
            if prev.get("status") == "failed" and not args.retry_failed:
                continue

            res = process_one(idx, total, item, prompt_text, args.effort, args.timeout)
            items_state[rel] = {
                **res,
                "date": item["date"],
                "sector": item["investbot_sector"],
                "broker": item["broker"],
                "title": item["title"],
                "pages": item["pages"],
            }
            progress["updated_at"] = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            progress["done_count"] = sum(1 for v in items_state.values() if v.get("status") == "done")
            progress["failed_count"] = sum(1 for v in items_state.values() if v.get("status") == "failed")
            progress["total_count"] = total
            save_progress(progress)

            append_daily_log(
                item["date"],
                item["investbot_sector"],
                item["broker"],
                item["title"],
                res.get("notion_url", ""),
                "완료" if res.get("status") == "done" else "실패",
            )

            processed_now += 1
            if args.limit and processed_now >= args.limit:
                break
            time.sleep(5)

        log(
            f"[BATCH END] processed_now={processed_now} | total_done={progress.get('done_count', 0)}/{total} | "
            f"failed={progress.get('failed_count', 0)}"
        )
        return 0
    finally:
        try:
            LOCK_DIR.rmdir()
        except OSError:
            pass


if __name__ == "__main__":
    sys.exit(main())
