#!/usr/bin/env python3
"""
InvestBot 와이즈리포트 수집 저장소(SQLite + Google Drive WiseReport)에서
신규 '관심 산업 인뎁스 리포트'만 정밀 감지해 인뎁스리포트/inbox/ 로 자동 큐잉하는 감지기.

사용법:
  - 일반 감시 (30분 주기 launchd 호출):
      python3 scripts/detect_wisereport_indepth.py
  - 초기 시드 (과거 수집본을 모두 처리완료로 기록해 중복 폭주 방지):
      python3 scripts/detect_wisereport_indepth.py --seed-existing
  - 드라이런 (파일 복사·상태 변경 없이 감지 대상만 미리보기):
      python3 scripts/detect_wisereport_indepth.py --dry-run
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import shutil
import sqlite3
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional

import fitz  # PyMuPDF

WORKDIR = Path(__file__).resolve().parents[2]
CONFIG_PATH = WORKDIR / "scripts" / "prompts" / "wisereport_indepth_config.json"
INDEPTH_DIR = WORKDIR / "리서치" / "인뎁스리포트"
INBOX_DIR = INDEPTH_DIR / "inbox"
SEEN_FILE = INDEPTH_DIR / "wisereport_seen.json"
PENDING_META_FILE = INDEPTH_DIR / "wisereport_pending_meta.json"

WISEREPORT_PDF_ROOT = Path(
    "/Users/jeongwoo/Library/CloudStorage/GoogleDrive-carrothjw@gmail.com/내 드라이브/InvestBot/WiseReport"
)
DB_CANDIDATES = [
    Path("/Users/jeongwoo/Documents/GitHub/InvestBot/downloads/research-feed.sqlite3"),
    Path("/Users/jeongwoo/Library/Application Support/InvestBot/wisereport_delivery.sqlite3"),
    Path("/Users/jeongwoo/Documents/GitHub/InvestBot/downloads/wisereport_delivery.sqlite3"),
]


def load_config() -> Dict[str, Any]:
    return json.loads(CONFIG_PATH.read_text(encoding="utf-8"))


def load_seen() -> Dict[str, Any]:
    if not SEEN_FILE.exists():
        return {"seen": {}}
    try:
        return json.loads(SEEN_FILE.read_text(encoding="utf-8"))
    except Exception:
        return {"seen": {}}


def save_seen(data: Dict[str, Any]) -> None:
    INDEPTH_DIR.mkdir(parents=True, exist_ok=True)
    SEEN_FILE.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def pick_db() -> Optional[Path]:
    existing = [p for p in DB_CANDIDATES if p.exists()]
    if not existing:
        return None
    # 가장 최근 수정된 SQLite 인덱스를 우선 사용
    existing.sort(key=lambda p: p.stat().st_mtime, reverse=True)
    return existing[0]


def is_mostly_english(title: str) -> bool:
    if not title:
        return False
    ko = len(re.findall(r"[가-힣]", title))
    en = len(re.findall(r"[A-Za-z]", title))
    return ko == 0 and en >= 10


def match_sector(subject: str, title: str, cfg: Dict[str, Any]) -> Optional[Dict[str, str]]:
    """제목 키워드를 1순위로 매칭해 [전자장비와기기] 내 ESS/전력/우주 리포트 오분류를 방지함."""
    title_low = (title or "").casefold()
    subj_low = (subject or "").casefold()

    # 1순위: 제목에서 구체 산업 키워드 우선 매칭 (범용 'IT', '전자장비와기기'보다 우선)
    generic_kws = {"it", "전자장비와기기", "디스플레이", "기계", "기타", "관심종목", "복합유틸리티", "에너지장비및서비스"}
    for rule in cfg.get("sector_rules", []):
        for kw in rule.get("subject_keywords", []):
            k = kw.casefold()
            if k in generic_kws:
                continue
            if k in title_low:
                return {
                    "investbot_sector": rule["investbot_sector"],
                    "notion_target_url": rule.get("notion_target_url", ""),
                }

    # 2순위: subject + title 전체 매칭
    haystack = f"{subj_low} {title_low}"
    for rule in cfg.get("sector_rules", []):
        for kw in rule.get("subject_keywords", []):
            if kw.casefold() in haystack:
                return {
                    "investbot_sector": rule["investbot_sector"],
                    "notion_target_url": rule.get("notion_target_url", ""),
                }
    return None


def is_excluded(subject: str, title: str, cfg: Dict[str, Any]) -> Optional[str]:
    if cfg.get("exclude_english_only_titles", True) and is_mostly_english(title):
        return "english_only_title"
    combined = f"{subject} {title}"
    for kw in cfg.get("exclude_title_keywords", []):
        if kw.casefold() in combined.casefold():
            return f"excluded_kw:{kw}"
    return None


def inspect_pdf_indepth(pdf_path: Path, cfg: Dict[str, Any]) -> tuple[bool, int, bool]:
    """PDF 페이지 수와 1~2쪽 표지 인뎁스 키워드 확인."""
    doc = fitz.open(str(pdf_path))
    pages = len(doc)
    cover_txt = ""
    for i in range(min(2, pages)):
        cover_txt += " " + doc[i].get_text("text")[:600]
    doc.close()

    has_kw = any(kw.casefold() in cover_txt.casefold() for kw in cfg.get("indepth_cover_keywords", []))
    min_default = int(cfg.get("min_pages_default", 25))
    min_kw = int(cfg.get("min_pages_with_indepth_keyword", 15))
    qualifies = (pages >= min_default) or (has_kw and pages >= min_kw)
    return qualifies, pages, has_kw


def query_recent_reports(db_path: Path, lookback_days: int) -> List[Dict[str, Any]]:
    cutoff = (dt.date.today() - dt.timedelta(days=lookback_days)).isoformat()
    con = sqlite3.connect(f"file:{db_path}?mode=ro", uri=True, timeout=5)
    rows = con.execute(
        """
        SELECT report_date, subject, title, broker, path, metadata
        FROM reports
        WHERE report_date >= ?
        ORDER BY report_date DESC, path DESC
        """,
        (cutoff,),
    ).fetchall()
    con.close()

    results = []
    for report_date, subject, title, broker, rel_path, meta_raw in rows:
        try:
            meta = json.loads(meta_raw or "{}")
        except Exception:
            meta = {}
        results.append({
            "report_date": report_date or "",
            "subject": subject or "",
            "title": title or "",
            "broker": broker or "",
            "rel_path": rel_path or "",
            "report_type": meta.get("report_type", ""),
        })
    return results


def main() -> int:
    parser = argparse.ArgumentParser(description="와이즈리포트 신규 산업 인뎁스 리포트 자동 감지기")
    parser.add_argument("--seed-existing", action="store_true", help="최근 수집본을 모두 기존 확인 완료로 시드")
    parser.add_argument("--dry-run", action="store_true", help="실제 복사/상태 저장 없이 대상만 미리보기")
    parser.add_argument("--lookback-days", type=int, default=None, help="조회 일수 오버라이드")
    args = parser.parse_args()

    cfg = load_config()
    db_path = pick_db()
    if db_path is None:
        print("[WISEREPORT] SQLite index not found")
        print("NEW_INDEPTH_COUNT=0")
        return 0
    if not WISEREPORT_PDF_ROOT.exists():
        print(f"[WISEREPORT] PDF root not mounted: {WISEREPORT_PDF_ROOT}")
        print("NEW_INDEPTH_COUNT=0")
        return 0

    lookback = args.lookback_days if args.lookback_days is not None else int(cfg.get("lookback_days", 2))
    rows = query_recent_reports(db_path, lookback)
    seen_data = load_seen()
    seen: Dict[str, Any] = seen_data.setdefault("seen", {})

    if args.seed_existing:
        seeded = 0
        for row in rows:
            rel = row["rel_path"]
            if rel and rel not in seen:
                seen[rel] = {
                    "status": "seeded_existing",
                    "at": dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
                }
                seeded += 1
        save_seen(seen_data)
        print(f"[WISEREPORT] Seeded {seeded} existing entries from last {lookback} days (db={db_path.name})")
        print("NEW_INDEPTH_COUNT=0")
        return 0

    max_per_run = int(cfg.get("max_reports_per_run", 2))
    queued: List[Dict[str, Any]] = []
    INBOX_DIR.mkdir(parents=True, exist_ok=True)

    for row in rows:
        rel = row["rel_path"]
        if not rel or rel in seen:
            continue
        if not rel.lower().endswith(".pdf"):
            continue
        if row["report_type"] != "industry":
            continue

        excl = is_excluded(row["subject"], row["title"], cfg)
        if excl:
            if not args.dry_run:
                seen[rel] = {"status": f"skipped:{excl}", "at": dt.datetime.now().strftime("%Y-%m-%d %H:%M")}
            continue

        sector_info = match_sector(row["subject"], row["title"], cfg)
        if not sector_info:
            if not args.dry_run:
                seen[rel] = {"status": "skipped:non_watched_sector", "at": dt.datetime.now().strftime("%Y-%m-%d %H:%M")}
            continue

        src_pdf = WISEREPORT_PDF_ROOT / rel
        if not src_pdf.exists():
            continue

        try:
            qualifies, pages, has_kw = inspect_pdf_indepth(src_pdf, cfg)
        except Exception as exc:
            print(f"[WISEREPORT] Failed inspecting {src_pdf.name}: {exc}")
            continue

        if not qualifies:
            if not args.dry_run:
                seen[rel] = {
                    "status": f"skipped:short({pages}p)",
                    "at": dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
                }
            continue

        entry = {
            **row,
            "pages": pages,
            "indepth_kw": has_kw,
            "investbot_sector": sector_info["investbot_sector"],
            "notion_target_url": sector_info["notion_target_url"],
            "source_pdf": str(src_pdf),
            "inbox_pdf": str(INBOX_DIR / src_pdf.name),
        }
        queued.append(entry)
        print(
            f"[WISEREPORT] MATCHED IN-DEPTH | {row['report_date']} | {pages}p | kw={has_kw} | "
            f"sector={sector_info['investbot_sector']} | [{row['subject']}] {row['broker']} | {row['title']}"
        )

        if not args.dry_run:
            shutil.copy2(str(src_pdf), str(INBOX_DIR / src_pdf.name))
            seen[rel] = {
                "status": "queued_for_hydrogen",
                "sector": sector_info["investbot_sector"],
                "pages": pages,
                "at": dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
            }

        if len(queued) >= max_per_run:
            break

    if not args.dry_run:
        save_seen(seen_data)
        if queued:
            PENDING_META_FILE.write_text(json.dumps(queued, ensure_ascii=False, indent=2), encoding="utf-8")

    print(f"NEW_INDEPTH_COUNT={len(queued)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
