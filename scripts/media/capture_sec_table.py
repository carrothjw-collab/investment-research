#!/usr/bin/env python3
"""SEC EDGAR 공시(10-Q/10-K) HTML 원문 테이블 고해상도(2x) 스크린샷 캡처기.

사용 예:
  # 테이블 목록 검색
  python3 scripts/capture_sec_table.py --url <sec_htm_url> --list-match "Cash Flows"

  # 매칭되는 테이블 캡처 + 텍스트 덤프
  python3 scripts/capture_sec_table.py --url <sec_htm_url> --match-text "Operating Activities" --title "Hubbell 3Q26 10-Q — Condensed Consolidated Statements of Cash Flows" --out out.png --dump-text
"""
from __future__ import annotations

import argparse
import re
from pathlib import Path
from typing import Optional

import requests
from bs4 import BeautifulSoup

CHROME_PATH = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"
SEC_HEADERS = {"User-Agent": "InvestmentResearchBot/1.0 (research@example.com)"}


def _fetch_html(url: str, cache_path: Optional[Path] = None) -> str:
    if cache_path and cache_path.is_file():
        return cache_path.read_text(encoding="utf-8", errors="ignore")
    r = requests.get(url, headers=SEC_HEADERS, timeout=30)
    r.raise_for_status()
    text = r.text
    if cache_path:
        cache_path.parent.mkdir(parents=True, exist_ok=True)
        cache_path.write_text(text, encoding="utf-8")
    return text


def _clean_text(el) -> str:
    return re.sub(r"\s+", " ", el.get_text(" ", strip=True)).strip()


def find_table(soup: BeautifulSoup, match_texts: list[str], table_index: Optional[int] = None):
    tables = soup.find_all("table")
    matches = []
    for idx, tbl in enumerate(tables):
        t = _clean_text(tbl)
        if len(t) < 80:
            continue
        if all(re.search(pat, t, re.IGNORECASE) for pat in match_texts):
            rows = len(tbl.find_all("tr"))
            matches.append((idx, rows, len(t), t[:160], tbl))
    if table_index is not None:
        return tables[table_index], table_index
    return matches


def render_table_png(
    table_html: str,
    title: str,
    subtitle: str,
    out_path: Path,
    width: int = 1040,
    scale: int = 2,
) -> None:
    from playwright.sync_api import sync_playwright

    doc_html = f"""<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<style>
  html, body {{
    background: #ffffff;
    margin: 0;
    padding: 18px 22px;
    font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", "AppleGothic", Arial, sans-serif;
    color: #111827;
    box-sizing: border-box;
  }}
  .hdr {{
    border-bottom: 2px solid #1f2937;
    padding-bottom: 8px;
    margin-bottom: 12px;
  }}
  .hdr h1 {{
    font-size: 16px;
    font-weight: 700;
    margin: 0 0 3px 0;
    color: #111827;
  }}
  .hdr .sub {{
    font-size: 11px;
    color: #4b5563;
  }}
  table {{
    border-collapse: collapse !important;
    width: 100% !important;
    font-size: 11.5px !important;
    line-height: 1.35 !important;
    margin: 0 !important;
  }}
  table td, table th {{
    padding: 3px 5px !important;
    vertical-align: bottom !important;
  }}
  .ftr {{
    margin-top: 10px;
    font-size: 10px;
    color: #6b7280;
    text-align: right;
  }}
</style>
</head>
<body>
  <div class="hdr">
    <h1>{title}</h1>
    <div class="sub">{subtitle}</div>
  </div>
  {table_html}
  <div class="ftr">Source: U.S. SEC EDGAR Official Filing</div>
</body>
</html>"""

    out_path.parent.mkdir(parents=True, exist_ok=True)
    with sync_playwright() as p:
        launch_kwargs = {"headless": True}
        if Path(CHROME_PATH).is_file():
            launch_kwargs["executable_path"] = CHROME_PATH
        browser = p.chromium.launch(**launch_kwargs)
        ctx = browser.new_context(viewport={"width": width, "height": 900}, device_scale_factor=scale)
        page = ctx.new_page()
        page.set_content(doc_html, wait_until="load")
        page.wait_for_timeout(200)
        page.screenshot(path=str(out_path), full_page=True)
        browser.close()

    size_kb = out_path.stat().st_size / 1024
    print(f"[OK] {out_path.name} | {size_kb:.1f}KB")


def main() -> int:
    parser = argparse.ArgumentParser(description="Capture SEC EDGAR HTML financial table as 2x PNG.")
    parser.add_argument("--url", required=True)
    parser.add_argument("--cache", default=None, help="Optional local HTML cache file")
    parser.add_argument("--match", action="append", default=[], help="Regex required in table text (repeatable)")
    parser.add_argument("--list", action="store_true", help="List matching tables without capturing")
    parser.add_argument("--table-index", type=int, default=None, help="Exact <table> index")
    parser.add_argument("--title", default="SEC EDGAR Filing Extract")
    parser.add_argument("--subtitle", default="")
    parser.add_argument("--out", default=None)
    parser.add_argument("--width", type=int, default=1040)
    parser.add_argument("--dump-text", action="store_true")
    args = parser.parse_args()

    html = _fetch_html(args.url, Path(args.cache) if args.cache else None)
    soup = BeautifulSoup(html, "html.parser")

    if args.table_index is not None:
        tbl, idx = find_table(soup, [], args.table_index)
    else:
        matches = find_table(soup, args.match)
        if args.list:
            print(f"Found {len(matches)} matching tables:")
            for idx, rows, chars, preview, _ in matches[:25]:
                print(f"  idx={idx} rows={rows} chars={chars} | {preview}")
            return 0
        if not matches:
            raise SystemExit(f"No table matched {args.match}")
        # Prefer first substantial match
        idx, rows, chars, preview, tbl = matches[0]
        print(f"Selected table idx={idx} (rows={rows}, chars={chars})")

    if args.dump_text:
        print(f"--- SEC TABLE idx={idx} ---")
        for tr in tbl.find_all("tr"):
            cells = [_clean_text(td) for td in tr.find_all(["td", "th"])]
            cells = [c for c in cells if c != ""]
            if cells:
                print(" | ".join(cells))
        print("--- END SEC TABLE ---")

    if args.out:
        render_table_png(
            str(tbl),
            title=args.title,
            subtitle=args.subtitle or args.url,
            out_path=Path(args.out),
            width=args.width,
        )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
