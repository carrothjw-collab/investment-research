#!/usr/bin/env python3
"""DART 공식 뷰어(dart.fss.or.kr) 공시 원문 고해상도(2x) 스크린샷 캡처기.

사용 예:
  # 단일 공시 (채무보증, 신규시설투자 등)
  python3 scripts/capture_dart_screenshot.py --rcp 20261228800598 --out out.png

  # 정기보고서 세부 목차 (eleId 지정)
  python3 scripts/capture_dart_screenshot.py --rcp 20261116001028 --ele-id 13 --max-height 2200 --out out.png
"""
from __future__ import annotations

import argparse
import re
import sys
import urllib.request
from pathlib import Path

CHROME_PATH = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"


def _fetch_main_html(rcp_no: str) -> str:
    url = f"https://dart.fss.or.kr/dsaf001/main.do?rcpNo={rcp_no}"
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    return urllib.request.urlopen(req, timeout=20).read().decode("utf-8", errors="ignore")


def resolve_viewer_url(rcp_no: str, ele_id: str | None) -> tuple[str, str]:
    html = _fetch_main_html(rcp_no)
    if ele_id:
        pattern = (
            r"node\d+\['text'\]\s*=\s*\"([^\"]+)\";\s*"
            r"node\d+\['id'\]\s*=\s*\"([^\"]+)\";\s*"
            r"node\d+\['rcpNo'\]\s*=\s*\"([^\"]+)\";\s*"
            r"node\d+\['dcmNo'\]\s*=\s*\"([^\"]+)\";\s*"
            r"node\d+\['eleId'\]\s*=\s*\"([^\"]+)\";\s*"
            r"node\d+\['offset'\]\s*=\s*\"([^\"]+)\";\s*"
            r"node\d+\['length'\]\s*=\s*\"([^\"]+)\";\s*"
            r"node\d+\['dtd'\]\s*=\s*\"([^\"]+)\";"
        )
        for text, _nid, r, d, e, off, ln, dtd in re.findall(pattern, html):
            if e == str(ele_id):
                url = (
                    f"https://dart.fss.or.kr/report/viewer.do"
                    f"?rcpNo={r}&dcmNo={d}&eleId={e}&offset={off}&length={ln}&dtd={dtd}"
                )
                return url, text
        raise ValueError(f"eleId={ele_id} not found in rcpNo={rcp_no}")

    m = re.search(
        r'viewDoc\("(\d+)",\s*"(\d+)",\s*"(\d+)",\s*"(\d+)",\s*"(\d+)",\s*"([^"]+)"',
        html,
    )
    if not m:
        raise ValueError(f"viewDoc() not found in rcpNo={rcp_no}")
    r, d, e, off, ln, dtd = m.groups()
    title_m = re.search(r"<title>(.*?)</title>", html, flags=re.S)
    title = re.sub(r"\s+", " ", title_m.group(1)).strip() if title_m else rcp_no
    url = (
        f"https://dart.fss.or.kr/report/viewer.do"
        f"?rcpNo={r}&dcmNo={d}&eleId={e}&offset={off}&length={ln}&dtd={dtd}"
    )
    return url, title


def capture(
    rcp_no: str,
    out_path: Path,
    ele_id: str | None = None,
    width: int = 960,
    max_height: int = 2400,
    y_offset: int = 0,
    scale: int = 2,
    dump_text: bool = False,
) -> None:
    from playwright.sync_api import sync_playwright

    viewer_url, label = resolve_viewer_url(rcp_no, ele_id)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    with sync_playwright() as p:
        launch_kwargs = {"headless": True}
        if Path(CHROME_PATH).is_file():
            launch_kwargs["executable_path"] = CHROME_PATH
        browser = p.chromium.launch(**launch_kwargs)
        context = browser.new_context(
            viewport={"width": width, "height": 1200},
            device_scale_factor=scale,
            locale="ko-KR",
        )
        page = context.new_page()
        page.goto(viewer_url, wait_until="networkidle", timeout=30000)
        page.wait_for_timeout(800)

        # Clean margins and force crisp white background + responsive table fitting
        page.add_style_tag(
            content="""
            html, body {
                background: #ffffff !important;
                margin: 0 !important;
                padding: 14px 18px !important;
                box-sizing: border-box !important;
            }
            table {
                max-width: 100% !important;
            }
            """
        )
        page.wait_for_timeout(300)

        if dump_text:
            body_text = page.inner_text("body")
            print(f"--- DUMP {rcp_no} (eleId={ele_id}) [{label}] ---")
            print(body_text[:2500])
            print("--- END DUMP ---")

        dims = page.evaluate(
            """() => ({
                scrollWidth: Math.max(document.documentElement.scrollWidth, document.body.scrollWidth),
                scrollHeight: Math.max(document.documentElement.scrollHeight, document.body.scrollHeight)
            })"""
        )
        full_w = max(width, min(int(dims["scrollWidth"]), 1600))
        if full_w > width:
            page.set_viewport_size({"width": full_w, "height": 1200})
            page.wait_for_timeout(250)
            dims = page.evaluate(
                """() => ({
                    scrollWidth: Math.max(document.documentElement.scrollWidth, document.body.scrollWidth),
                    scrollHeight: Math.max(document.documentElement.scrollHeight, document.body.scrollHeight)
                })"""
            )

        scroll_h = int(dims["scrollHeight"])
        if y_offset == 0 and scroll_h <= max_height:
            page.screenshot(path=str(out_path), full_page=True)
            captured_h = scroll_h
        else:
            clip_h = max(200, min(max_height, scroll_h - y_offset))
            needed_h = min(4000, y_offset + clip_h + 40)
            if needed_h > 1200:
                page.set_viewport_size({"width": full_w, "height": needed_h})
                page.wait_for_timeout(200)
            page.screenshot(
                path=str(out_path),
                clip={"x": 0, "y": y_offset, "width": full_w, "height": clip_h},
            )
            captured_h = clip_h

        browser.close()

    size_kb = out_path.stat().st_size / 1024
    print(
        f"[OK] {out_path.name} | {label} | rcp={rcp_no} ele={ele_id} | "
        f"viewport={full_w}x{captured_h} (doc_h={scroll_h}, @{scale}x) | {size_kb:.1f}KB"
    )


def main() -> int:
    parser = argparse.ArgumentParser(description="Capture high-res screenshots from DART official viewer.")
    parser.add_argument("--rcp", required=True, help="DART rcpNo")
    parser.add_argument("--ele-id", default=None, help="Section eleId for periodic reports")
    parser.add_argument("--out", required=True, help="Output PNG path")
    parser.add_argument("--width", type=int, default=960, help="Viewport width in CSS px")
    parser.add_argument("--max-height", type=int, default=2400, help="Max capture height in CSS px")
    parser.add_argument("--y-offset", type=int, default=0, help="Vertical crop start offset in CSS px")
    parser.add_argument("--scale", type=int, default=2, help="Device scale factor")
    parser.add_argument("--dump-text", action="store_true", help="Print extracted text preview")
    args = parser.parse_args()

    capture(
        rcp_no=args.rcp,
        out_path=Path(args.out),
        ele_id=args.ele_id,
        width=args.width,
        max_height=args.max_height,
        y_offset=args.y_offset,
        scale=args.scale,
        dump_text=args.dump_text,
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
