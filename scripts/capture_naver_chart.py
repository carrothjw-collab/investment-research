#!/usr/bin/env python3
"""네이버 금융 종합차트(fchart.naver) 기간·주기(기본 3년 주봉) 고해상도(2x) 스크린샷 캡처기.

사용 예:
  python3 scripts/capture_naver_chart.py --code 267260 --out out.png
  python3 scripts/capture_naver_chart.py --code 062040 --period 3년 --interval 주봉 --out out.png
"""
from __future__ import annotations

import argparse
from pathlib import Path

CHROME_PATH = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"


def _click_by_exact_text(page, selectors: str, targets: tuple[str, ...]) -> str | None:
    return page.evaluate(
        """({selectors, targets}) => {
            const els = Array.from(document.querySelectorAll(selectors));
            for (const el of els) {
                const txt = (el.innerText || '').trim();
                if (targets.includes(txt) && el.offsetParent !== null) {
                    el.click();
                    return `${el.tagName}:${txt}:${el.className}`;
                }
            }
            return null;
        }""",
        {"selectors": selectors, "targets": list(targets)},
    )


def capture_naver_chart(
    code: str,
    out_path: Path,
    period: str = "3년",
    interval: str = "주봉",
    width: int = 1040,
    height: int = 720,
    scale: int = 2,
) -> None:
    from playwright.sync_api import sync_playwright

    url = f"https://finance.naver.com/item/fchart.naver?code={code}"
    out_path.parent.mkdir(parents=True, exist_ok=True)

    with sync_playwright() as p:
        launch_kwargs = {"headless": True}
        if Path(CHROME_PATH).is_file():
            launch_kwargs["executable_path"] = CHROME_PATH
        browser = p.chromium.launch(**launch_kwargs)
        context = browser.new_context(
            viewport={"width": width, "height": height},
            device_scale_factor=scale,
            locale="ko-KR",
        )
        page = context.new_page()
        page.goto(url, wait_until="networkidle", timeout=30000)
        page.wait_for_timeout(1800)

        # Hide tooltips/onboarding bubbles that could cover the chart toolbar
        page.add_style_tag(
            content="""
            .nvcq-preset-bubble, .nvcq-tooltip, .tip-dialog, cq-poptip-dialog, .nvcq-pop-line-tip-txt {
                display: none !important;
                visibility: hidden !important;
            }
            """
        )

        # Click interval FIRST in the top toolbar (y < 120): exact '일' / '주' / '월' / '년'
        short_interval = interval.replace("봉", "").replace("간", "").strip()
        i_clicked = page.evaluate(
            """(target) => {
                const els = Array.from(document.querySelectorAll('button, a, li, span, div, cq-item'));
                for (const el of els) {
                    const r = el.getBoundingClientRect();
                    if (r.y < 0 || r.y > 120 || r.width === 0 || r.height === 0) continue;
                    if (el.children.length > 0) continue;
                    const txt = (el.innerText || '').trim();
                    if (txt === target) {
                        el.click();
                        return `${el.tagName}:${txt}:x=${Math.round(r.x)},y=${Math.round(r.y)},cls=${el.className}`;
                    }
                }
                return null;
            }""",
            short_interval,
        )
        page.wait_for_timeout(1200)

        # Click bottom period button (e.g. '3년')
        p_clicked = _click_by_exact_text(page, "button.nvcq-period-item", (period,))
        page.wait_for_timeout(1200)

        # Re-assert top toolbar interval if period button changed it (keep 3Y range + weekly candles!)
        i_reclicked = page.evaluate(
            """(target) => {
                const els = Array.from(document.querySelectorAll('button, a, li, span, div, cq-item'));
                for (const el of els) {
                    const r = el.getBoundingClientRect();
                    if (r.y < 0 || r.y > 120 || r.width === 0 || r.height === 0) continue;
                    if (el.children.length > 0) continue;
                    const txt = (el.innerText || '').trim();
                    if (txt === target) {
                        const cls = (el.className || '') + ' ' + ((el.parentElement && el.parentElement.className) || '');
                        if (!/selected|active|on/i.test(cls)) {
                            el.click();
                            return `RECLICK:${el.tagName}:${txt}`;
                        }
                        return `ALREADY_ACTIVE:${el.tagName}:${txt}`;
                    }
                }
                return null;
            }""",
            short_interval,
        )
        opened = i_reclicked or "top-toolbar"

        # Wait for chart redraw
        page.wait_for_timeout(1500)

        # Capture the visible chart container cleanly
        clip = page.evaluate(
            """() => {
                const candidates = [
                    document.querySelector('.is-fchart'),
                    document.querySelector('cq-context'),
                    document.querySelector('#chart_area'),
                    document.querySelector('.chart_area'),
                ];
                for (const el of candidates) {
                    if (!el) continue;
                    const r = el.getBoundingClientRect();
                    if (r.width >= 400 && r.height >= 300) {
                        return {x: Math.max(0, r.x), y: Math.max(0, r.y), width: r.width, height: r.height};
                    }
                }
                return null;
            }"""
        )

        # Log currently active toolbar texts for transparency
        active_info = page.evaluate(
            """() => {
                const sel = Array.from(document.querySelectorAll('.selected, .active, [aria-selected="true"], .nvcq-period-item.selected'))
                    .map(e => (e.innerText || '').trim()).filter(t => t && t.length <= 16);
                const ciq = document.querySelector('.ciq-periodicity, [class*="periodicity"], .nvcq-period-display, cq-menu.ciq-periodicity');
                return {selected: sel.slice(0, 12), ciqText: ciq ? ciq.innerText.trim() : null};
            }"""
        )

        if clip:
            page.screenshot(path=str(out_path), clip=clip)
        else:
            page.screenshot(path=str(out_path))

        browser.close()

    size_kb = out_path.stat().st_size / 1024
    print(
        f"[OK] {out_path.name} | code={code} | period={p_clicked} | "
        f"interval_open={opened} interval_click={i_clicked} | "
        f"active={active_info} | clip={clip} | {size_kb:.1f}KB"
    )


def main() -> int:
    parser = argparse.ArgumentParser(description="Capture Naver Finance stock chart screenshot.")
    parser.add_argument("--code", required=True, help="6-digit KRX ticker")
    parser.add_argument("--out", required=True, help="Output PNG path")
    parser.add_argument("--period", default="3년", help="Period button text (default: 3년)")
    parser.add_argument("--interval", default="주봉", help="Interval text (default: 주봉)")
    parser.add_argument("--width", type=int, default=1040)
    parser.add_argument("--height", type=int, default=720)
    parser.add_argument("--scale", type=int, default=2)
    args = parser.parse_args()

    capture_naver_chart(
        code=args.code,
        out_path=Path(args.out),
        period=args.period,
        interval=args.interval,
        width=args.width,
        height=args.height,
        scale=args.scale,
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
