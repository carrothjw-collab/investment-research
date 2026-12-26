#!/usr/bin/env python3
"""
하이드로젠(Hydrogen · 인뎁스 산업 리포트 전담 사원) 전용 PDF 텍스트 + 원문 도표/차트 이미지 추출기.

사용법:
  1) 단일 PDF 지정:
     python3 scripts/extract_indepth_pdf.py "/path/to/report.pdf"
  2) inbox 폴더 일괄 스캔 (run_daily_briefing.sh 자동 실행 시):
     python3 scripts/extract_indepth_pdf.py --scan-inbox

동작:
  - PyMuPDF(fitz)로 페이지별 텍스트를 extracted_text.md로 추출함.
  - 로고·배너 같은 소형 이미지(< 250x160px)를 제외하고,
    ① 원문 내장 대형 그림/차트 이미지(embedded)와
    ② 벡터 차트·표 비중이 높은 핵심 페이지의 고해상도 PNG 렌더링(page_pXX.png)을
    인뎁스리포트/assets/<파일명>/ 에 자동 저장함.
  - 추출 완료된 inbox PDF는 인뎁스리포트/processed/ 로 이동해 중복 처리를 방지함.
"""

from __future__ import annotations

import argparse
import json
import re
import shutil
import sys
from pathlib import Path
from typing import Any, Dict, List

import fitz  # PyMuPDF

WORKDIR = Path("/Users/jeongwoo/Documents/GitHub/record to text")
INDEPTH_DIR = WORKDIR / "인뎁스리포트"
INBOX_DIR = INDEPTH_DIR / "inbox"
PROCESSED_DIR = INDEPTH_DIR / "processed"
ASSETS_DIR = INDEPTH_DIR / "assets"

MIN_IMG_WIDTH = 260
MIN_IMG_HEIGHT = 160
MAX_PAGE_RENDERS = 12


def slugify(name: str) -> str:
    cleaned = re.sub(r"[^\w가-힣\-]+", "_", name).strip("_")
    return cleaned[:60] or "indepth_report"


def extract_pdf(pdf_path: Path, move_to_processed: bool = False) -> Dict[str, Any]:
    if not pdf_path.exists():
        raise FileNotFoundError(f"PDF not found: {pdf_path}")

    slug = slugify(pdf_path.stem)
    out_dir = ASSETS_DIR / slug
    out_dir.mkdir(parents=True, exist_ok=True)

    doc = fitz.open(str(pdf_path))
    page_count = len(doc)

    text_chunks: List[str] = [
        f"# [하이드로젠 원문 추출] {pdf_path.name}",
        f"- 총 페이지 수: {page_count}쪽",
        f"- 이미지 출력 폴더: `{out_dir}`",
        "",
    ]
    saved_embedded: List[Dict[str, Any]] = []
    candidate_chart_pages: List[tuple[int, int]] = []  # (score, page_idx)
    seen_xrefs = set()

    for idx in range(page_count):
        try:
            page = doc[idx]
            pno = idx + 1
            txt = page.get_text("text").strip()
        except Exception:
            continue
        text_chunks.append(f"## Page {pno}\n\n{txt}\n")

        # 1) 원문 내장 이미지 추출 (로고·장식 소형 이미지 필터링)
        try:
            imgs = page.get_images(full=True)
        except Exception:
            imgs = []
        for img_idx, info in enumerate(imgs, start=1):
            xref = info[0]
            if xref in seen_xrefs:
                continue
            seen_xrefs.add(xref)
            try:
                base = doc.extract_image(xref)
                w, h = int(base.get("width", 0)), int(base.get("height", 0))
                ext = base.get("ext", "png")
                if w < MIN_IMG_WIDTH or h < MIN_IMG_HEIGHT:
                    continue
                aspect = max(w / max(h, 1), h / max(w, 1))
                if aspect > 7.5:  # 얇은 구분선/배너 배제
                    continue
                img_file = out_dir / f"p{pno:02d}_img{img_idx:02d}.{ext}"
                img_file.write_bytes(base["image"])
                saved_embedded.append({
                    "page": pno,
                    "path": str(img_file),
                    "width": w,
                    "height": h,
                })
            except Exception:
                continue

        # 2) 벡터 차트/표가 많은 페이지 스코어링 (증권사 리포트 차트는 상당수가 벡터 드로잉임)
        try:
            drawings = len(page.get_drawings())
        except Exception:
            drawings = 0
        chart_kw = len(re.findall(r"(그림|도표|표\s*\d|Figure|Chart|Exhibit|자료:|Source:)", txt, re.IGNORECASE))
        score = drawings + chart_kw * 25 + len(imgs) * 15
        if drawings >= 25 or chart_kw >= 1:
            candidate_chart_pages.append((score, idx))

    # 상위 핵심 도표 페이지 고해상도 PNG 렌더링 (최대 MAX_PAGE_RENDERS장)
    candidate_chart_pages.sort(key=lambda x: x[0], reverse=True)
    selected_pages = sorted([idx for _, idx in candidate_chart_pages[:MAX_PAGE_RENDERS]])
    saved_page_renders: List[Dict[str, Any]] = []
    for idx in selected_pages:
        pno = idx + 1
        try:
            pix = doc[idx].get_pixmap(dpi=160)
            png_path = out_dir / f"p{pno:02d}_chart_page.png"
            pix.save(str(png_path))
            saved_page_renders.append({
                "page": pno,
                "path": str(png_path),
                "width": pix.width,
                "height": pix.height,
            })
        except Exception:
            continue

    doc.close()

    text_file = out_dir / "extracted_text.md"
    text_file.write_text("\n".join(text_chunks), encoding="utf-8")

    manifest = {
        "pdf_name": pdf_path.name,
        "slug": slug,
        "page_count": page_count,
        "text_file": str(text_file),
        "embedded_images": saved_embedded,
        "chart_page_renders": saved_page_renders,
    }
    manifest_file = out_dir / "manifest.json"
    manifest_file.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")

    if move_to_processed:
        PROCESSED_DIR.mkdir(parents=True, exist_ok=True)
        shutil.move(str(pdf_path), str(PROCESSED_DIR / pdf_path.name))

    return manifest


def check_crop_edges(target: Path, margin_px: int = 3, white_thresh: int = 245) -> List[Dict[str, Any]]:
    """
    크롭된 도표 PNG의 상/하/좌/우 외곽 여백(margin_px)에 어두운 픽셀(그래프 선·텍스트 등)이
    닿아 잘렸는지 검사한다. 잘림이 의심되는 가장자리를 반환한다.
    """
    files = sorted(target.glob("*.png")) if target.is_dir() else [target]
    reports: List[Dict[str, Any]] = []

    for img_path in files:
        if not img_path.is_file():
            continue
        pix = fitz.Pixmap(str(img_path))
        if pix.alpha:
            pix = fitz.Pixmap(fitz.csRGB, pix)
        w, h, n = pix.width, pix.height, pix.n
        samples = pix.samples  # bytes

        def _non_white_ratio(xs: range, ys: range) -> float:
            total = 0
            dark = 0
            for y in ys:
                row_off = y * w * n
                for x in xs:
                    idx = row_off + x * n
                    r, g, b = samples[idx], samples[idx + 1], samples[idx + 2]
                    total += 1
                    if r < white_thresh or g < white_thresh or b < white_thresh:
                        dark += 1
            return (dark / total) if total else 0.0

        m = min(margin_px, max(1, min(w, h) // 10))
        clipped: List[str] = []
        if _non_white_ratio(range(w), range(0, m)) > 0.015:
            clipped.append("TOP")
        if _non_white_ratio(range(w), range(h - m, h)) > 0.015:
            clipped.append("BOTTOM")
        if _non_white_ratio(range(0, m), range(h)) > 0.015:
            clipped.append("LEFT")
        if _non_white_ratio(range(w - m, w), range(h)) > 0.015:
            clipped.append("RIGHT")

        reports.append({
            "file": str(img_path),
            "width": w,
            "height": h,
            "clipped_edges": clipped,
            "status": "REJECT_CLIPPED" if clipped else "OK",
        })
    return reports


def main() -> int:
    parser = argparse.ArgumentParser(description="하이드로젠 인뎁스 PDF 텍스트·도표 추출기")
    parser.add_argument("pdf", nargs="?", help="추출할 단일 PDF 파일 경로")
    parser.add_argument("--scan-inbox", action="store_true", help="인뎁스리포트/inbox/ 폴더의 신규 PDF 일괄 추출")
    parser.add_argument("--check-crops", type=str, help="크롭된 PNG 또는 폴더의 가장자리 잘림 검사")
    args = parser.parse_args()

    if args.check_crops:
        target = Path(args.check_crops).expanduser().resolve()
        results = check_crop_edges(target)
        has_clipped = False
        for item in results:
            if item["clipped_edges"]:
                has_clipped = True
            print(
                f"[CROP_CHECK] {item['status']} | {Path(item['file']).name} "
                f"({item['width']}x{item['height']}) | clipped={item['clipped_edges']}"
            )
        return 2 if has_clipped else 0

    INBOX_DIR.mkdir(parents=True, exist_ok=True)
    PROCESSED_DIR.mkdir(parents=True, exist_ok=True)
    ASSETS_DIR.mkdir(parents=True, exist_ok=True)

    results: List[Dict[str, Any]] = []
    if args.scan_inbox:
        pdfs = sorted(INBOX_DIR.glob("*.pdf"))
        if not pdfs:
            print("[HYDROGEN] No new PDFs in 인뎁스리포트/inbox/")
            return 0
        for p in pdfs:
            res = extract_pdf(p, move_to_processed=True)
            results.append(res)
            print(
                f"[HYDROGEN] Extracted {p.name} | pages={res['page_count']} | "
                f"embedded_imgs={len(res['embedded_images'])} | chart_pages={len(res['chart_page_renders'])}"
            )
    elif args.pdf:
        p = Path(args.pdf).expanduser().resolve()
        res = extract_pdf(p, move_to_processed=False)
        results.append(res)
        print(
            f"[HYDROGEN] Extracted {p.name} | pages={res['page_count']} | "
            f"embedded_imgs={len(res['embedded_images'])} | chart_pages={len(res['chart_page_renders'])}"
        )
    else:
        parser.print_help()
        return 1

    # 최신 추출 큐 요약 저장 (에이전트 즉시 확인용)
    queue_file = INDEPTH_DIR / "latest_hydrogen_queue.json"
    queue_file.write_text(json.dumps(results, ensure_ascii=False, indent=2), encoding="utf-8")
    return 0


if __name__ == "__main__":
    sys.exit(main())
