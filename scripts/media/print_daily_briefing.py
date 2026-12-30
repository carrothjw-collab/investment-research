#!/usr/bin/env python3
"""
매일 생성되는 데일리 종합 코멘트 및 5+1 섹터별 브리핑 Markdown 파일을
A4 인쇄에 최적화된 HTML/PDF로 변환해 연결된 프린터(Brother_DCP_T720DW 등)로 출력한다.
"""

from __future__ import annotations

import argparse
import base64
import datetime
import html
import mimetypes
import os
import re
import subprocess
import sys
from pathlib import Path
from typing import List, Optional, Tuple

WORKDIR = Path(__file__).resolve().parents[2]
CHROME_BIN = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"
DEFAULT_PRINTER = "Brother_DCP_T720DW"
ARCHIVE_DIR = WORKDIR / "scripts" / "logs" / "print_archive"

SECTION_ORDER: List[Tuple[str, str, str]] = [
    ("리서치/종합코멘트", "(%s) CIO · 글로벌 3대 데스크 종합 코멘트.md", "🧠 데일리 종합 코멘트 (CIO & 3대 데스크)"),
    ("리서치/섹터분석/메모리", "(%s) 메모리 데일리 브리핑.md", "💾 섹터 1 · 메모리 · AI 인프라"),
    ("리서치/섹터분석/지주사", "(%s) 지주사 데일리 브리핑.md", "🏛️ 섹터 2 · 지주사 · 지배구조/밸류업"),
    ("리서치/섹터분석/PCB", "(%s) PCB 데일리 브리핑.md", "🧩 섹터 3 · PCB · 반도체 기판"),
    ("리서치/섹터분석/전력기기", "(%s) 전력기기 데일리 브리핑.md", "⚡ 섹터 4 · 전력기기 · 미국 전력망"),
    ("리서치/섹터분석/보안", "(%s) 보안 데일리 브리핑.md", "🛡️ 섹터 5 · 보안 · 미국 안보 정책"),
    ("리서치/섹터분석/신규주도섹터", "(%s) 신규 주도섹터 발굴 브리핑.md", "🔭 섹터 6 · 신규 주도섹터 발굴"),
]


def collect_briefing_files(date_str: str) -> List[Tuple[str, Path]]:
    """해당 날짜(YYYYMMDD)에 존재하는 종합코멘트 및 섹터 브리핑 파일 목록을 순서대로 반환한다."""
    files: List[Tuple[str, Path]] = []
    for folder, pattern, label in SECTION_ORDER:
        candidate = WORKDIR / folder / (pattern % date_str)
        if candidate.is_file():
            files.append((label, candidate))
    return files


def format_inline(text: str, base_dir: Optional[Path] = None) -> str:
    """인라인 Markdown(코드, 링크, 볼드, 이탤릭, 취소선, 줄바꿈)을 HTML로 변환한다."""
    # <a id="..."></a> 앵커 제거
    text = re.sub(r"<a\s+[^>]*>\s*</a>", "", text, flags=re.IGNORECASE)

    # <br> / <br /> 보존
    text = re.sub(r"<br\s*/?>", "\x00BR\x00", text, flags=re.IGNORECASE)

    # 이스케이프된 파이프·달러·별표 복원
    text = text.replace(r"\|", "|").replace(r"\$", "$").replace(r"\*", "\x00STAR\x00")

    # 인라인 코드 보호
    code_tokens: List[str] = []

    def _save_code(match: re.Match) -> str:
        code_tokens.append(f"<code>{html.escape(match.group(1))}</code>")
        return f"\x00CODE{len(code_tokens) - 1}\x00"

    text = re.sub(r"`([^`]+)`", _save_code, text)

    # 인라인 이미지 ![alt](src) 보호
    img_tokens: List[str] = []

    def _save_img(match: re.Match) -> str:
        alt = match.group(1)
        src = _resolve_img_src(match.group(2), base_dir=base_dir)
        img_tokens.append(
            f'<img src="{html.escape(src, quote=True)}" alt="{html.escape(alt, quote=True)}" class="inline-img" />'
        )
        return f"\x00IMG{len(img_tokens) - 1}\x00"

    text = re.sub(r"!\[([^\]]*)\]\(([^)]+)\)", _save_img, text)

    # 링크 [label](url) -> 인쇄용 깔끔한 강조 링크 (URL 생략)
    link_tokens: List[str] = []

    def _save_link(match: re.Match) -> str:
        label = match.group(1)
        url = match.group(2)
        link_tokens.append(
            f'<a href="{html.escape(url, quote=True)}" class="doc-link">{html.escape(label)}</a>'
        )
        return f"\x00LINK{len(link_tokens) - 1}\x00"

    text = re.sub(r"\[([^\]]+)\]\(((?:[^()]|\([^()]*\))+)\)", _save_link, text)

    # 인라인 HTML 색상 강조(<mark>, <span style=...>) 보존 (3색 Delta 가독성)
    span_tokens: List[str] = []

    def _save_span(match: re.Match) -> str:
        span_tokens.append(match.group(0))
        return f"\x00SPAN{len(span_tokens) - 1}\x00"

    text = re.sub(
        r'<span\s+style="[^"]*"[^>]*>.*?</span>|<mark(?:\s+[^>]*)?>.*?</mark>',
        _save_span,
        text,
        flags=re.IGNORECASE,
    )

    # HTML 이스케이프
    text = html.escape(text)

    # 볼드 + 이탤릭, 볼드, 이탤릭
    text = re.sub(r"\*\*\*([^*]+)\*\*\*", r"<strong><em>\1</em></strong>", text)
    text = re.sub(r"\*\*([^*]+)\*\*", r"<strong>\1</strong>", text)
    text = re.sub(r"(?<!\*)\*([^*]+)\*(?!\*)", r"<em>\1</em>", text)

    # 토큰 복원
    for i, tok in enumerate(span_tokens):
        text = text.replace(f"\x00SPAN{i}\x00", tok)
    for i, tok in enumerate(img_tokens):
        text = text.replace(f"\x00IMG{i}\x00", tok)
    for i, tok in enumerate(link_tokens):
        text = text.replace(f"\x00LINK{i}\x00", tok)
    for i, tok in enumerate(code_tokens):
        text = text.replace(f"\x00CODE{i}\x00", tok)
    text = text.replace("\x00STAR\x00", "*")
    text = text.replace("\x00BR\x00", "<br />")

    return text


def _resolve_img_src(raw_src: str, base_dir: Optional[Path] = None) -> str:
    """로컬 이미지 경로를 data URI로 인라인 임베딩해 Chrome PDF 렌더링 시 누락을 방지한다."""
    src = raw_src.strip()
    if src.startswith(("http://", "https://", "data:")):
        return src
    if src.startswith("file://"):
        from urllib.parse import unquote
        src = unquote(src[len("file://"):])
    # 구 폴더명(record to text) 자동 폴백
    if "/record to text/" in src:
        src = src.replace("/record to text/", "/investment-research/")
    p = Path(src)
    if not p.is_absolute():
        candidates: List[Path] = []
        if base_dir is not None:
            candidates.append(base_dir / p)
        candidates.append(WORKDIR / p)
        p = next((c for c in candidates if c.is_file()), candidates[0])
    if p.is_file():
        mime, _ = mimetypes.guess_type(str(p))
        mime = mime or "image/png"
        b64 = base64.b64encode(p.read_bytes()).decode("ascii")
        return f"data:{mime};base64,{b64}"
    return raw_src


def parse_table_alignment(sep_line: str) -> List[str]:
    cells = [c.strip() for c in sep_line.strip().strip("|").split("|")]
    aligns: List[str] = []
    for c in cells:
        if c.startswith(":") and c.endswith(":"):
            aligns.append("center")
        elif c.endswith(":"):
            aligns.append("right")
        else:
            aligns.append("left")
    return aligns


def split_table_row(line: str) -> List[str]:
    raw = line.strip()
    if raw.startswith("|"):
        raw = raw[1:]
    if raw.endswith("|"):
        raw = raw[:-1]
    return [c.strip() for c in re.split(r"(?<!\\)\|", raw)]


def markdown_to_html(md_text: str, base_dir: Optional[Path] = None) -> str:
    """GFM 스타일 브리핑 Markdown을 인쇄용 HTML 본문으로 변환한다."""
    lines = md_text.splitlines()
    out: List[str] = []
    i = 0
    n = len(lines)

    while i < n:
        line = lines[i]
        stripped = line.strip()

        # 빈 줄 또는 단독 HTML 앵커 (<a id="..."></a>)
        if not stripped or re.fullmatch(r"<a\s+[^>]*>\s*</a>", stripped, flags=re.IGNORECASE):
            i += 1
            continue

        # 수평선
        if re.match(r"^[-*_]{3,}$", stripped):
            out.append("<hr />")
            i += 1
            continue

        # 단독 이미지 (![caption](path))
        img_match = re.fullmatch(r"!\[([^\]]*)\]\(([^)]+)\)", stripped)
        if img_match:
            alt = img_match.group(1).strip()
            src = _resolve_img_src(img_match.group(2), base_dir=base_dir)
            caption_html = f"<figcaption>{format_inline(alt, base_dir=base_dir)}</figcaption>" if alt else ""
            out.append(
                f'<figure class="chart-figure">'
                f'<img src="{html.escape(src, quote=True)}" alt="{html.escape(alt, quote=True)}" />'
                f"{caption_html}"
                f"</figure>"
            )
            i += 1
            continue

        # 제목 (# ~ ######)
        heading_match = re.match(r"^(#{1,6})\s+(.+)$", stripped)
        if heading_match:
            level = min(len(heading_match.group(1)), 4)
            title_html = format_inline(heading_match.group(2), base_dir=base_dir)
            out.append(f"<h{level}>{title_html}</h{level}>")
            i += 1
            continue

        # 인용구 / 콜아웃 (> ...)
        if stripped.startswith(">"):
            quote_lines: List[str] = []
            while i < n and lines[i].strip().startswith(">"):
                qline = re.sub(r"^>\s?", "", lines[i].strip())
                quote_lines.append(qline)
                i += 1
            first = quote_lines[0] if quote_lines else ""
            callout_cls = "callout"
            if first.startswith("⚡"):
                callout_cls += " callout-blue"
            elif first.startswith("📌"):
                callout_cls += " callout-gray"
            elif first.startswith("💡"):
                callout_cls += " callout-amber"

            inner_html = markdown_to_html("\n".join(quote_lines), base_dir=base_dir)
            out.append(f'<div class="{callout_cls}">{inner_html}</div>')
            continue

        # GFM 표 (| ... |)
        if (
            "|" in stripped
            and i + 1 < n
            and re.match(r"^\|?[\s:\-|]+\|[\s:\-|]*$", lines[i + 1].strip())
            and "-" in lines[i + 1]
        ):
            headers = split_table_row(lines[i])
            aligns = parse_table_alignment(lines[i + 1])
            i += 2
            rows: List[List[str]] = []
            while i < n and "|" in lines[i].strip() and lines[i].strip():
                rows.append(split_table_row(lines[i]))
                i += 1

            table_cls = ""
            if len(headers) >= 9:
                table_cls = ' class="xwide-table"'
            elif len(headers) >= 7:
                table_cls = ' class="wide-table"'
            table_parts = [f'<div class="table-wrap"><table{table_cls}><thead><tr>']
            for idx, h in enumerate(headers):
                al = aligns[idx] if idx < len(aligns) else "left"
                table_parts.append(f'<th style="text-align:{al}">{format_inline(h, base_dir=base_dir)}</th>')
            table_parts.append("</tr></thead><tbody>")
            for row in rows:
                table_parts.append("<tr>")
                for idx in range(len(headers)):
                    cell = row[idx] if idx < len(row) else ""
                    al = aligns[idx] if idx < len(aligns) else "left"
                    table_parts.append(f'<td style="text-align:{al}">{format_inline(cell, base_dir=base_dir)}</td>')
                table_parts.append("</tr>")
            table_parts.append("</tbody></table></div>")
            out.append("".join(table_parts))
            continue

        # 리스트 (- / * / 1.)
        ul_match = re.match(r"^(\s*)[-*]\s+(.+)$", line)
        ol_match = re.match(r"^(\s*)\d+\.\s+(.+)$", line)
        if ul_match or ol_match:
            is_ordered = bool(ol_match)
            tag = "ol" if is_ordered else "ul"
            items: List[Tuple[int, str]] = []
            while i < n:
                cur = lines[i]
                m = re.match(r"^(\s*)(?:[-*]|\d+\.)\s+(.+)$", cur)
                if not m:
                    break
                indent = len(m.group(1))
                items.append((indent, m.group(2)))
                i += 1

            list_parts = [f"<{tag}>"]
            base_indent = items[0][0] if items else 0
            in_sub = False
            for indent, content in items:
                if indent > base_indent and not in_sub:
                    list_parts.append("<ul>")
                    in_sub = True
                elif indent <= base_indent and in_sub:
                    list_parts.append("</ul>")
                    in_sub = False
                list_parts.append(f"<li>{format_inline(content, base_dir=base_dir)}</li>")
            if in_sub:
                list_parts.append("</ul>")
            list_parts.append(f"</{tag}>")
            out.append("".join(list_parts))
            continue

        # 일반 문단
        para_lines: List[str] = []
        while i < n:
            cur = lines[i].strip()
            if (
                not cur
                or re.fullmatch(r"<a\s+[^>]*>\s*</a>", cur, flags=re.IGNORECASE)
                or re.fullmatch(r"!\[([^\]]*)\]\(([^)]+)\)", cur)
                or cur.startswith("#")
                or cur.startswith(">")
                or re.match(r"^[-*_]{3,}$", cur)
                or re.match(r"^(\s*)(?:[-*]|\d+\.)\s+", lines[i])
                or (
                    "|" in cur
                    and i + 1 < n
                    and re.match(r"^\|?[\s:\-|]+\|[\s:\-|]*$", lines[i + 1].strip())
                )
            ):
                break
            para_lines.append(cur)
            i += 1
        out.append(f"<p>{format_inline(' '.join(para_lines), base_dir=base_dir)}</p>")

    return "\n".join(out)


def build_print_html(
    date_str: str,
    files: List[Tuple[str, Path]],
    doc_title: Optional[str] = None,
    footer_title: Optional[str] = None,
    landscape: bool = False,
) -> str:
    formatted_date = f"{date_str[:4]}-{date_str[4:6]}-{date_str[6:8]}"
    page_title = doc_title or f"{formatted_date} 데일리 · 섹터 브리핑"
    footer_label = (footer_title or f"{formatted_date} 데일리 · 5+1 섹터 브리핑").replace('"', "'")
    page_orientation = "landscape" if landscape else "portrait"
    chart_max_h = "112mm" if landscape else "155mm"
    sections_html: List[str] = []

    for idx, (label, path) in enumerate(files):
        raw_md = path.read_text(encoding="utf-8")
        body_html = markdown_to_html(raw_md, base_dir=path.parent)
        page_break_cls = "doc-section" if idx == 0 else "doc-section page-break"
        sections_html.append(
            f"""
            <section class="{page_break_cls}">
              <div class="section-banner">
                <span class="banner-badge">{html.escape(label)}</span>
                <span class="banner-date">{formatted_date} · {html.escape(path.name)}</span>
              </div>
              {body_html}
            </section>
            """
        )

    return f"""<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8" />
<title>{html.escape(page_title)}</title>
<style>
  @page {{
    size: A4 {page_orientation};
    margin: 13mm 12mm 15mm 12mm;
    @bottom-left {{
      content: "{footer_label}";
      font-family: "Apple SD Gothic Neo", "Malgun Gothic", sans-serif;
      font-size: 7.5pt;
      color: #64748b;
    }}
    @bottom-right {{
      content: counter(page) " / " counter(pages);
      font-family: "Apple SD Gothic Neo", "Malgun Gothic", sans-serif;
      font-size: 7.5pt;
      color: #64748b;
    }}
  }}

  * {{
    box-sizing: border-box;
  }}

  body {{
    font-family: "Apple SD Gothic Neo", "Pretendard", "Noto Sans KR", "Malgun Gothic", sans-serif;
    font-size: 8.8pt;
    line-height: 1.48;
    color: #0f172a;
    margin: 0;
    padding: 0;
    -webkit-print-color-adjust: exact;
    print-color-adjust: exact;
  }}

  .page-break {{
    page-break-before: always;
    break-before: page;
  }}

  .section-banner {{
    display: flex;
    justify-content: space-between;
    align-items: center;
    border-bottom: 2px solid #1e3a8a;
    padding-bottom: 4px;
    margin-bottom: 8px;
  }}

  .banner-badge {{
    font-size: 9pt;
    font-weight: 700;
    color: #1e3a8a;
    letter-spacing: -0.01em;
  }}

  .banner-date {{
    font-size: 7.5pt;
    color: #64748b;
  }}

  h1 {{
    font-size: 13.5pt;
    font-weight: 800;
    color: #0f172a;
    margin: 6px 0 8px 0;
    line-height: 1.3;
    page-break-after: avoid;
  }}

  h2 {{
    font-size: 10.8pt;
    font-weight: 700;
    color: #1e3a8a;
    border-left: 3.5px solid #2563eb;
    padding-left: 7px;
    margin: 12px 0 6px 0;
    page-break-after: avoid;
  }}

  h3 {{
    font-size: 9.5pt;
    font-weight: 700;
    color: #1e293b;
    margin: 9px 0 4px 0;
    page-break-after: avoid;
  }}

  h4 {{
    font-size: 9pt;
    font-weight: 700;
    color: #334155;
    margin: 7px 0 3px 0;
    page-break-after: avoid;
  }}

  p {{
    margin: 3px 0 6px 0;
  }}

  hr {{
    border: none;
    border-top: 1px solid #cbd5e1;
    margin: 8px 0;
  }}

  ul, ol {{
    margin: 3px 0 6px 0;
    padding-left: 16px;
  }}

  li {{
    margin-bottom: 2.5px;
  }}

  li > ul {{
    margin-top: 2px;
    margin-bottom: 2px;
  }}

  code {{
    font-family: "SF Mono", "Menlo", monospace;
    font-size: 8pt;
    background: #f1f5f9;
    color: #0f172a;
    padding: 0.5px 3px;
    border-radius: 3px;
  }}

  .doc-link {{
    color: #1d4ed8;
    text-decoration: none;
    font-weight: 600;
  }}

  .callout {{
    background: #f8fafc;
    border: 1px solid #cbd5e1;
    border-left: 4px solid #64748b;
    border-radius: 4px;
    padding: 6px 10px;
    margin: 6px 0 8px 0;
    page-break-inside: avoid;
  }}

  .callout-blue {{
    background: #eff6ff;
    border-color: #bfdbfe;
    border-left-color: #2563eb;
  }}

  .callout-gray {{
    background: #f8fafc;
    border-color: #e2e8f0;
    border-left-color: #475569;
  }}

  .callout-amber {{
    background: #fffbeb;
    border-color: #fde68a;
    border-left-color: #d97706;
  }}

  .callout p:last-child,
  .callout ul:last-child,
  .callout ol:last-child {{
    margin-bottom: 0;
  }}

  .table-wrap {{
    margin: 5px 0 8px 0;
  }}

  table {{
    width: 100%;
    border-collapse: collapse;
    font-size: 7.8pt;
    line-height: 1.36;
    table-layout: auto;
  }}

  table.wide-table {{
    font-size: 6.9pt;
    line-height: 1.3;
  }}

  table.xwide-table {{
    font-size: 5.9pt;
    line-height: 1.24;
  }}

  thead {{
    display: table-header-group;
  }}

  tr {{
    page-break-inside: avoid;
    break-inside: avoid;
  }}

  th {{
    background: #1e293b;
    color: #ffffff;
    font-weight: 700;
    padding: 4px 5px;
    border: 1px solid #1e293b;
    white-space: normal;
    word-break: keep-all;
    overflow-wrap: break-word;
  }}

  th code {{
    background: rgba(255, 255, 255, 0.16);
    color: #ffffff;
    padding: 0 2px;
  }}

  td {{
    padding: 3.5px 5px;
    border: 1px solid #cbd5e1;
    vertical-align: top;
    word-break: keep-all;
    overflow-wrap: anywhere;
  }}

  table.wide-table th,
  table.wide-table td {{
    padding: 3px 3.5px;
  }}

  table.xwide-table th,
  table.xwide-table td {{
    padding: 2px 2px;
  }}

  table.xwide-table code {{
    font-size: 5.7pt;
    padding: 0 1.5px;
    white-space: nowrap;
  }}

  tbody tr:nth-child(even) td {{
    background: #f8fafc;
  }}

  .chart-figure {{
    margin: 8px 0 10px 0;
    padding: 6px;
    border: 1px solid #cbd5e1;
    border-radius: 4px;
    background: #ffffff;
    text-align: center;
    page-break-inside: avoid;
    break-inside: avoid;
  }}

  .chart-figure img {{
    display: block;
    margin: 0 auto;
    max-width: 100%;
    max-height: {chart_max_h};
    width: auto;
    height: auto;
    object-fit: contain;
  }}

  .chart-figure figcaption {{
    margin-top: 5px;
    font-size: 7.4pt;
    color: #475569;
    line-height: 1.35;
    text-align: left;
    border-top: 1px solid #e2e8f0;
    padding-top: 4px;
  }}

  .inline-img {{
    max-width: 100%;
    height: auto;
  }}
</style>
</head>
<body>
{''.join(sections_html)}
</body>
</html>
"""


def render_pdf(html_path: Path, pdf_path: Path) -> None:
    if not Path(CHROME_BIN).is_file():
        raise FileNotFoundError(f"Google Chrome binary not found at {CHROME_BIN}")

    cmd = [
        CHROME_BIN,
        "--headless=new",
        "--disable-gpu",
        "--no-sandbox",
        "--no-pdf-header-footer",
        "--user-data-dir=/tmp/chrome-print-profile",
        f"--print-to-pdf={pdf_path}",
        html_path.resolve().as_uri(),
    ]
    res = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
    if res.returncode != 0 or not pdf_path.is_file() or pdf_path.stat().st_size == 0:
        raise RuntimeError(f"Chrome PDF render failed: {res.stderr or res.stdout}")


def send_to_printer(pdf_path: Path, printer: Optional[str], duplex: bool) -> str:
    cmd = ["lp"]
    if printer:
        cmd.extend(["-d", printer])
    cmd.extend(["-o", "media=A4", "-o", "fit-to-page"])
    if duplex:
        cmd.extend(["-o", "sides=two-sided-long-edge"])
    cmd.extend(["-t", pdf_path.stem, str(pdf_path)])

    res = subprocess.run(cmd, capture_output=True, text=True, timeout=30)
    if res.returncode != 0:
        raise RuntimeError(f"lp failed: {res.stderr or res.stdout}")
    return res.stdout.strip()


def main() -> int:
    parser = argparse.ArgumentParser(description="데일리·섹터 브리핑 및 지정 Markdown A4 PDF 생성·프린트 출력")
    parser.add_argument("--date", default=datetime.datetime.now().strftime("%Y%m%d"), help="기준일 YYYYMMDD")
    parser.add_argument("--files", nargs="+", help="직접 인쇄할 Markdown 파일 경로 목록 (파일별 개별 PDF/인쇄 잡 생성)")
    parser.add_argument("--printer", default=DEFAULT_PRINTER, help="CUPS 프린터 이름")
    parser.add_argument("--no-duplex", action="store_true", help="단면 인쇄 강제")
    parser.add_argument("--landscape", action="store_true", help="A4 가로(landscape) 인쇄 — 초광폭 표·밸류체인 지도에 권장")
    parser.add_argument("--out", help="단일 PDF 출력 경로 직접 지정 (생략 시 print_archive/ 저장)")
    parser.add_argument("--dry-run", action="store_true", help="PDF만 생성하고 프린터 전송은 생략")
    args = parser.parse_args()

    ARCHIVE_DIR.mkdir(parents=True, exist_ok=True)

    if args.files:
        for raw_path in args.files:
            p = Path(raw_path)
            if not p.is_absolute():
                p = WORKDIR / p
            if not p.is_file():
                print(f"[PRINT] File not found: {p}", file=sys.stderr)
                return 1

            m_date = re.search(r"\((\d{8})\)", p.name)
            file_date = m_date.group(1) if m_date else args.date
            stem = p.stem
            safe_stem = re.sub(r"[\\/:*?\"<>|]+", "_", stem)
            html_path = ARCHIVE_DIR / f"{safe_stem}_인쇄본.html"
            if args.out and len(args.files) == 1:
                pdf_path = Path(args.out).expanduser()
                if not pdf_path.is_absolute():
                    pdf_path = WORKDIR / pdf_path
                pdf_path.parent.mkdir(parents=True, exist_ok=True)
            else:
                pdf_path = ARCHIVE_DIR / f"{safe_stem}_인쇄본.pdf"

            html_content = build_print_html(
                file_date,
                [(f"📄 {stem}", p)],
                doc_title=stem,
                footer_title=stem,
                landscape=args.landscape,
            )
            html_path.write_text(html_content, encoding="utf-8")
            render_pdf(html_path, pdf_path)
            print(f"[PRINT] Generated PDF: {pdf_path}")

            if args.dry_run:
                print(f"[PRINT] Dry-run mode: skipped sending {pdf_path.name} to printer.")
            else:
                lp_out = send_to_printer(pdf_path, args.printer, duplex=not args.no_duplex)
                print(f"[PRINT] Sent {pdf_path.name} to {args.printer}: {lp_out}")
        return 0

    files = collect_briefing_files(args.date)
    if not files:
        print(f"[PRINT] No briefing files found for {args.date}.", file=sys.stderr)
        return 1

    html_path = ARCHIVE_DIR / f"({args.date}) 데일리_섹터_브리핑_인쇄본.html"
    pdf_path = ARCHIVE_DIR / f"({args.date}) 데일리_섹터_브리핑_인쇄본.pdf"

    html_content = build_print_html(args.date, files)
    html_path.write_text(html_content, encoding="utf-8")
    render_pdf(html_path, pdf_path)

    print(f"[PRINT] Generated PDF ({len(files)} sections): {pdf_path}")
    if args.dry_run:
        print("[PRINT] Dry-run mode: skipped sending to printer.")
        return 0

    lp_out = send_to_printer(pdf_path, args.printer, duplex=not args.no_duplex)
    print(f"[PRINT] Sent to {args.printer}: {lp_out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
