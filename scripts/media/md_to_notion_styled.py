#!/usr/bin/env python3
"""로컬 마크다운 리포트를 Notion 배경색 스타일 마크다운으로 변환.

신호등 이모지(🟢/🟡/🔴)만으로 상태를 구분하지 않고, Notion 네이티브 배경색
(green_bg / yellow_bg / red_bg / blue_bg / gray_bg)을 콜아웃·상태표 셀(<td>)·인라인 <span>에 적용함.
일반 수치/재무표는 파이프 테이블로 유지해 무지개 문서를 방지함.
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

ALLOWED_TABLE_TAG_RE = re.compile(
    r"</?(?:table|tr|th|td|b|i|u|s|code|span)(?:\s[^>]*)?>|<br\s*/?>"
)


def _strip_h1(lines: list[str]) -> list[str]:
    if lines and lines[0].startswith("# "):
        lines = lines[1:]
        while lines and lines[0].strip() == "":
            lines = lines[1:]
    return lines


def _replace_rel_links(text: str) -> str:
    return re.sub(
        r"(?<!!)\[([^\]]+)\]\((?!https?://)([^)]+)\)",
        lambda m: m.group(1),
        text,
    )


def _classify_callout(raw_lines: list[str]) -> tuple[str, str]:
    first = raw_lines[0] if raw_lines else ""
    joined = " ".join(raw_lines)
    if re.search(r"^\*\*\d+장\s*정리", first) or re.search(r"^\d+장\s*정리", first):
        return "💡", "gray_bg"
    if "메타 정보" in first:
        return "📌", "gray_bg"
    if "변경 현황" in first or "3색 Delta" in first:
        if "🟢 신규 0건" in joined and "🟡 수정 0건" in joined and "🔴 주의 0건" in joined:
            return "📋", "gray_bg"
        if re.search(r"🔴 주의 [1-9]", joined):
            return "🚨", "red_bg"
        if re.search(r"🟡 수정 [1-9]", joined):
            return "✏️", "yellow_bg"
        return "➕", "green_bg"
    if "🟢 [신규" in first:
        return "➕", "green_bg"
    if "🟡 [수정" in first:
        return "✏️", "yellow_bg"
    if "🔴 [주의" in first:
        return "🚨", "red_bg"
    if "60초" in joined and "Pre-Trade Gate" in joined:
        if "1군 코어" in joined:
            return "🛡️", "green_bg"
        if "2군 명품" in joined:
            return "🛡️", "blue_bg"
        if "3군 조건부" in joined:
            return "🛡️", "yellow_bg"
        if "4군 회피" in joined:
            return "🛡️", "red_bg"
        return "🛡️", "blue_bg"
    if "직관적 3줄 실행 박스" in first or "직관적 3줄 실행 박스" in joined:
        return "⚡", "gray_bg"
    if any(k in first for k in ("Kill-Switch", "체제 변화 경고", "⚠️", "경고", "함정", "레드팀")):
        return "⚠️", "red_bg"
    if "⚠️" in joined or "체제 변화 경고" in joined:
        return "⚠️", "red_bg"
    if any(k in first for k in ("개별 노트 미등록", "참고", "※")):
        return "📌", "gray_bg"
    return "💡", "blue_bg"


def _render_callout(raw_lines: list[str]) -> list[str]:
    stripped = [re.sub(r"^>\s?", "", ln) for ln in raw_lines]
    while stripped and stripped[0].strip() == "":
        stripped.pop(0)
    while stripped and stripped[-1].strip() == "":
        stripped.pop()
    if not stripped:
        return []
    icon, color = _classify_callout(stripped)
    out = [f'<callout icon="{icon}" color="{color}">']
    first = stripped[0]
    out.append(first)
    if len(stripped) > 1:
        rest = stripped[1:]
        # Ensure blank line before list items right after title line
        if rest[0].strip() != "" and re.match(r"^[-*]\s+", rest[0]):
            out.append("")
        for ln in rest:
            out.append(ln)
    # Trim trailing blank lines just inside closing tag
    while out[-1].strip() == "" and len(out) > 1:
        out.pop()
    out.append("</callout>")
    return out


def _escape_html_text(s: str) -> str:
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _md_inline_to_notion_html(cell: str) -> str:
    # Protect inline code spans first
    code_tokens: list[str] = []

    def _save_code(m: re.Match[str]) -> str:
        idx = len(code_tokens)
        code_tokens.append(f"<code>{_escape_html_text(m.group(1))}</code>")
        return f"\x00CODE{idx}\x00"

    s = re.sub(r"`([^`]+)`", _save_code, cell.strip())
    # Escape raw HTML chars in remaining text
    s = _escape_html_text(s)
    # Convert bold/italic (bold before italic)
    s = re.sub(r"\*\*([^*]+)\*\*", r"<b>\1</b>", s)
    s = re.sub(r"(?<!\*)\*([^*]+)\*(?!\*)", r"<i>\1</i>", s)
    # Restore code tokens
    for i, tok in enumerate(code_tokens):
        s = s.replace(f"\x00CODE{i}\x00", tok)
    return s


def _plain_text(cell: str) -> str:
    s = re.sub(r"`([^`]+)`", r"\1", cell)
    s = re.sub(r"\*\*|\*", "", s)
    return s.strip()


def _cell_color_and_html(raw_cell: str, header_name: str, is_header: bool = False) -> tuple[str | None, str]:
    if is_header:
        return None, _md_inline_to_notion_html(raw_cell)

    plain = _plain_text(raw_cell)
    hdr = _plain_text(header_name)
    is_status_col = any(
        k in hdr
        for k in ("신호", "판정", "적합", "국면", "등급", "상태", "비고", "행동", "대응", "시사점", "결과", "전략")
    )

    # Wrap clean status labels without redundant backtick pill inside colored cell
    def _clean_status(raw: str) -> str:
        if len(_plain_text(raw)) <= 24 and "$" not in raw:
            raw = raw.replace("`", "")
        return _md_inline_to_notion_html(raw)

    # Exact standalone traffic lights -> Korean label + bg color
    if plain == "🟢":
        return "green_bg", "<b>안전</b>"
    if plain == "🟡":
        return "yellow_bg", "<b>주의</b>"
    if plain == "🔴":
        return "red_bg", "<b>경계</b>"

    # Explicit emoji status phrases
    for emoji, default_label, color in (
        ("🟢", "안전", "green_bg"),
        ("🟡", "주의", "yellow_bg"),
        ("🔴", "경계", "red_bg"),
    ):
        if emoji in plain:
            cleaned = re.sub(rf"{emoji}\s*", "", raw_cell).replace("``", "").strip()
            cleaned = re.sub(r"^\*{2,}\s*\*{2,}", "", cleaned).strip()
            cleaned_plain = _plain_text(cleaned)
            if not cleaned_plain:
                return color, f"<b>{default_label}</b>"
            # If only a parenthetical italic note remains (e.g. "*(추적)*"), prepend the default label
            if re.fullmatch(r"\*[^*]+\*", cleaned) or cleaned_plain.startswith("("):
                return color, f"<b>{default_label}</b> " + _clean_status(cleaned)
            return color, _clean_status(cleaned)

    # Checkmark / warning / cross thesis cells
    if "✅ 주력 부합" in plain or ("✅" in plain and "부합" in plain):
        cleaned = re.sub(r"✅\s*", "", raw_cell).strip()
        return "green_bg", _clean_status(cleaned)
    if "⚠️ 조건부 부합" in plain or ("⚠️" in plain and "부합" in plain):
        cleaned = re.sub(r"⚠️\s*", "", raw_cell).strip()
        return "yellow_bg", _clean_status(cleaned)
    if "❌ 미부합" in plain or ("❌" in plain and "미부합" in plain):
        cleaned = re.sub(r"❌\s*", "", raw_cell).strip()
        return "gray_bg", _clean_status(cleaned)

        # Action / regime / decision cells (only in status-like columns or short exact cells)
    if is_status_col or len(plain) <= 32:
        if any(k in plain for k in ("Kill-Switch", "불성립", "즉시 철회", "무기한 보류", "즉시 50%", "회피", "손절", "전량 철회", "진입 취소")):
            if "미발동" not in plain and "발동 시" not in plain:
                return "red_bg", _md_inline_to_notion_html(raw_cell)
        if any(k in plain for k in ("Best Risk/Reward", "역사적 기회", "적극 매수", "최적 안전마진", "핵심 진입선", "핵심 비중 완성", "1차 탐색 진입선", "1차 탐색", "통과 지점", "분할 완성", "적극 검토", "강함 (")):
            return "green_bg", _md_inline_to_notion_html(raw_cell)
        if any(k in plain for k in ("목표 달성", "Base 달성", "분할 익절")):
            return "blue_bg", _md_inline_to_notion_html(raw_cell)
        if any(k in plain for k in ("추격 금지", "추격 보류", "진입 불가", "아직 비쌈", "절반 축소", "하방 경계", "1차 분할")):
            if "1차 분할" in plain:
                return "green_bg", _md_inline_to_notion_html(raw_cell)
            if "진입 불가" in plain:
                return "gray_bg", _md_inline_to_notion_html(raw_cell)
            return "yellow_bg", _md_inline_to_notion_html(raw_cell)
        if is_status_col and len(plain) <= 22:
            if plain in ("부합", "정합", "안전", "통과", "유리", "강함", "매수", "편입"):
                return "green_bg", _md_inline_to_notion_html(raw_cell)
            if plain in ("대기", "관찰", "주의", "경계", "부분", "제한적", "조건부"):
                return "yellow_bg", _md_inline_to_notion_html(raw_cell)
            if plain in ("반증", "위험", "철회", "중단", "매도", "취약"):
                return "red_bg", _md_inline_to_notion_html(raw_cell)

    return None, _md_inline_to_notion_html(raw_cell)


def _split_pipe_row(line: str) -> list[str]:
    s = line.strip()
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|"):
        s = s[:-1]
    return [c.strip() for c in s.split("|")]


def _is_separator_row(line: str) -> bool:
    s = line.strip()
    if not s.startswith("|") or "-" not in s:
        return False
    cells = _split_pipe_row(s)
    return all(re.fullmatch(r":?-+:?", c.replace(" ", "")) for c in cells if c != "")


def _should_style_table(header: list[str], rows: list[list[str]]) -> bool:
    strong_keywords = (
        "🟢",
        "🟡",
        "🔴",
        "✅ 주력 부합",
        "⚠️ 조건부 부합",
        "❌ 미부합",
        "Best Risk/Reward",
        "역사적 기회",
        "적극 매수",
        "최적 안전마진",
        "1차 탐색 진입선",
        "핵심 진입선",
        "핵심 비중 완성",
        "추격 금지",
        "추격 보류",
        "목표 달성",
        "분할 익절",
        "Kill-Switch",
        "불성립",
        "즉시 철회",
        "전량 철회",
        "진입 취소",
        "절반 축소",
        "추격 보류",
        "진입 불가",
        "분할 완성",
        "적극 검토",
        "하방 경계",
    )
    hits = 0
    for row in rows:
        for cell in row:
            plain = _plain_text(cell)
            if any(k in plain for k in strong_keywords):
                hits += 1
    return hits >= 1


def _render_styled_table(header: list[str], rows: list[list[str]]) -> list[str]:
    out = ['<table fit-page-width="true" header-row="true">']
    out.append("<tr>")
    for h in header:
        out.append(f"<th>{_md_inline_to_notion_html(h)}</th>")
    out.append("</tr>")
    for row in rows:
        # Pad row length to match header
        padded = row + [""] * max(0, len(header) - len(row))
        out.append("<tr>")
        for idx, cell in enumerate(padded[: len(header)]):
            hname = header[idx] if idx < len(header) else ""
            color, html = _cell_color_and_html(cell, hname, is_header=False)
            if color:
                out.append(f'<td color="{color}">{html}</td>')
            else:
                out.append(f"<td>{html}</td>")
        out.append("</tr>")
    out.append("</table>")
    return out


def _style_inline_signals(line: str) -> str:
    # Skip lines inside tags or code fences
    if line.lstrip().startswith("<") or line.lstrip().startswith("|"):
        return line

    # Replace explicit 3-color delta tags
    line = re.sub(
        r"🟢\s*\[신규\s*·\s*([^\]]+)\]",
        r'<span color="green_bg"><b>[신규 · \1]</b></span>',
        line,
    )
    line = re.sub(
        r"🟡\s*\[수정\s*·\s*([^\]]+)\]",
        r'<span color="yellow_bg"><b>[수정 · \1]</b></span>',
        line,
    )
    line = re.sub(
        r"🔴\s*\[주의\s*·\s*([^\]]+)\]",
        r'<span color="red_bg"><b>[주의 · \1]</b></span>',
        line,
    )
    # Replace standalone traffic lights inside backticks-protected segments
    code_tokens: list[str] = []

    def _save_code(m: re.Match[str]) -> str:
        idx = len(code_tokens)
        code_tokens.append(m.group(0))
        return f"\x00C{idx}\x00"

    s = re.sub(r"`[^`]*`", _save_code, line)
    s = re.sub(r"🟢\s*(안전|양호|부합|정합|통과)", r'<span color="green_bg"><b>\1</b></span>', s)
    s = re.sub(r"🟡\s*(주의|경계|제한적|보류|대기)", r'<span color="yellow_bg"><b>\1</b></span>', s)
    s = re.sub(r"🔴\s*(경계|위험|반증|훼손|발동|치명)", r'<span color="red_bg"><b>\1</b></span>', s)
    for i, tok in enumerate(code_tokens):
        s = s.replace(f"\x00C{i}\x00", tok)
    return s


def _escape_dollars_outside_code(text: str) -> str:
    # Protect fenced code blocks, HTML <code>...</code>, and markdown backtick spans
    tokens: list[str] = []

    def _save(m: re.Match[str]) -> str:
        idx = len(tokens)
        tokens.append(m.group(0))
        return f"\x00DOL{idx}\x00"

    s = re.sub(r"```.*?```", _save, text, flags=re.S)
    s = re.sub(r"<code>.*?</code>", _save, s, flags=re.S)
    s = re.sub(r"`[^`]*`", _save, s)
    s = re.sub(r"(?<!\\)\$", r"\\$", s)
    for idx, tok in enumerate(tokens):
        s = s.replace(f"\x00DOL{idx}\x00", tok)
    return s


def convert_markdown(
    text: str,
    folder: str,
    keep_h1: bool = False,
    image_map: dict[str, str] | None = None,
) -> str:
    image_map = image_map or {}
    lines = text.splitlines()
    if not keep_h1:
        lines = _strip_h1(lines)

    out: list[str] = []
    i = 0
    in_code = False

    while i < len(lines):
        ln = lines[i]
        if ln.strip().startswith("```"):
            in_code = not in_code
            out.append(ln)
            i += 1
            continue
        if in_code:
            out.append(ln)
            i += 1
            continue

        # Blog image marker: [이미지 01: images/01_...png — 캡션]
        m_marker = re.fullmatch(r"\s*\[이미지\s*\d+\s*:\s*(images/[^\s—\]]+)\s*(?:—\s*(.*?))?\]\s*", ln)
        if m_marker:
            rel, caption = m_marker.group(1), (m_marker.group(2) or "").strip()
            if out and out[-1].strip() != "":
                out.append("")
            src = image_map.get(rel)
            if src:
                safe_cap = _escape_html_text(caption) if caption else rel
                out.append(f'<image source="{src}">{safe_cap}</image>')
            else:
                out.append('<callout icon="📊" color="gray_bg">')
                out.append(f"로컬 도표: {caption or rel} (`콘텐츠/블로그/{folder}/{rel}`)")
                out.append("</callout>")
            out.append("")
            i += 1
            continue

        # Local chart/disclosure image -> gray_bg callout or native <image>
        m_img = re.fullmatch(r"\s*!\[([^\]]*)\]\(((?:charts|images)/[^)]+)\)\s*", ln)
        if m_img:
            caption, rel = m_img.group(1), m_img.group(2)
            if out and out[-1].strip() != "":
                out.append("")
            src = image_map.get(rel)
            if src:
                safe_cap = _escape_html_text(caption) if caption else rel
                out.append(f'<image source="{src}">{safe_cap}</image>')
            else:
                out.append('<callout icon="📊" color="gray_bg">')
                out.append(f"로컬 도표: {caption} (`리서치/기업분석/{folder}/{rel}`)")
                out.append("</callout>")
            out.append("")
            i += 1
            continue

        # Blockquote -> colored callout
        if ln.lstrip().startswith(">"):
            block: list[str] = []
            while i < len(lines) and lines[i].lstrip().startswith(">"):
                block.append(lines[i].lstrip())
                i += 1
            if out and out[-1].strip() != "":
                out.append("")
            callout_lines = _render_callout([_replace_rel_links(b) for b in block])
            out.extend(callout_lines)
            if i < len(lines) and lines[i].strip() != "":
                out.append("")
            continue

        # Pipe table -> styled HTML <table> ONLY for status/risk/decision tables
        if ln.strip().startswith("|") and i + 1 < len(lines) and _is_separator_row(lines[i + 1]):
            header = _split_pipe_row(_replace_rel_links(ln))
            i += 2
            rows: list[list[str]] = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                rows.append(_split_pipe_row(_replace_rel_links(lines[i])))
                i += 1
            if _should_style_table(header, rows):
                if out and out[-1].strip() != "":
                    out.append("")
                out.extend(_render_styled_table(header, rows))
                if i < len(lines) and lines[i].strip() != "":
                    out.append("")
            else:
                out.append("| " + " | ".join(header) + " |")
                out.append("| " + " | ".join([":---:" for _ in header]) + " |")
                for row in rows:
                    out.append("| " + " | ".join(row) + " |")
            continue

        # Normal line
        converted = _replace_rel_links(ln)
        converted = _style_inline_signals(converted)
        out.append(converted)
        i += 1

    # Collapse 3+ consecutive blank lines to 2 max, and escape raw $ outside code
    result = "\n".join(out)
    result = re.sub(r"\n{3,}", "\n\n", result).strip() + "\n"
    result = _escape_dollars_outside_code(result)
    return result


def lint_notion_styled(text: str) -> tuple[list[str], dict[str, int]]:
    errors: list[str] = []
    # Check unescaped $ outside inline code / fenced code / HTML <code>
    no_fence = re.sub(r"```.*?```", "", text, flags=re.S)
    no_html_code = re.sub(r"<code>.*?</code>", "", no_fence, flags=re.S)
    no_bt = re.sub(r"`[^`]*`", "", no_html_code)
    dollars = re.findall(r"(?<!\\)\$", no_bt)
    if dollars:
        errors.append(f"unescaped $ outside code: {len(dollars)}")
    if re.search(r"<details", text):
        errors.append("<details> tag found")
    if re.search(r"~~|<s>", text):
        errors.append("strikethrough (~~ or <s>) found")
    if re.search(r"!\[[^\]]*\]\(charts/", text):
        errors.append("broken relative chart image left behind")

    # Verify inside <table> blocks there are no unescaped raw '<'
    tables = re.findall(r"<table[^>]*>.*?</table>", text, flags=re.S)
    for t_idx, tbl in enumerate(tables):
        stripped = ALLOWED_TABLE_TAG_RE.sub("", tbl)
        if "<" in stripped or ">" in stripped:
            bad = re.findall(r".{0,15}[<>].{0,15}", stripped)
            errors.append(f"table #{t_idx+1} has unescaped angle brackets: {bad[:3]}")

    stats = {
        "callouts": len(re.findall(r"<callout ", text)),
        "images": len(re.findall(r"<image ", text)),
        "styled_tables": len(tables),
        "colored_tds": len(re.findall(r'<td color="[^"]+_bg">', text)),
        "colored_spans": len(re.findall(r'<span color="[^"]+_bg">', text)),
        "chars": len(text),
        "bytes": len(text.encode("utf-8")),
    }
    return errors, stats


def main() -> int:
    parser = argparse.ArgumentParser(description="Convert markdown report to Notion styled markdown.")
    parser.add_argument("input", help="Input markdown file path")
    parser.add_argument("--folder", required=True, help="Company folder name under 기업분석/ or 블로그/")
    parser.add_argument("--output", required=True, help="Output file path")
    parser.add_argument("--image-map", default=None, help="JSON mapping relative image paths to file-upload:// sources")
    parser.add_argument("--keep-h1", action="store_true", help="Keep top H1 heading")
    args = parser.parse_args()

    image_map: dict[str, str] = {}
    if args.image_map:
        image_map = json.loads(Path(args.image_map).read_text(encoding="utf-8"))

    src = Path(args.input)
    raw = src.read_text(encoding="utf-8")
    styled = convert_markdown(raw, folder=args.folder, keep_h1=args.keep_h1, image_map=image_map)
    errors, stats = lint_notion_styled(styled)

    out_path = Path(args.output)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(styled, encoding="utf-8")

    print(
        f"[{args.folder}] chars={stats['chars']:,} bytes={stats['bytes']:,} | "
        f"images={stats['images']} callouts={stats['callouts']} styled_tables={stats['styled_tables']} "
        f"colored_tds={stats['colored_tds']} colored_spans={stats['colored_spans']} | "
        f"errors={len(errors)}"
    )
    if errors:
        for e in errors:
            print("  ERROR:", e, file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
