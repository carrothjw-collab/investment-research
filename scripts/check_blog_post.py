#!/usr/bin/env python3
"""블로그 · 딥다이브 리포트 AI 티 · 내부 용어 · 개인 포트폴리오 유출 · DART 근거 자동 검수기."""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

BANNED_CLICHES = [
    r"본\s*블로그",
    r"이번\s*포스팅",
    r"이번\s*글에서는",
    r"결론부터\s*말씀",
    r"지금부터\s*살펴",
    r"총정리",
    r"완벽\s*가이드",
    r"이목이\s*집중",
    r"주목할\s*필요",
    r"매력적인\s*투자처",
    r"결국\s*핵심은",
    r"요약하자면",
    r"TL;DR",
    r"안녕하세요",
]

BANNED_INTERNAL_TERMS = [
    r"\bSSOT\b",
    r"\bLocked\b",
    r"No-Change",
    r"universe_registry",
    r"Pre-Trade\s*Gate",
    r"3색\s*Delta",
    r"Kill-Switch",
    r"P\(1\.0\)",
    r"P\(1\.25\)",
    r"P\(1\.5\)",
    r"P\(2\.0\)",
    r"RT\s*Bear",
    r"레드팀",
    r"포렌식",
    r"v1\.0\s*정본",
    r"4군\s*등급",
    r"2군\s*명품",
    r"1군\s*코어",
]

BANNED_PORTFOLIO_LEAKS = [
    r"삼성전자\s*40",
    r"SK하이닉스\s*29",
    r"현금\s*14",
    r"\bHANARO\b",
    r"보유\s*[67]\s*종목",
    r"내\s*포트폴리오",
    r"포트\s*상관",
    r"\br_port\b",
    r"반도체\s*69%",
]

EMOJI_RE = re.compile(
    "["
    "\U0001F300-\U0001F5FF"
    "\U0001F600-\U0001F64F"
    "\U0001F680-\U0001F6FF"
    "\U0001F700-\U0001F77F"
    "\U0001F780-\U0001F7FF"
    "\U0001F800-\U0001F8FF"
    "\U0001F900-\U0001F9FF"
    "\U0001FA00-\U0001FA6F"
    "\U0001FA70-\U0001FAFF"
    "\u2600-\u26FF"
    "\u2700-\u27BF"
    "]"
)

BANNED_MARKUP_RE = re.compile(r"<details|<callout|<td|<th|<s>|~~", re.IGNORECASE)
IMAGE_MD_RE = re.compile(r"!\[[^\]]*\]\(((?:images|charts)/[^)\s]+)\)")
IMAGE_MARKER_RE = re.compile(r"\[이미지\s*\d+\s*:\s*((?:images|charts)/[^\s—\]]+)")
TIGHT_TILDE_RE = re.compile(r"[^\s~]~[^\s~]|[^\s~]~|~[^\s~]")


def _check_patterns(text: str, patterns: list[str], label: str) -> list[str]:
    hits: list[str] = []
    for pat in patterns:
        found = re.findall(pat, text, flags=re.IGNORECASE)
        if found:
            hits.append(f"{label}: {pat} ({len(found)}건 -> {found[:3]})")
    return hits


def _split_pipe_row(line: str) -> list[str]:
    s = line.strip()
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|"):
        s = s[:-1]
    return [c.strip() for c in s.split("|")]


def check_file(path: Path, short_mode: bool = False) -> int:
    if not path.is_file():
        print(f"[FAIL] 파일 없음: {path}", file=sys.stderr)
        return 1

    text = path.read_text(encoding="utf-8")
    lines = text.splitlines()
    errors: list[str] = []
    warnings: list[str] = []

    errors.extend(_check_patterns(text, BANNED_CLICHES, "금지 상투어"))
    errors.extend(_check_patterns(text, BANNED_INTERNAL_TERMS, "내부 용어"))
    errors.extend(_check_patterns(text, BANNED_PORTFOLIO_LEAKS, "개인 포트 유출"))

    emojis = EMOJI_RE.findall(text)
    if emojis:
        errors.append(f"이모지 검출: {len(emojis)}건 -> {emojis[:5]}")

    backticks = text.count("`")
    if backticks:
        errors.append(f"인라인 백틱(`) 검출: {backticks}개")

    markups = BANNED_MARKUP_RE.findall(text)
    if markups:
        errors.append(f"금지 HTML/취소선 태그 검출: {markups[:5]}")

    no_urls = re.sub(r"https?://\S+", "", text)
    tight_tildes = TIGHT_TILDE_RE.findall(no_urls)
    if tight_tildes:
        errors.append(f"물결표(~) 공백 위반: {len(tight_tildes)}건 -> {tight_tildes[:5]}")

    # Pipe table column check
    table_count = 0
    max_cols = 0
    i = 0
    while i < len(lines):
        if (
            lines[i].strip().startswith("|")
            and i + 1 < len(lines)
            and "-" in lines[i + 1]
            and lines[i + 1].strip().startswith("|")
        ):
            cols = len(_split_pipe_row(lines[i]))
            max_cols = max(max_cols, cols)
            table_count += 1
            if short_mode and cols >= 5:
                errors.append(f"표 #{table_count} (L{i+1}): {cols}열 — 요약형 4열 이하 권장")
            elif not short_mode and cols > 10:
                warnings.append(f"표 #{table_count} (L{i+1}): {cols}열 — 10열 이하 권장")
            i += 2
            while i < len(lines) and lines[i].strip().startswith("|"):
                i += 1
            continue
        i += 1

    # Image reference check (supports standard ![caption](images|charts/...) and legacy [이미지 XX: ...])
    img_refs = IMAGE_MD_RE.findall(text) + IMAGE_MARKER_RE.findall(text)
    missing_imgs: list[str] = []
    dart_imgs = [r for r in img_refs if re.search(r"dart|sec|ir|10q|9m26|q3", r, re.IGNORECASE)]
    for rel in img_refs:
        if not (path.parent / rel).is_file():
            missing_imgs.append(rel)
    if missing_imgs:
        errors.append(f"이미지 파일 누락: {missing_imgs}")

    # Primary filing evidence check (full mode)
    has_dart_ref = bool(re.search(r"DART|dart\.fss\.or\.kr|202\d{11}|SEC|10-Q|10-K|8-K|URD|Universal Registration|9M26|3Q26|실적\s*발표|공식\s*공시", text))
    if not short_mode and not has_dart_ref:
        errors.append("1차 공시/실적발표 근거 표기 누락")
    if not short_mode and not dart_imgs:
        warnings.append("1차 공시/IR 스크린샷(dart/sec/ir) 미포함")

    total_chars = len(text)
    nospace_chars = len(re.sub(r"\s+", "", text))
    paras = [
        p.strip()
        for p in re.split(r"\n\s*\n", text)
        if p.strip()
        and not p.strip().startswith("#")
        and not p.strip().startswith("|")
        and not p.strip().startswith("[이미지")
        and not p.strip().startswith("![")
        and p.strip() != "---"
    ]
    avg_para = round(sum(len(p) for p in paras) / len(paras), 1) if paras else 0.0

    if short_mode:
        if total_chars < 2200 or total_chars > 4800:
            warnings.append(f"글자수 {total_chars:,}자 (요약형 권장 2,800 ~ 4,500자)")
    else:
        if total_chars < 14000 or total_chars > 25000:
            warnings.append(f"글자수 {total_chars:,}자 (풀버전 딥다이브 권장 15,000 ~ 22,000자)")

    print(f"=== CHECK_BLOG_POST: {path.name} ({'SHORT' if short_mode else 'FULL'}) ===")
    print(
        f"글자수(공백포함/제외): {total_chars:,}자 / {nospace_chars:,}자 | "
        f"문단수: {len(paras)} (평균 {avg_para}자) | "
        f"표: {table_count}개(최대 {max_cols}열) | "
        f"이미지: {len(img_refs) - len(missing_imgs)}/{len(img_refs)} (DART {len(dart_imgs)}장)"
    )
    if warnings:
        for w in warnings:
            print(f"  [WARN] {w}")
    if errors:
        for e in errors:
            print(f"  [FAIL] {e}")
        print("[RESULT] FAIL")
        return 1
    print("[RESULT] PASS")
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description="Check blog-style report quality and leaks.")
    parser.add_argument("--short", action="store_true", help="Use short-post thresholds (2.8k ~ 4.5k chars)")
    parser.add_argument("files", nargs="+", help="Markdown file paths")
    args = parser.parse_args()

    exit_code = 0
    for f in args.files:
        if check_file(Path(f), short_mode=args.short) != 0:
            exit_code = 1
    return exit_code


if __name__ == "__main__":
    raise SystemExit(main())
