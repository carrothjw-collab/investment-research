#!/usr/bin/env python3
"""개별 기업 심층 정본(.md) 3색 Delta · 서식 · 영구 보존 구역 정합성 검증기."""
from __future__ import annotations

import json
import re
import sys
from pathlib import Path

WORKDIR = Path(__file__).resolve().parents[2]
COMPANY_DIR = WORKDIR / "리서치" / "기업분석"


def _count_delta_tags(text: str) -> tuple[int, int, int]:
    """헤더 범례 줄을 제외한 본문 내 `🟢 [신규 ·`, `🟡 [수정 ·`, `🔴 [주의 ·` 개수를 집계함."""
    new_cnt = len(re.findall(r"🟢\s*\[신규\s*·", text))
    mod_cnt = len(re.findall(r"🟡\s*\[수정\s*·", text))
    warn_cnt = len(re.findall(r"🔴\s*\[주의\s*·", text))
    return new_cnt, mod_cnt, warn_cnt


def main() -> int:
    meta_files = sorted(COMPANY_DIR.glob("*/meta.json"))
    if not meta_files:
        print("[CHECK_COMPANY_DELTA] No meta.json found.")
        return 1

    errors: list[str] = []
    for mp in meta_files:
        meta = json.loads(mp.read_text(encoding="utf-8"))
        folder = mp.parent
        name = meta.get("display_name", folder.name)
        report_file = meta.get("report_file", "")
        factcheck_file = meta.get("factcheck_file", "")
        rp = folder / report_file
        if not report_file or not rp.is_file():
            errors.append(f"[{name}] 정본 리포트 파일 없음: {report_file}")
            continue
        if factcheck_file and not (folder / factcheck_file).is_file():
            errors.append(f"[{name}] 팩트체크 원장 파일 없음: {factcheck_file}")

        text = rp.read_text(encoding="utf-8")
        new_c, mod_c, warn_c = _count_delta_tags(text)
        ds = meta.get("delta_status") or {}
        if ds:
            if (ds.get("new"), ds.get("mod"), ds.get("warn")) != (new_c, mod_c, warn_c):
                errors.append(
                    f"[{name}] delta_status 불일치: meta=({ds.get('new')},{ds.get('mod')},{ds.get('warn')}) vs 본문=({new_c},{mod_c},{warn_c})"
                )
        else:
            errors.append(f"[{name}] meta.json에 delta_status 누락")

        if "<details" in text:
            errors.append(f"[{name}] 금지 태그 <details> 발견")

        tight_tilde = [
            m.group(0)
            for m in re.finditer(r"[^\s`]~[^\s`]|[^\s`]~|~[^\s`]", text)
            if "~~" not in m.group(0)
        ]
        if tight_tilde:
            errors.append(f"[{name}] ~ 앞뒤 공백 누락 {len(tight_tilde)}건: {tight_tilde[:5]}")

        has_legacy_journal = "6.4 ✍️ 내 투자 생각" in text
        has_canonical_sources = "## 7." in text and "참고한 주요 공시 및 자료" in text
        if not (has_legacy_journal or has_canonical_sources):
            errors.append(f"[{name}] 영구 보존/출처 구역(6.4 내 투자 생각 또는 7장 참고한 주요 공시 및 자료) 누락")

        ingested = meta.get("ingested_notion_ids")
        if not isinstance(ingested, list):
            errors.append(f"[{name}] ingested_notion_ids 배열 누락/형식 오류")
        elif len(ingested) != len(set(ingested)):
            errors.append(f"[{name}] ingested_notion_ids 중복 ID 존재")

        imgs = re.findall(r"!\[[^\]]*\]\(([^)]+)\)", text)
        missing_imgs = [im for im in imgs if not (folder / im).is_file()]
        if missing_imgs:
            errors.append(f"[{name}] 누락된 이미지 파일: {missing_imgs}")

        print(
            f"[OK] {name} | delta=(🟢{new_c}/🟡{mod_c}/🔴{warn_c}) | ingested={len(ingested or [])} | imgs={len(imgs)}"
        )

    if errors:
        print("[CHECK_COMPANY_DELTA] ERRORS:")
        for e in errors:
            print("  -", e)
        return 1
    print(f"[CHECK_COMPANY_DELTA] PASS ({len(meta_files)} companies)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
