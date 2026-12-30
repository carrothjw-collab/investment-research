#!/usr/bin/env python3
"""개별 기업 심층 분석 DB 인덱서.

`기업분석/*/meta.json`을 전수 탐색해 `universe_registry.json`(Locked Anchor) 및
`scripts/logs/quant_snapshot_latest.json`(최신 종가·외인 수급)과 자동 조인하고,
실시간 손익비·EV·TSR EV·P(1.0) 괴리%를 재계산하여 아래 2개 산출물을 갱신함:
  1. `기업분석/company_db_index.json`
  2. `기업분석/00_기업분석_DB_목차.md`
"""
from __future__ import annotations

import json
import sys
from datetime import datetime
from pathlib import Path
from typing import Any

WORKDIR = Path(__file__).resolve().parents[2]
COMPANY_DIR = WORKDIR / "리서치" / "기업분석"
REGISTRY_PATH = WORKDIR / "대시보드" / "universe_registry.json"
QUANT_PATH = WORKDIR / "scripts" / "logs" / "quant_snapshot_latest.json"
INDEX_JSON_PATH = COMPANY_DIR / "company_db_index.json"
INDEX_MD_PATH = COMPANY_DIR / "00_기업분석_DB_목차.md"


def _load_json(path: Path) -> dict[str, Any]:
    if not path.is_file():
        return {}
    return json.loads(path.read_text(encoding="utf-8"))


def _build_quant_map(quant: dict[str, Any]) -> dict[str, dict[str, Any]]:
    mapping: dict[str, dict[str, Any]] = {}
    records = quant.get("records")
    if isinstance(records, dict):
        for key, val in records.items():
            if isinstance(val, dict) and ("price" in val or "close" in val):
                mapping[str(key).strip()] = val
    for bucket in ("korean_stocks", "korean_etfs", "us_stocks", "items", "stocks"):
        rows = quant.get(bucket)
        if not isinstance(rows, list):
            continue
        for row in rows:
            if not isinstance(row, dict):
                continue
            code = str(row.get("code") or row.get("ticker") or "").strip()
            if code:
                mapping[code] = {**mapping.get(code, {}), **row}
    if not mapping:
        for key, val in quant.items():
            if isinstance(val, dict) and ("price" in val or "close" in val):
                mapping[str(key)] = val
    return mapping


def _calc_metrics(
    price: float | None,
    bear: float | None,
    base: float | None,
    bull: float | None,
    div_yield: float,
    probs: dict[str, float],
) -> dict[str, Any]:
    if not price or price <= 0 or bear is None or base is None or bull is None:
        return {
            "base_rr": None,
            "ev_pct": None,
            "tsr_ev_pct": None,
            "p10": None,
            "p125": None,
            "p10_gap_pct": None,
            "bear_pct": None,
            "base_pct": None,
            "bull_pct": None,
        }
    bear_ret = (bear - price) / price
    base_ret = (base - price) / price
    bull_ret = (bull - price) / price
    p_bull = float(probs.get("bull", 0.2))
    p_base = float(probs.get("base", 0.5))
    p_bear = float(probs.get("bear", 0.3))
    ev = p_bull * bull_ret + p_base * base_ret + p_bear * bear_ret
    tsr_ev = ev + div_yield
    downside = abs(bear_ret) if bear_ret < 0 else 0.0
    base_rr = (base_ret / downside) if downside > 0 else None
    p10 = (base + 1.0 * bear) / 2.0
    p125 = (base + 1.25 * bear) / 2.25
    p10_gap = (price - p10) / p10 * 100.0 if p10 > 0 else None
    return {
        "base_rr": round(base_rr, 2) if base_rr is not None else None,
        "ev_pct": round(ev * 100.0, 2),
        "tsr_ev_pct": round(tsr_ev * 100.0, 2),
        "p10": round(p10, 0) if p10 >= 1000 else round(p10, 2),
        "p125": round(p125, 0) if p125 >= 1000 else round(p125, 2),
        "p10_gap_pct": round(p10_gap, 2) if p10_gap is not None else None,
        "bear_pct": round(bear_ret * 100.0, 2),
        "base_pct": round(base_ret * 100.0, 2),
        "bull_pct": round(bull_ret * 100.0, 2),
    }


def _fmt_num(val: float | int | None, suffix: str = "") -> str:
    if val is None:
        return "-"
    if abs(val) >= 1000:
        return f"{val:,.0f}{suffix}"
    if isinstance(val, float):
        return f"{val:.2f}{suffix}"
    return f"{val}{suffix}"


def _build_record(
    meta_path: Path,
    reg_map: dict[str, dict[str, Any]],
    quant_map: dict[str, dict[str, Any]],
    unified_probs: dict[str, float],
) -> dict[str, Any]:
    meta = _load_json(meta_path)
    code = str(meta.get("code", "")).strip()
    reg = reg_map.get(code, {})
    q = quant_map.get(code, {})

    live_price = q.get("close") or q.get("price")
    price = float(live_price) if live_price else (float(meta["analysis_price"]) if meta.get("analysis_price") else None)
    price_source = "quant_snapshot_latest" if live_price else "meta.analysis_price"

    bear = reg.get("bear") if reg.get("bear") is not None else meta.get("bear")
    base = reg.get("base") if reg.get("base") is not None else meta.get("base")
    bull = reg.get("bull") if reg.get("bull") is not None else meta.get("bull")
    div_yield = float(reg.get("div_yield") if reg.get("div_yield") is not None else meta.get("div_yield", 0.0))
    probs = reg.get("probs") or unified_probs or {"bull": 0.2, "base": 0.5, "bear": 0.3}

    metrics = _calc_metrics(
        price=price,
        bear=float(bear) if bear is not None else None,
        base=float(base) if base is not None else None,
        bull=float(bull) if bull is not None else None,
        div_yield=div_yield,
        probs=probs,
    )

    folder_name = meta_path.parent.name
    report_file = str(meta.get("report_file", ""))
    factcheck_file = str(meta.get("factcheck_file", ""))

    return {
        "code": code,
        "pref_code": meta.get("pref_code"),
        "name": meta.get("name", folder_name),
        "display_name": meta.get("display_name") or f"{meta.get('name', folder_name)} ({code})",
        "folder": folder_name,
        "sector": meta.get("sector") or reg.get("sector", "기타"),
        "sub_sector": meta.get("sub_sector") or reg.get("sub_sector", ""),
        "doc_type": meta.get("doc_type", "심층 정본"),
        "tier_4group": meta.get("tier_4group", "미분류"),
        "moat_grade": meta.get("moat_grade", "미평가"),
        "thesis_archetypes": meta.get("thesis_archetypes", []),
        "financial_risk": meta.get("financial_risk", "미평가"),
        "circle_of_competence": meta.get("circle_of_competence", "미평가"),
        "version": meta.get("version", "v1.0"),
        "latest_date": meta.get("latest_date", ""),
        "anchor_date": reg.get("anchor_date") or meta.get("anchor_date", ""),
        "formula_id": reg.get("formula_id", ""),
        "formula": reg.get("formula", ""),
        "kill_switch": reg.get("kill_switch"),
        "analysis_price": meta.get("analysis_price"),
        "pref_analysis_price": meta.get("pref_analysis_price"),
        "current_price": price,
        "price_source": price_source,
        "bear": float(bear) if bear is not None else None,
        "base": float(base) if base is not None else None,
        "bull": float(bull) if bull is not None else None,
        "div_yield": div_yield,
        "probs": probs,
        **metrics,
        "report_relpath": f"{folder_name}/{report_file}" if report_file else "",
        "factcheck_relpath": f"{folder_name}/{factcheck_file}" if factcheck_file else "",
        "notion_page_url": meta.get("notion_page_url", ""),
        "notion_note_url": meta.get("notion_note_url", ""),
        "delta_status": meta.get("delta_status") or {"round": meta.get("version", "v1.0"), "new": 0, "mod": 0, "warn": 0, "summary": f"{meta.get('version', 'v1.0')} (🟢0 / 🟡0 / 🔴0)"},
        "ingested_count": len(meta.get("ingested_notion_ids") or []),
        "one_line_conclusion": meta.get("one_line_conclusion", ""),
        "anchor_locked": bool(reg),
    }


def _render_md(records: list[dict[str, Any]], updated_at: str, quant_date: str) -> str:
    lines = [
        "# 📚 개별 기업 심층 분석 DB 목차 (`00_기업분석_DB_목차`)",
        "",
        f"> **자동 생성**: `scripts/build_company_db_index.py` · 갱신 시각: `{updated_at}` · 시세 기준: `{quant_date or 'meta.json'}` · 수록 기업: **`{len(records)}개사`**",
        "> **규칙**: `Bear / Base / Bull` 목표가는 `universe_registry.json` Locked Anchor를 그대로 승계(`No-Change Lock`)하며, 주가 변동에 따른 손익비·EV·`P(1.0)` 괴리율만 실시간 재계산함. 후속 뉴스·실적·공시 업데이트는 동일 정본 파일에 `3색 Delta`(🟢신규 · 🟡수정 · 🔴주의/종료)로 누적함.",
        "",
        "## 1. 심층 정본 수록 현황",
        "",
        "| 기업명 | 섹터 · 세부분야 | 4군 | 해자 | 주력 아이디어 | 재무위험 | 현재가 | `P(1.0)` (괴리) | Base R/R | TSR EV | 최신일 · 버전 | Delta (흡수) | 문서 링크 |",
        "| :--- | :--- | :---: | :---: | :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :--- |",
    ]
    for r in records:
        archetypes = " · ".join(r["thesis_archetypes"]) if r["thesis_archetypes"] else "-"
        p10_str = _fmt_num(r["p10"])
        gap = r["p10_gap_pct"]
        if gap is not None:
            sign = "+" if gap >= 0 else ""
            p10_str += f" (`{sign}{gap:.1f}%`)"
        rr_str = f"`{r['base_rr']:.2f}x`" if r["base_rr"] is not None else "-"
        ev_str = f"`{r['tsr_ev_pct']:+.1f}%`" if r["tsr_ev_pct"] is not None else "-"
        ds = r.get("delta_status") or {}
        delta_cell = f"`🟢{ds.get('new', 0)}/🟡{ds.get('mod', 0)}/🔴{ds.get('warn', 0)}` ({r.get('ingested_count', 0)}건)"
        links = []
        if r["report_relpath"]:
            links.append(f"[리포트]({r['report_relpath'].replace(' ', '%20')})")
        if r["factcheck_relpath"]:
            links.append(f"[팩트체크]({r['factcheck_relpath'].replace(' ', '%20')})")
        if r["notion_page_url"]:
            links.append(f"[Notion]({r['notion_page_url']})")
        link_cell = " · ".join(links) if links else "-"
        lines.append(
            f"| **{r['display_name']}** | {r['sector']} · `{r['sub_sector']}` | {r['tier_4group']} | {r['moat_grade']} | "
            f"{archetypes} | {r['financial_risk']} | {_fmt_num(r['current_price'])} | {p10_str} | {rr_str} | {ev_str} | "
            f"`{r['latest_date']}` ({r['version']}) | {delta_cell} | {link_cell} |"
        )

    lines.extend([
        "",
        "## 2. 한 줄 핵심 결론",
        "",
    ])
    for r in records:
        lines.append(f"- **{r['display_name']}**: {r['one_line_conclusion'] or '-'}")
    lines.append("")
    return "\n".join(lines)


def main() -> int:
    COMPANY_DIR.mkdir(parents=True, exist_ok=True)
    registry = _load_json(REGISTRY_PATH)
    quant = _load_json(QUANT_PATH)
    reg_map = {
        str(item.get("code", "")).strip(): item
        for item in registry.get("anchored_items", [])
        if isinstance(item, dict) and item.get("code")
    }
    quant_map = _build_quant_map(quant)
    unified_probs = registry.get("unified_probs") or {"bull": 0.2, "base": 0.5, "bear": 0.3}

    meta_files = sorted(COMPANY_DIR.glob("*/meta.json"))
    records = [_build_record(mp, reg_map, quant_map, unified_probs) for mp in meta_files]
    records.sort(key=lambda x: (-(x["tsr_ev_pct"] if x["tsr_ev_pct"] is not None else -9999), x["code"]))

    updated_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    quant_date = str(quant.get("date") or quant.get("as_of") or "")
    payload = {
        "schema_version": "1.0",
        "updated_at": updated_at,
        "quant_date": quant_date,
        "count": len(records),
        "companies": records,
    }
    INDEX_JSON_PATH.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    INDEX_MD_PATH.write_text(_render_md(records, updated_at, quant_date), encoding="utf-8")
    print(f"[COMPANY_DB_INDEX] Indexed {len(records)} companies -> {INDEX_JSON_PATH.name}, {INDEX_MD_PATH.name}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
