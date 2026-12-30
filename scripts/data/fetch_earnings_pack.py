#!/usr/bin/env python3
"""
분기 실적 5분 가치투자 해부기 데이터 팩 수집기 (`4Q26` 어닝 시즌 대응).

- 재사용 자산:
  * InvestBot/research/consensus.py (`fetch_consensus` — FnGuide 분기/연간 실적·컨센서스)
  * InvestBot/research/valuation_bands.py (`valuation_bands` — FnGuide 역사적 PER·PBR 밴드)
  * universe_registry.json (Locked 밸류에이션 앵커 · 세부 분야 공식 · valuation_history)
  * scripts/logs/quant_snapshot_latest.json (최신 종가 · 외인 5D 수급)
  * scripts/logs/dart_filings_latest.json (최근 OpenDART 공시)
- 사용 예시:
  python3 scripts/fetch_earnings_pack.py --code 005930
  python3 scripts/fetch_earnings_pack.py --name 월덱스 --save
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional
from zoneinfo import ZoneInfo

WORKDIR = Path(__file__).resolve().parents[2]
INVESTBOT_DIR = WORKDIR.parent / "InvestBot"
REGISTRY_PATH = WORKDIR / "대시보드" / "universe_registry.json"
QUANT_JSON = WORKDIR / "scripts" / "logs" / "quant_snapshot_latest.json"
DART_JSON = WORKDIR / "scripts" / "logs" / "dart_filings_latest.json"
OUT_DIR = WORKDIR / "리서치" / "플레이북" / "어닝팩"
KST = ZoneInfo("Asia/Seoul")


def find_registry_item(code: str = "", name: str = "") -> Optional[Dict[str, Any]]:
    if not REGISTRY_PATH.is_file():
        return None
    reg = json.loads(REGISTRY_PATH.read_text(encoding="utf-8"))
    for item in reg.get("anchored_items", []) + reg.get("extra_watch_items", []):
        if code and item.get("code") == code:
            return item
        if name and item.get("name") == name:
            return item
    return None


def fmt_eok(val: Optional[float]) -> str:
    if val is None:
        return "—"
    return f"{val:,.0f}억"


def fmt_surprise(act: Optional[float], est: Optional[float]) -> str:
    if act is None or est is None or est == 0:
        return "—"
    pct = (act - est) / abs(est) * 100.0
    return f"{pct:+.1f}%"


def summarize_consensus(code: str) -> Dict[str, Any]:
    if str(INVESTBOT_DIR) not in sys.path:
        sys.path.insert(0, str(INVESTBOT_DIR))
    import requests  # type: ignore
    from research.consensus import (  # type: ignore
        DATA_URL,
        FREQUENCIES,
        METRICS,
        parse_dataset,
        validate_quarter_rows,
    )

    def read_basis(session: Any, basis_code: str, freq: str) -> List[Any]:
        records: List[Any] = []
        for idx, metric in enumerate(METRICS, start=1):
            resp = session.get(
                DATA_URL,
                params={
                    "cmp_cd": code,
                    "consol_typ": basis_code,
                    "freq_typ": freq,
                    "data_typ": str(idx),
                },
                timeout=(5, 12),
            )
            resp.raise_for_status()
            records.extend(parse_dataset(resp.json(), freq, metric))
        return records

    choices: Dict[str, str] = {}
    rows: List[Any] = []
    with requests.Session() as session:
        session.headers.update({"User-Agent": "Mozilla/5.0"})
        for freq in FREQUENCIES:
            consolidated = read_basis(session, "C", freq)
            basis_code, selected = "C", consolidated
            if not any(r[4] is not None for r in consolidated):
                separate = read_basis(session, "P", freq)
                if any(r[4] is not None for r in separate) or (
                    not any(r[5] is not None for r in consolidated)
                    and any(r[5] is not None for r in separate)
                ):
                    basis_code, selected = "P", separate
            choices[freq] = basis_code
            rows.extend(selected)

    validate_quarter_rows(rows)
    if not any(r[4] is not None or r[5] is not None for r in rows):
        return {"basis": {}, "annual": [], "quarterly": []}

    annual_map: Dict[str, Dict[str, Any]] = {}
    q_map: Dict[str, Dict[str, Any]] = {}
    for freq, period, label, metric, actual, estimate in rows:
        target = annual_map if freq == "Y" else q_map
        entry = target.setdefault(period, {"period": period, "label": label})
        entry[f"{metric}_act"] = actual
        entry[f"{metric}_est"] = estimate

    ann_list = [annual_map[k] for k in sorted(annual_map.keys())][-5:]
    q_list = [q_map[k] for k in sorted(q_map.keys())][-6:]
    return {"basis": choices, "annual": ann_list, "quarterly": q_list}


def summarize_bands(code: str) -> Dict[str, Any]:
    if str(INVESTBOT_DIR) not in sys.path:
        sys.path.insert(0, str(INVESTBOT_DIR))
    from research.valuation_bands import valuation_bands  # type: ignore

    raw = valuation_bands(code)
    out: Dict[str, Any] = {}
    for metric, chart in raw.items():
        series = chart.get("series", [])
        pts = chart.get("points", [])
        if not series or not pts:
            continue
        labels = [s["label"] for s in series]
        last_pt = pts[-1]
        vals = last_pt.get("values", [])
        pairs = {labels[i]: vals[i] for i in range(min(len(labels), len(vals))) if vals[i] is not None}
        out[metric] = {"date": last_pt.get("time"), "latest": pairs}
    return out


def build_pack_md(
    code: str,
    item: Optional[Dict[str, Any]],
    cons: Dict[str, Any],
    bands: Dict[str, Any],
) -> str:
    now_str = dt.datetime.now(KST).strftime("%Y-%m-%d %H:%M KST")
    name = item["name"] if item else code
    sector = item.get("sector", "미등록") if item else "미등록"
    sub = item.get("sub_sector", "—") if item else "—"

    basis_map = cons.get("basis", {})
    basis_labels = {"C": "연결(C)", "P": "별도(P)"}
    basis_str = (
        f"연간 {basis_labels.get(basis_map.get('Y', ''), '—')} / 분기 {basis_labels.get(basis_map.get('Q', ''), '—')}"
        if basis_map else "미수집"
    )
    sec = 0

    def next_sec() -> int:
        nonlocal sec
        sec += 1
        return sec

    lines = [
        f"# 📊 실적 5분 해부기 팩 — {name} (`{code}`)",
        "",
        f"- **생성 시각**: `{now_str}` · **섹터/세부 분야**: `{sector} / {sub}` · **기준**: `{basis_str}`",
        "",
    ]

    # 1. Locked anchor & live price
    if item and "base" in item:
        q_px = None
        q_flow = None
        if QUANT_JSON.is_file():
            qd = json.loads(QUANT_JSON.read_text(encoding="utf-8"))
            q_px = qd.get("records", {}).get(code)
            q_flow = qd.get("investor_flows", {}).get(code)
        cur_str = f"{int(round(q_px['price'])):,}원 ({q_px['date']}, 1D {q_px.get('chg_1d'):+.2f}%)" if q_px else f"{int(round(item['anchor_price'])):,}원 (앵커)"
        flow_str = f" · 외인5D `{q_flow['frgn_5d_eok']:+,.0f}억` (보유 `{q_flow['frgn_hold_ratio']}`)" if q_flow else ""
        lines.extend([
            f"## {next_sec()}. Locked 밸류에이션 앵커 (`universe_registry.json`)",
            "",
            f"- **최신가**: **`{cur_str}`**{flow_str}",
            f"- **고정 공식(`{item.get('formula_id')}`)**: `{item.get('formula')}`",
            f"- **목표가 (`20/50/30` 통일)**: Bear **`{item['bear']:,.0f}`** / Base **`{item['base']:,.0f}`** / Bull **`{item['bull']:,.0f}`** · 진입가 **`P(1.0) = {item['p10']:,.0f}`**",
            f"- **핵심 KPI / 함정**: `{item.get('sector_kpi', '')}` | 주의: `{item.get('sector_trap', '')}`",
            "",
        ])

    # 2. Historical PER / PBR bands
    if bands:
        lines.extend([f"## {next_sec()}. FnGuide 역사적 PER · PBR 밴드 최신 위치 (`InvestBot valuation_bands`)", ""])
        for metric, info in bands.items():
            pairs = " · ".join(f"{k} `{v:,.0f}원`" for k, v in info["latest"].items())
            lines.append(f"- **`{metric}` 밴드** (`{info['date']}`): {pairs}")
        lines.append("")

    # 3. Annual actual + consensus
    if cons.get("annual"):
        lines.extend([
            f"## {next_sec()}. 연간 실적 & 컨센서스 (`InvestBot consensus` · 단위: 억 원)",
            "",
            "| 연도 | 매출 (실적 / 컨센) | 영업이익 (실적 / 컨센) | 순이익 (실적 / 컨센) |",
            "| :---: | :---: | :---: | :---: |",
        ])
        for row in cons["annual"]:
            lines.append(
                f"| `{row['label']}` | {fmt_eok(row.get('revenue_act'))} / {fmt_eok(row.get('revenue_est'))} | "
                f"{fmt_eok(row.get('operating_income_act'))} / {fmt_eok(row.get('operating_income_est'))} | "
                f"{fmt_eok(row.get('net_income_act'))} / {fmt_eok(row.get('net_income_est'))} |"
            )
        lines.append("")

    # 4. Quarterly actual + consensus
    if cons.get("quarterly"):
        lines.extend([
            f"## {next_sec()}. 최근 분기 실적 & 컨센서스 (서프라이즈 체크용)",
            "",
            "| 분기 | 매출 (실적 / 컨센) | 영업이익 (실적 / 컨센) | OP 괴리 | 순이익 (실적 / 컨센) |",
            "| :---: | :---: | :---: | :---: | :---: |",
        ])
        for row in cons["quarterly"]:
            op_surp = fmt_surprise(row.get("operating_income_act"), row.get("operating_income_est"))
            lines.append(
                f"| `{row['label']}` | {fmt_eok(row.get('revenue_act'))} / {fmt_eok(row.get('revenue_est'))} | "
                f"{fmt_eok(row.get('operating_income_act'))} / {fmt_eok(row.get('operating_income_est'))} | "
                f"{op_surp} | "
                f"{fmt_eok(row.get('net_income_act'))} / {fmt_eok(row.get('net_income_est'))} |"
            )
        lines.append("")

    # 5. Recent DART filings from cache
    if DART_JSON.is_file():
        dd = json.loads(DART_JSON.read_text(encoding="utf-8"))
        matched = [f for f in dd.get("filings", []) if f.get("code") == code]
        if matched:
            lines.extend([f"## {next_sec()}. 최근 OpenDART 공시 (캐시 연동)", ""])
            for f in matched[:6]:
                lines.append(f"- `{f['date']}` {f['badge']} **{f['title']}** ([DART]({f['link']}))")
            lines.append("")

    # 6. Blank 5-min Earnings Delta Card for user/agent completion
    lines.extend([
        f"## {next_sec()}. 분기 실적 5분 가치투자 해부 카드 (`4Q26` 작성용)",
        "",
        "| 해부 축 | 실측 / 변화 | 판정 | 메모 |",
        "| :--- | :--- | :---: | :--- |",
        "| **① 매출 · OP · OPM** | *(컨센 대비 괴리% · 일회성 제외)* | `⚪` | |",
        "| **② 이익의 질 (`OCF ÷ OP`)** | *(현금 전환율 60%+ 여부)* | `⚪` | |",
        "| **③ 운전자본 (재고·채권)** | *(매출 증가율 대비 속도)* | `⚪` | |",
        "| **④ CapEx · 수주 · 환원** | *(순수 소각 vs 보상 분리)* | `⚪` | |",
        "| **⑤ 어닝콜 `Tone Shift`** | *(직전 분기 대비 표현 변화)* | `⚪` | |",
        "| **⑥ 가설 & 4요인 브릿지** | *(강화/유지/훼손 · `±5%` 변경 시 브릿지)* | `⚪` | |",
        "",
    ])
    return "\n".join(lines)


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--code", default="", help="국내 6자리 종목코드")
    parser.add_argument("--name", default="", help="universe_registry.json 등록 종목명")
    parser.add_argument("--save", action="store_true", help="플레이북/어닝팩/ 에 .md 저장")
    args = parser.parse_args()

    item = find_registry_item(args.code.strip(), args.name.strip())
    code = args.code.strip() or (item["code"] if item else "")
    if not code:
        print("Error: provide --code or a registered --name", file=sys.stderr)
        return 1

    try:
        cons = summarize_consensus(code)
    except Exception as exc:
        print(f"[WARN] consensus fetch failed: {exc}", file=sys.stderr)
        cons = {"basis": {}, "annual": [], "quarterly": []}
    try:
        bands = summarize_bands(code)
    except Exception as exc:
        print(f"[WARN] valuation_bands fetch failed: {exc}", file=sys.stderr)
        bands = {}

    md = build_pack_md(code, item, cons, bands)
    if args.save:
        OUT_DIR.mkdir(parents=True, exist_ok=True)
        nm = item["name"] if item else code
        tag = dt.datetime.now(KST).strftime("%Y%m%d")
        out_path = OUT_DIR / f"({tag}) {nm}({code}) 어닝팩.md"
        out_path.write_text(md, encoding="utf-8")
        print(f"[SAVED] {out_path}")
    print(md)
    return 0


if __name__ == "__main__":
    sys.exit(main())
