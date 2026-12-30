#!/usr/bin/env python3
"""
매주 일요일 자동 시세 갱신기 — 5개 섹터 및 통합 시나리오 엑셀 현재가·날짜 일괄 동기화.

- 입력 SSOT:
  * scripts/logs/quant_snapshot_latest.json (최신 종가 · 기준일 · 미 10Y · 환율)
  * universe_registry.json (종목명 → 티커 매핑 보조)
- 원칙:
  * 목표가(Bull/Base/Bear), 확률, 사용자 입력 금액, 수식, 차트, 서식은 절대 건드리지 않음.
  * 현재가 입력 셀과 날짜 라벨(`MM/DD`, 기준일)만 정확히 덮어씀.
- 사용:
  python3 scripts/refresh_excel_prices.py --dry-run
  python3 scripts/refresh_excel_prices.py
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl

WORKDIR = Path(__file__).resolve().parents[2]
QUANT_JSON = WORKDIR / "scripts" / "logs" / "quant_snapshot_latest.json"
REGISTRY_JSON = WORKDIR / "대시보드" / "universe_registry.json"

# (rel_path, sheet_name, r_start, r_end, match_col, price_col, header_cell, banner_row, date_cell, fx_tnx_row)
TARGETS: List[Dict[str, Any]] = [
    {
        "path": "리서치/섹터분석/메모리/메모리_시나리오_손익비_시뮬레이터.xlsx",
        "sheet": "메모리_시뮬레이터",
        "rows": (8, 36),
        "match_col": 4,
        "price_col": 8,
        "header_cell": "H7",
        "banner_row": 2,
        "date_cell": None,
        "fx_tnx": ("I5", "J5"),
    },
    {
        "path": "리서치/섹터분석/PCB/PCB_시나리오_손익비_시뮬레이터.xlsx",
        "sheet": "PCB_핵심시뮬레이터",
        "rows": (8, 20),
        "match_col": 3,
        "price_col": 7,
        "header_cell": "G7",
        "banner_row": 2,
        "date_cell": None,
        "fx_tnx": None,
    },
    {
        "path": "리서치/섹터분석/보안/보안_시나리오_손익비_시뮬레이터.xlsx",
        "sheet": "보안_핵심시뮬레이터",
        "rows": (8, 24),
        "match_col": 4,
        "price_col": 8,
        "header_cell": "H7",
        "banner_row": 2,
        "date_cell": None,
        "fx_tnx": ("I5", "J5"),
    },
    {
        "path": "리서치/섹터분석/전력기기/전력기기_시나리오_손익비_시뮬레이터.xlsx",
        "sheet": "전력기기_시뮬레이터",
        "rows": (9, 24),
        "match_col": 2,
        "price_col": 4,
        "header_cell": None,
        "banner_row": None,
        "date_cell": "K5",
        "fx_tnx": None,
    },
    {
        "path": "대시보드/보유종목_시나리오_손익비_시뮬레이터.xlsx",
        "sheet": "보유종목_시뮬레이터",
        "rows": (8, 14),
        "match_col": 2,
        "price_col": 4,
        "header_cell": None,
        "banner_row": 2,
        "date_cell": None,
        "fx_tnx": None,
    },
    {
        "path": "대시보드/보유종목_시나리오_손익비_시뮬레이터.xlsx",
        "sheet": "지주사비교_관찰종목",
        "rows": (8, 14),
        "match_col": 2,
        "price_col": 4,
        "header_cell": None,
        "banner_row": 2,
        "date_cell": None,
        "fx_tnx": None,
    },
    {
        "path": "대시보드/보유종목_시나리오_손익비_시뮬레이터.xlsx",
        "sheet": "크로스섹터_조종석",
        "rows": None,  # dynamic — handled by header scan
        "match_col": 4,
        "price_col": 7,
        "header_cell": "G14",
        "banner_row": 2,
        "date_cell": None,
        "fx_tnx": None,
        "dynamic_marker": "코드",
    },
]

ALIAS_NAME_TO_CODE = {
    "이튼": "ETN",
    "GE 버노바": "GEV",
    "슈나이더": "SU.PA",
    "히타치": "6501.T",
    "LS ELECTRIC": "010120",
    "효성중공업": "298040",
    "HD현대일렉트릭": "267260",
    "산일전기": "062040",
}


def load_name_map() -> Dict[str, str]:
    mapping = dict(ALIAS_NAME_TO_CODE)
    if REGISTRY_JSON.is_file():
        reg = json.loads(REGISTRY_JSON.read_text(encoding="utf-8"))
        for item in reg.get("anchored_items", []) + reg.get("extra_watch_items", []):
            if item.get("name") and item.get("code"):
                mapping[item["name"].strip()] = item["code"].strip()
    return mapping


def round_price(val: float, code: str) -> Any:
    if code.isdigit() or code.endswith(".KS") or code.endswith(".KQ") or code == "0167A0":
        return int(round(val))
    if code.endswith(".T"):
        return int(round(val))
    return round(val, 2)


def replace_date_in_text(text: str, full_date: str, mmdd: str) -> str:
    if not isinstance(text, str):
        return text
    updated = re.sub(r"20\d{2}-\d{2}-\d{2}", full_date, text, count=1)
    updated = re.sub(r"\(\d{2}/\d{2}\)", f"({mmdd})", updated)
    return updated


def detect_dynamic_rows(ws: Any, match_col: int) -> Optional[Tuple[int, int]]:
    header_row = None
    for r in range(1, min(25, ws.max_row + 1)):
        v = str(ws.cell(r, match_col).value or "").strip()
        if v in ("코드", "티커"):
            header_row = r
            break
    if header_row is None:
        return None
    r_start = header_row + 1
    r_end = r_start - 1
    for r in range(r_start, ws.max_row + 1):
        val = ws.cell(r, match_col).value
        if val is None or str(val).strip() == "" or "종목" in str(val):
            break
        r_end = r
    return (r_start, r_end) if r_end >= r_start else None


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--dry-run", action="store_true", help="저장하지 않고 변경 내역만 출력")
    args = parser.parse_args()

    if not QUANT_JSON.is_file():
        print(f"[ERR] Missing {QUANT_JSON}. Run fetch_quant_snapshot.py first.", file=sys.stderr)
        return 1

    quant = json.loads(QUANT_JSON.read_text(encoding="utf-8"))
    records: Dict[str, Dict[str, Any]] = quant.get("records", {})
    raw_date = str(quant.get("date") or dt.date.today().isoformat()).strip()
    if len(raw_date) == 8 and raw_date.isdigit():
        snap_date = f"{raw_date[:4]}-{raw_date[4:6]}-{raw_date[6:8]}"
    else:
        snap_date = raw_date[:10]
    mmdd = f"{snap_date[5:7]}/{snap_date[8:10]}"
    name_to_code = load_name_map()

    fx_rec = records.get("USDKRW=X") or records.get("KRW=X")
    tnx_rec = records.get("^TNX")

    # Group specs by file so each workbook is opened & saved only once
    by_file: Dict[str, List[Dict[str, Any]]] = {}
    for spec in TARGETS:
        by_file.setdefault(spec["path"], []).append(spec)

    total_updated = 0
    movers: List[Tuple[float, str, str, Any, Any]] = []

    print(f"=== Excel Price Refresher | snap_date={snap_date} | dry_run={args.dry_run} ===")
    for rel_path, specs in by_file.items():
        fp = WORKDIR / rel_path
        if not fp.is_file():
            print(f"[SKIP] Missing file: {rel_path}")
            continue
        wb = openpyxl.load_workbook(fp, data_only=False)
        file_hits = 0
        file_charts_before = sum(len(ws._charts) for ws in wb.worksheets)

        for spec in specs:
            sh = spec["sheet"]
            if sh not in wb.sheetnames:
                continue
            ws = wb[sh]
            row_range = spec["rows"]
            if row_range is None:
                row_range = detect_dynamic_rows(ws, spec["match_col"])
                if row_range is None:
                    continue
            r1, r2 = row_range
            sh_hits = 0
            sh_misses: List[str] = []

            for r in range(r1, r2 + 1):
                raw_key = str(ws.cell(r, spec["match_col"]).value or "").strip()
                if not raw_key:
                    continue
                code = raw_key if raw_key in records else name_to_code.get(raw_key, "")
                rec = records.get(code)
                if not rec or rec.get("price") is None:
                    sh_misses.append(raw_key)
                    continue
                cell = ws.cell(r, spec["price_col"])
                # Never overwrite a formula cell!
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    sh_misses.append(f"{raw_key}(FORMULA)")
                    continue
                old_val = cell.value
                new_val = round_price(float(rec["price"]), code)
                cell.value = new_val
                sh_hits += 1
                if isinstance(old_val, (int, float)) and old_val > 0 and old_val != new_val:
                    pct = (new_val - old_val) / old_val * 100.0
                    movers.append((pct, sh, raw_key, old_val, new_val))

            # Update date metadata safely
            if spec.get("header_cell") and ws[spec["header_cell"]].value:
                ws[spec["header_cell"]].value = replace_date_in_text(str(ws[spec["header_cell"]].value), snap_date, mmdd)
            if spec.get("banner_row"):
                bcell = ws.cell(spec["banner_row"], 1)
                if isinstance(bcell.value, str):
                    bcell.value = replace_date_in_text(bcell.value, snap_date, mmdd)
            if spec.get("date_cell"):
                ws[spec["date_cell"]].value = dt.date.fromisoformat(snap_date)
            if spec.get("fx_tnx"):
                fx_addr, tnx_addr = spec["fx_tnx"]
                if fx_rec and fx_rec.get("price") and not (isinstance(ws[fx_addr].value, str) and ws[fx_addr].value.startswith("=")):
                    ws[fx_addr].value = round(float(fx_rec["price"]), 2)
                if tnx_rec and tnx_rec.get("price") and not (isinstance(ws[tnx_addr].value, str) and ws[tnx_addr].value.startswith("=")):
                    ws[tnx_addr].value = round(float(tnx_rec["price"]) / 100.0, 4)

            file_hits += sh_hits
            total_updated += sh_hits
            miss_txt = f" | miss={sh_misses}" if sh_misses else ""
            print(f"  - {rel_path} :: {sh} -> updated {sh_hits}/{r2 - r1 + 1}{miss_txt}")

        if not args.dry_run and file_hits > 0:
            wb.save(fp)
            # Re-verify chart count sanity
            file_charts_after = sum(len(ws._charts) for ws in wb.worksheets)
            if file_charts_after != file_charts_before:
                print(f"  [WARN] chart count changed in {rel_path}: {file_charts_before} -> {file_charts_after}", file=sys.stderr)

    if movers:
        movers_sorted = sorted(movers, key=lambda x: abs(x[0]), reverse=True)
        print("  Top price deltas:")
        for pct, sh, key, ov, nv in movers_sorted[:10]:
            print(f"    {pct:+6.2f}% | {sh} | {key}: {ov} -> {nv}")

    print(f"=== Done: total_cells_updated={total_updated} ===")
    return 0


if __name__ == "__main__":
    sys.exit(main())
