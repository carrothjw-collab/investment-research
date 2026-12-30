#!/usr/bin/env python3
"""
매일 05:10 데일리 브리핑 및 매주 일요일 09:00 주간 IC 복기 직전에 실행되는
전 섹터 통합 정량 스냅샷 수집기 (Phase 1 v2.0).

- 단일 SSOT: universe_registry.json (5대 섹터 · 세부 분야 · Locked 앵커 · 통일 20/50/30)
- 수집 범위:
  1) 거시 지표 (미 10Y · 환율 · SOX · KOSPI · KOSDAQ · VIX · WTI)
  2) universe_registry.json 전 종목 시세 (KRW/USD/JPY/EUR) + 실시간 Base R/R · TSR EV · P(1.0) 레이더
  3) 국내 보유 7종목 + 1군 핵심 종목 외국인·기관 5거래일 수급 (Naver mobile JSON API)
  4) InvestBot 실물 선행지표 캐시 연동 (TrendForce DRAM 현물가 CSV + 관세청 10일 수출 JSON)
- 출력:
  * scripts/logs/quant_snapshot_latest.md
  * scripts/logs/quant_snapshot_latest.json & quant_snapshot_YYYYMMDD.json
  * quant_dashboard.md 내 <!-- AUTO_QUANT_START --> ~ <!-- AUTO_QUANT_END --> 및 상단 최종 업데이트 일자
"""

from __future__ import annotations

import csv
import datetime as dt
import json
import re
import sys
import time
import warnings
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from zoneinfo import ZoneInfo

import requests

warnings.filterwarnings("ignore")

WORKDIR = Path(__file__).resolve().parents[2]
LOGDIR = WORKDIR / "scripts" / "logs"
DASHBOARD_FILE = WORKDIR / "대시보드" / "quant_dashboard.md"
REGISTRY_PATH = WORKDIR / "대시보드" / "universe_registry.json"
INVESTBOT_DIR = WORKDIR.parent / "InvestBot"
DRAM_SPOT_CSV = INVESTBOT_DIR / "downloads" / "dram_spot" / "dram_spot_history.csv"
CUSTOMS_CACHE_JSON = INVESTBOT_DIR / "downloads" / "customs_macro" / "macro_api_cache.json"

AUTO_START = "<!-- AUTO_QUANT_START -->"
AUTO_END = "<!-- AUTO_QUANT_END -->"
KST = ZoneInfo("Asia/Seoul")

MACRO_TICKERS = [
    ("^TNX", "미 10년물 국채금리", "pct"),
    ("KRW=X", "원/달러 환율", "fx"),
    ("^SOX", "필라델피아 반도체(SOX)", "idx"),
    ("^KS11", "코스피(KOSPI)", "idx"),
    ("^KQ11", "코스닥(KOSDAQ)", "idx"),
    ("^VIX", "변동성 지수(VIX)", "idx"),
    ("CL=F", "WTI 국제유가", "usd"),
]

MACRO_KILL_SWITCHES = [
    {
        "key": "^TNX",
        "name": "미 10년물 국채금리",
        "op": ">=",
        "threshold": 5.25,
        "warn_margin_pct": 3.0,
        "unit": "pct",
        "desc": "금리 5.25% 돌파 (전력·성장주 밸류 압박)",
    },
    {
        "key": "KRW=X",
        "name": "원/달러 환율",
        "op": ">=",
        "threshold": 1480.0,
        "warn_margin_pct": 2.0,
        "unit": "fx",
        "desc": "환율 1,480원 돌파 (외국인 수급 이탈 경계)",
    },
]


def load_registry() -> Dict[str, Any]:
    return json.loads(REGISTRY_PATH.read_text(encoding="utf-8"))


def calc_metrics_from_series(closes: List[float], dates: List[str]) -> Optional[Dict[str, Any]]:
    valid = [(d, float(c)) for d, c in zip(dates, closes) if c is not None and c == c and float(c) > 0]
    if not valid:
        return None
    last_date, last_price = valid[-1]
    prev_1d = valid[-2][1] if len(valid) >= 2 else None
    prev_5d = valid[-6][1] if len(valid) >= 6 else (valid[0][1] if len(valid) >= 2 else None)
    prev_20d = valid[-21][1] if len(valid) >= 21 else (valid[0][1] if len(valid) >= 2 else None)
    high_52w = max(p for _, p in valid[-252:]) if valid else last_price

    def pct(cur: float, ref: Optional[float]) -> Optional[float]:
        if ref is None or ref == 0:
            return None
        return ((cur - ref) / ref) * 100.0

    return {
        "date": last_date,
        "price": round(last_price, 4),
        "chg_1d": round(pct(last_price, prev_1d), 2) if pct(last_price, prev_1d) is not None else None,
        "chg_5d": round(pct(last_price, prev_5d), 2) if pct(last_price, prev_5d) is not None else None,
        "chg_1m": round(pct(last_price, prev_20d), 2) if pct(last_price, prev_20d) is not None else None,
        "from_52w_high": round(pct(last_price, high_52w), 2) if high_52w else None,
    }


def fetch_via_yfinance(symbol: str) -> Optional[Dict[str, Any]]:
    try:
        import yfinance as yf

        hist = yf.Ticker(symbol).history(period="1y", auto_adjust=False)
        if hist is None or hist.empty or "Close" not in hist.columns:
            return None
        closes = hist["Close"].dropna()
        if closes.empty:
            return None
        dates = [idx.strftime("%Y-%m-%d") for idx in closes.index]
        res = calc_metrics_from_series(closes.tolist(), dates)
        if res:
            res["source"] = "YF"
        return res
    except Exception:
        return None


def fetch_korea_ticker(code: str, yf_symbol: str) -> Optional[Dict[str, Any]]:
    try:
        import FinanceDataReader as fdr

        start = (dt.date.today() - dt.timedelta(days=380)).strftime("%Y-%m-%d")
        df = fdr.DataReader(code, start)
        if df is not None and not df.empty and "Close" in df.columns:
            closes = df["Close"].dropna()
            if not closes.empty:
                dates = [idx.strftime("%Y-%m-%d") for idx in closes.index]
                res = calc_metrics_from_series(closes.tolist(), dates)
                if res:
                    res["source"] = "FDR"
                    return res
    except Exception:
        pass
    return fetch_via_yfinance(yf_symbol)


def _parse_int(val: Any) -> int:
    if val is None:
        return 0
    s = str(val).replace(",", "").replace("+", "").strip()
    try:
        return int(float(s))
    except ValueError:
        return 0


def fetch_naver_investor_flow(code: str) -> Optional[Dict[str, Any]]:
    url = f"https://m.stock.naver.com/api/stock/{code}/trend"
    try:
        r = requests.get(url, headers={"User-Agent": "Mozilla/5.0"}, timeout=7)
        if r.status_code != 200:
            return None
        rows = r.json()
        if not isinstance(rows, list) or not rows:
            return None
        top5 = rows[:5]
        frgn_5d_qty = sum(_parse_int(x.get("foreignerPureBuyQuant")) for x in top5)
        inst_5d_qty = sum(_parse_int(x.get("organPureBuyQuant")) for x in top5)
        # Approximate KRW value in 억원 using each day's close price
        frgn_5d_eok = sum(
            _parse_int(x.get("foreignerPureBuyQuant")) * _parse_int(x.get("closePrice"))
            for x in top5
        ) / 1e8
        inst_5d_eok = sum(
            _parse_int(x.get("organPureBuyQuant")) * _parse_int(x.get("closePrice"))
            for x in top5
        ) / 1e8

        consec_frgn_sell = 0
        for x in rows:
            if _parse_int(x.get("foreignerPureBuyQuant")) < 0:
                consec_frgn_sell += 1
            else:
                break

        latest = rows[0]
        return {
            "date": latest.get("bizdate", ""),
            "frgn_hold_ratio": latest.get("foreignerHoldRatio", "—"),
            "frgn_5d_qty": frgn_5d_qty,
            "inst_5d_qty": inst_5d_qty,
            "frgn_5d_eok": round(frgn_5d_eok, 1),
            "inst_5d_eok": round(inst_5d_eok, 1),
            "consec_frgn_sell_days": consec_frgn_sell,
        }
    except Exception:
        return None


def read_investbot_dram_spot() -> Optional[Dict[str, Any]]:
    if not DRAM_SPOT_CSV.is_file():
        return None
    try:
        rows_by_prod: Dict[str, List[Tuple[str, float, float]]] = {}
        with DRAM_SPOT_CSV.open("r", encoding="utf-8", errors="ignore") as f:
            reader = csv.reader(f)
            for row in reader:
                if len(row) < 8 or not re.match(r"^\d{4}-\d{2}-\d{2}$", row[0].strip()):
                    continue
                d_str = row[0].strip()
                prod = row[1].strip()
                try:
                    avg = float(row[6])
                    chg = float(row[7])
                except ValueError:
                    continue
                rows_by_prod.setdefault(prod, []).append((d_str, avg, chg))
        summary = []
        latest_date = ""
        for target in ["DDR5 16Gb (2Gx8) 4800/5600", "DDR4 16Gb (2Gx8) 3200", "DDR4 8Gb (1Gx8) 3200"]:
            pts = sorted(rows_by_prod.get(target, []))
            if not pts:
                continue
            d_last, p_last, c_last = pts[-1]
            latest_date = max(latest_date, d_last)
            p_prev20 = pts[-21][1] if len(pts) >= 21 else pts[0][1]
            chg_1m = ((p_last - p_prev20) / p_prev20 * 100.0) if p_prev20 > 0 else 0.0
            summary.append({
                "product": target,
                "date": d_last,
                "avg_usd": round(p_last, 3),
                "chg_1d": round(c_last, 2),
                "chg_1m": round(chg_1m, 2),
            })
        return {"latest_date": latest_date, "items": summary} if summary else None
    except Exception:
        return None


def read_investbot_customs_cache() -> Optional[Dict[str, Any]]:
    if not CUSTOMS_CACHE_JSON.is_file():
        return None
    try:
        data = json.loads(CUSTOMS_CACHE_JSON.read_text(encoding="utf-8"))
        if not isinstance(data, dict) or not data:
            return None
        ym = sorted(data.keys())[-1]
        bucket = data[ym]
        # pick highest populated period ('3' > '2' > '1')
        for p_key, p_lbl in [("3", "월 전체"), ("2", "1~20일"), ("1", "1~10일")]:
            vals = bucket.get(p_key, {})
            if vals and vals.get("반도체", 0) > 0:
                return {
                    "yyyymm": ym,
                    "period": p_lbl,
                    "total_usd_b": round(vals.get("전체(수출총액)", 0) / 1e6, 2),
                    "semi_usd_b": round(vals.get("반도체", 0) / 1e6, 2),
                    "ship_usd_b": round(vals.get("선박", 0) / 1e6, 2),
                    "comp_usd_b": round(vals.get("컴퓨터주변기기", 0) / 1e6, 2),
                }
        return None
    except Exception:
        return None


def fmt_price(price: Optional[float], unit: str) -> str:
    if price is None:
        return "조회 불가"
    u = unit.lower()
    if u == "krw":
        return f"{int(round(price)):,}원"
    if u == "usd":
        return f"${price:,.2f}"
    if u == "eur":
        return f"€{price:,.2f}"
    if u == "jpy":
        return f"¥{int(round(price)):,}"
    if u == "pct":
        return f"{price:.2f}%"
    if u == "fx":
        return f"{price:,.1f}원"
    return f"{price:,.2f}"


def fmt_pct(val: Optional[float]) -> str:
    if val is None:
        return "—"
    sign = "+" if val > 0 else ""
    return f"{sign}{val:.2f}%"


def fmt_eok(val: Optional[float]) -> str:
    if val is None:
        return "—"
    sign = "+" if val > 0 else ""
    return f"{sign}{val:,.0f}억"


def evaluate_kill_switches(
    registry: Dict[str, Any], records: Dict[str, Dict[str, Any]], flows: Dict[str, Dict[str, Any]]
) -> List[Dict[str, str]]:
    alerts: List[Dict[str, str]] = []
    rules = []
    for item in registry.get("anchored_items", []):
        ks = item.get("kill_switch")
        if ks and ks.get("threshold") is not None:
            rules.append({
                "key": item["code"],
                "name": f"{item['name']} ({'★보유' if item.get('held') else item['sector']})",
                "op": ks.get("op", "<"),
                "threshold": float(ks["threshold"]),
                "warn_margin_pct": 3.0 if item["sector"] == "메모리" else 5.0,
                "unit": item["unit"],
                "desc": ks.get("desc", ""),
            })
    rules.extend(MACRO_KILL_SWITCHES)

    for rule in rules:
        rec = records.get(rule["key"])
        fl = flows.get(rule["key"])
        flow_str = ""
        if fl:
            flow_str = f" · 외인5D {fmt_eok(fl['frgn_5d_eok'])}"
            if fl["consec_frgn_sell_days"] >= 3:
                flow_str += f"({fl['consec_frgn_sell_days']}일연속↓)"
        if not rec or rec.get("price") is None:
            alerts.append({
                "name": rule["name"],
                "current": "조회 불가",
                "threshold": fmt_price(rule["threshold"], rule["unit"]),
                "status": "⚪ 확인 필요",
                "desc": rule["desc"],
            })
            continue
        cur = float(rec["price"])
        thr = float(rule["threshold"])
        margin = float(rule["warn_margin_pct"]) / 100.0
        triggered = (cur < thr) if rule["op"] == "<" else (cur >= thr)
        if triggered:
            status = "🔴 발동 (즉시 재검토)"
        else:
            near = (cur <= thr * (1.0 + margin)) if rule["op"] == "<" else (cur >= thr * (1.0 - margin))
            status = "🟡 주의 (임계 근접)" if near else "🟢 안전"
        alerts.append({
            "name": rule["name"],
            "current": f"{fmt_price(cur, rule['unit'])} ({rec.get('date', '')}){flow_str}",
            "threshold": fmt_price(thr, rule["unit"]),
            "status": status,
            "desc": rule["desc"],
        })
    return alerts


def evaluate_all_sector_triggers(
    registry: Dict[str, Any], records: Dict[str, Dict[str, Any]]
) -> List[Dict[str, Any]]:
    rows: List[Dict[str, Any]] = []
    for item in registry.get("anchored_items", []):
        tier = str(item.get("tier", ""))
        # Skip pure ETFs / 4군 avoid from buy trigger alert table (still tracked in prices!)
        if "4군" in tier or "축소" in tier or ("ETF" in item.get("name", "")):
            continue
        if item.get("sub_sector") == "1-8_지주ETF" and ("SOL" in item.get("name", "") or "HANARO" in item.get("name", "")):
            continue
        code = item["code"]
        rec = records.get(code)
        p10 = float(item["p10"])
        bear = float(item["bear"])
        base = float(item["base"])
        bull = float(item["bull"])
        div_y = float(item.get("div_yield", 0.0))

        if not rec or rec.get("price") is None:
            continue
        cur = float(rec["price"])
        gap_pct = ((cur - p10) / p10) * 100.0 if p10 > 0 else 0.0
        r_bull = (bull - cur) / cur
        r_base = (base - cur) / cur
        r_bear = (bear - cur) / cur
        live_ev = (0.20 * r_bull + 0.50 * r_base + 0.30 * r_bear + div_y) * 100.0
        live_rr = (r_base / abs(r_bear)) if r_bear < 0 else 9.99

        if cur <= p10:
            status = "🟢 진입가 도달"
            rank_bucket = 0
        elif gap_pct <= 5.0:
            status = "🟡 5% 내 근접"
            rank_bucket = 1
        else:
            status = "⚪ 대기"
            rank_bucket = 2

        rows.append({
            "sector": item["sector"],
            "sub_sector": item["sub_sector"],
            "formula_id": item["formula_id"],
            "tier": tier,
            "code": code,
            "name": item["name"],
            "held": bool(item.get("held", False)),
            "unit": item["unit"],
            "price": cur,
            "chg_1d": rec.get("chg_1d"),
            "p10": p10,
            "gap_pct": round(gap_pct, 2),
            "live_rr": round(live_rr, 2),
            "live_tsr_ev": round(live_ev, 2),
            "status": status,
            "rank_bucket": rank_bucket,
            "sector_kpi": item.get("sector_kpi", ""),
            "sector_trap": item.get("sector_trap", ""),
        })

    rows.sort(key=lambda x: (x["rank_bucket"], -x["live_rr"], -x["live_tsr_ev"]))
    return rows


def build_markdown(
    now_str: str,
    macro_rows: List[Tuple[str, str, Optional[Dict[str, Any]]]],
    registry: Dict[str, Any],
    records: Dict[str, Dict[str, Any]],
    flows: Dict[str, Dict[str, Any]],
    ks_rows: List[Dict[str, str]],
    bt_rows: List[Dict[str, Any]],
    dram_spot: Optional[Dict[str, Any]],
    customs: Optional[Dict[str, Any]],
    success_count: int,
    total_count: int,
) -> str:
    lines: List[str] = []
    lines.append(f"- **자동 스냅샷 기준 시각**: {now_str} (수집 성공: **`{success_count} / {total_count}`** 종목 · 수급 **`{len(flows)}`** 종목 · SSOT: `universe_registry.json` 통일 `20/50/30`)")
    lines.append("")

    # 1. Kill-Switch
    lines.append("### 🚦 정량 Kill-Switch 자동 체크 (외인 5일 수급 통합)")
    lines.append("")
    lines.append("| 항목 | 최신 실측치 (수급 포함) | 임계 기준 | 판정 상태 | 체크 내용 |")
    lines.append("| --- | :---: | :---: | :---: | --- |")
    for a in ks_rows:
        lines.append(f"| **{a['name']}** | {a['current']} | {a['threshold']} | {a['status']} | {a['desc']} |")

    # 2. Cross-Sector P(1.0) Top 18 Radar
    lines.append("")
    lines.append("### 🎯 5대 전 섹터 통합 `P(1.0)` 진입가 레이더 & 실시간 손익비 Top 18 (`20/50/30` 통일)")
    lines.append("")
    lines.append("| 섹터 (세부 분야) | 종목명 | 최신가 (`1D`) | `P(1.0)` | 괴리율 | 실시간 `R/R` | 통일 `TSR EV` | 상태 | 핵심 KPI |")
    lines.append("| --- | --- | :---: | :---: | :---: | :---: | :---: | :---: | --- |")
    shown = [r for r in bt_rows if r["rank_bucket"] <= 1]
    rest = [r for r in bt_rows if r["rank_bucket"] == 2]
    radar_list = (shown + rest)[:18]
    for r in radar_list:
        star = "★" if r["held"] else ""
        kpi_short = r["sector_kpi"].split("|")[-1].strip()[:36]
        lines.append(
            f"| {r['sector']} · `{r['sub_sector'].split('_', 1)[-1]}` | **{star}{r['name']}** | "
            f"{fmt_price(r['price'], r['unit'])} ({fmt_pct(r['chg_1d'])}) | **{fmt_price(r['p10'], r['unit'])}** | "
            f"{fmt_pct(r['gap_pct'])} | `{r['live_rr']:.2f}배` | `{r['live_tsr_ev']:+.1f}%` | {r['status']} | {kpi_short} |"
        )

    # 3. Foreign/Inst 5D Flow Table
    if flows:
        lines.append("")
        lines.append("### 💰 국내 보유 · 1군 핵심 외국인·기관 5거래일 누적 수급 (`Naver JSON`)")
        lines.append("")
        lines.append("| 섹터 | 종목명 | 기준일 | 외인 보유율 | 외인 `5D` (추정) | 기관 `5D` (추정) | 외인 연속순매도 |")
        lines.append("| :---: | --- | :---: | :---: | :---: | :---: | :---: |")
        items_by_code = {x["code"]: x for x in registry.get("anchored_items", []) + registry.get("extra_watch_items", [])}
        for code, fl in sorted(flows.items(), key=lambda kv: (0 if items_by_code.get(kv[0], {}).get("held") else 1, kv[1]["frgn_5d_eok"])):
            meta = items_by_code.get(code, {})
            star = "★" if meta.get("held") else ""
            c_days = f"⚠️ {fl['consec_frgn_sell_days']}일" if fl["consec_frgn_sell_days"] >= 3 else f"{fl['consec_frgn_sell_days']}일"
            lines.append(
                f"| {meta.get('sector', '')} | **{star}{meta.get('name', code)}** | {fl['date']} | "
                f"{fl['frgn_hold_ratio']} | {fmt_eok(fl['frgn_5d_eok'])} | {fmt_eok(fl['inst_5d_eok'])} | {c_days} |"
            )

    # 4. InvestBot Leading Indicators
    if dram_spot or customs:
        lines.append("")
        lines.append("### 🏭 `InvestBot` 연동 실물 선행지표 요약")
        lines.append("")
        if dram_spot:
            parts = [f"`{x['product']}` **${x['avg_usd']}** (`1D {x['chg_1d']:+.2f}%` · `1M {x['chg_1m']:+.1f}%`)" for x in dram_spot["items"]]
            lines.append(f"- **TrendForce DRAM 현물가** *(캐시 기준일 `{dram_spot['latest_date']}`)*: " + " · ".join(parts))
        if customs:
            lines.append(
                f"- **관세청 수출 캐시** *(`{customs['yyyymm']}` {customs['period']})*: "
                f"총수출 **`${customs['total_usd_b']}B`** · 반도체 **`${customs['semi_usd_b']}B`** · "
                f"컴퓨팅주변기기 `${customs['comp_usd_b']}B` · 선박 `${customs['ship_usd_b']}B`"
            )

    # 5. Macro table
    lines.append("")
    lines.append("### 🌐 거시 · 금리 · 환율 · 대표 지수")
    lines.append("")
    lines.append("| 지표 | 기준일 | 최신 수치 | 1D | 5D | 1M | 52주 고점 대비 |")
    lines.append("| --- | :---: | :---: | :---: | :---: | :---: | :---: |")
    for label, unit, rec in macro_rows:
        if rec:
            lines.append(
                f"| **{label}** | {rec['date']} | **{fmt_price(rec['price'], unit)}** | "
                f"{fmt_pct(rec['chg_1d'])} | {fmt_pct(rec['chg_5d'])} | {fmt_pct(rec['chg_1m'])} | {fmt_pct(rec['from_52w_high'])} |"
            )
        else:
            lines.append(f"| **{label}** | — | 조회 불가 | — | — | — | — |")

    # 6. Held 7 positions + Key sector quotes compact table
    lines.append("")
    lines.append("### 🛡️ 보유 7종목 · 섹터별 핵심 종목 시세 (`universe_registry.json` 전수)")
    lines.append("")
    lines.append("| 섹터 | 종목명 (`분류`) | 기준일 | 최신 종가 | 1D | 5D | 1M | 52주 고점 대비 |")
    lines.append("| :---: | --- | :---: | :---: | :---: | :---: | :---: | :---: |")
    all_items = registry.get("anchored_items", []) + registry.get("extra_watch_items", [])
    seen = set()
    # Held first, then core watch/benchmark
    ordered = sorted(all_items, key=lambda x: (0 if x.get("held") else 1, x.get("sector", ""), x.get("sub_sector", "")))
    for item in ordered:
        c = item["code"]
        if c in seen:
            continue
        seen.add(c)
        rec = records.get(c)
        if not rec:
            continue
        star = "★" if item.get("held") else ""
        u = item.get("unit") or item.get("currency", "KRW").lower()
        lines.append(
            f"| {item['sector']} | **{star}{item['name']}** (`{item['tier'][:10]}`) | {rec['date']} | "
            f"**{fmt_price(rec['price'], u)}** | {fmt_pct(rec['chg_1d'])} | {fmt_pct(rec['chg_5d'])} | "
            f"{fmt_pct(rec['chg_1m'])} | {fmt_pct(rec['from_52w_high'])} |"
        )
    return "\n".join(lines)


def update_dashboard(md_block: str, now_str: str) -> bool:
    if not DASHBOARD_FILE.exists():
        return False
    text = DASHBOARD_FILE.read_text(encoding="utf-8")
    # Auto-sync header update timestamp
    text = re.sub(
        r"(> - \*\*최종 업데이트\*\*: ).*",
        rf"\g<1>{now_str} (`universe_registry.json` 전 섹터 자동 연동)",
        text,
        count=1,
    )
    pattern = re.compile(re.escape(AUTO_START) + r".*?" + re.escape(AUTO_END), flags=re.DOTALL)
    if not pattern.search(text):
        return False
    replacement = f"{AUTO_START}\n{md_block}\n{AUTO_END}"
    DASHBOARD_FILE.write_text(pattern.sub(lambda _: replacement, text, count=1), encoding="utf-8")
    return True


def main() -> int:
    LOGDIR.mkdir(parents=True, exist_ok=True)
    now = dt.datetime.now(KST)
    now_str = now.strftime("%Y-%m-%d %H:%M KST")
    today_tag = now.strftime("%Y%m%d")

    registry = load_registry()
    records: Dict[str, Dict[str, Any]] = {}
    macro_rows: List[Tuple[str, str, Optional[Dict[str, Any]]]] = []
    success_count = 0
    total_count = len(MACRO_TICKERS)

    for sym, label, unit in MACRO_TICKERS:
        rec = fetch_via_yfinance(sym)
        if rec:
            records[sym] = rec
            success_count += 1
        macro_rows.append((label, unit, rec))

    all_items = registry.get("anchored_items", []) + registry.get("extra_watch_items", [])
    seen_codes = set()
    flow_targets: List[str] = []
    for item in all_items:
        code = item["code"]
        if code in seen_codes:
            continue
        seen_codes.add(code)
        total_count += 1
        yf_sym = item["yf"]
        is_kr = bool(re.fullmatch(r"\d{5}[0-9A-Z]", code))
        rec = fetch_korea_ticker(code, yf_sym) if is_kr else fetch_via_yfinance(yf_sym)
        if rec:
            records[code] = rec
            success_count += 1
        # Collect investor flow for held + 1군 + key KR watch (skip ETFs)
        tier = str(item.get("tier", ""))
        if is_kr and ("ETF" not in item.get("name", "") and "SOL" not in item.get("name", "") and "HANARO" not in item.get("name", "")):
            if item.get("held") or ("1군" in tier) or code in ("014680", "319660", "298040", "267260", "062040", "353200", "007660"):
                flow_targets.append(code)

    flows: Dict[str, Dict[str, Any]] = {}
    for code in flow_targets:
        fl = fetch_naver_investor_flow(code)
        if fl:
            flows[code] = fl
        time.sleep(0.08)

    dram_spot = read_investbot_dram_spot()
    customs = read_investbot_customs_cache()
    ks_rows = evaluate_kill_switches(registry, records, flows)
    bt_rows = evaluate_all_sector_triggers(registry, records)

    md_block = build_markdown(
        now_str, macro_rows, registry, records, flows, ks_rows, bt_rows, dram_spot, customs, success_count, total_count
    )

    latest_md = LOGDIR / "quant_snapshot_latest.md"
    latest_md.write_text(f"# 📊 정량 시장 · 전 섹터 통합 자동 스냅샷 ({today_tag})\n\n{md_block}\n", encoding="utf-8")

    payload = {
        "generated_at": now_str,
        "date": today_tag,
        "success_count": success_count,
        "total_count": total_count,
        "kill_switches": ks_rows,
        "buy_triggers": bt_rows,
        "investor_flows": flows,
        "dram_spot": dram_spot,
        "customs_cache": customs,
        "records": records,
    }
    (LOGDIR / "quant_snapshot_latest.json").write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    (LOGDIR / f"quant_snapshot_{today_tag}.json").write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")

    updated_dashboard = update_dashboard(md_block, now_str) if success_count > 0 else False
    print(
        f"[QUANT] Done at {now_str} | fetched={success_count}/{total_count} | "
        f"triggers={len(bt_rows)} | flows={len(flows)} | dram={'OK' if dram_spot else 'N/A'} | "
        f"customs={'OK' if customs else 'N/A'} | dashboard_updated={updated_dashboard}"
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
