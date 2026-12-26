#!/usr/bin/env python3
"""
매일 05:30 데일리 브리핑 및 매주 일요일 09:00 주간 IC 복기 직전에 실행되는
정량 시장·거시·보유/관찰 종목 스냅샷 수집기 (Phase 2-A).

- 출력 1: scripts/logs/quant_snapshot_latest.md (에이전트 즉시 참조용)
- 출력 2: scripts/logs/quant_snapshot_latest.json & quant_snapshot_YYYYMMDD.json (주간 적중률 복기용)
- 출력 3: quant_dashboard.md 내 <!-- AUTO_QUANT_START --> ~ <!-- AUTO_QUANT_END --> 구간 자동 갱신
"""

from __future__ import annotations

import datetime as dt
import json
import os
import re
import sys
import warnings
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

warnings.filterwarnings("ignore")

WORKDIR = Path("/Users/jeongwoo/Documents/GitHub/record to text")
LOGDIR = WORKDIR / "scripts" / "logs"
DASHBOARD_FILE = WORKDIR / "quant_dashboard.md"
AUTO_START = "<!-- AUTO_QUANT_START -->"
AUTO_END = "<!-- AUTO_QUANT_END -->"

MACRO_TICKERS = [
    ("^TNX", "미 10년물 국채금리", "pct"),
    ("KRW=X", "원/달러 환율", "fx"),
    ("^SOX", "필라델피아 반도체(SOX)", "idx"),
    ("^KS11", "코스피(KOSPI)", "idx"),
    ("^KQ11", "코스닥(KOSDAQ)", "idx"),
    ("^VIX", "변동성 지수(VIX)", "idx"),
    ("CL=F", "WTI 국제유가", "usd"),
]

GLOBAL_TICKERS = [
    ("NVDA", "엔비디아 (AI)", "usd"),
    ("MU", "마이크론 (메모리)", "usd"),
    ("TSM", "TSMC (파운드리)", "usd"),
    ("GEV", "GE 버노바 (전력)", "usd"),
    ("ETN", "이튼 (전력)", "usd"),
    ("CRWD", "크라우드스트라이크 (보안)", "usd"),
    ("PANW", "팔로알토 (보안)", "usd"),
    ("COHR", "코히어런트 (광네트워킹)", "usd"),
    ("LITE", "루멘텀 (광네트워킹)", "usd"),
    ("RKLB", "로켓랩 (저궤도 우주)", "usd"),
    ("TTMI", "TTM테크놀로지스 (PCB)", "usd"),
    ("4062.T", "이비덴 (ABF 기판)", "jpy"),
]

KOREA_TICKERS = [
    ("005930", "005930.KS", "삼성전자 (★보유 · 메모리)"),
    ("000660", "000660.KS", "SK하이닉스 (★보유 · 메모리)"),
    ("476260", "476260.KS", "HANARO 반도체핵심공정주도주 (★보유 · ETF)"),
    ("0167A0", "0167A0.KS", "SOL AI반도체TOP2플러스 (★보유 · ETF)"),
    ("356860", "356860.KQ", "티엘비 (관찰 · PCB)"),
    ("214450", "214450.KQ", "파마리서치 (관찰 · 에스테틱)"),
    ("353200", "353200.KS", "대덕전자 (PCB)"),
    ("007660", "007660.KS", "이수페타시스 (★관심 · PCB)"),
    ("009150", "009150.KS", "삼성전기 (PCB)"),
    ("222800", "222800.KQ", "심텍 (★관심 · PCB)"),
    ("089970", "089970.KQ", "브이엠 (★관심 · 전공정 장비)"),
    ("183300", "183300.KQ", "코미코 (★관심 · 전공정 소재)"),
    ("388210", "388210.KQ", "씨엠티엑스 (★관심 · 전공정 파츠)"),
    ("092870", "092870.KQ", "엑시콘 (★관심 · 후공정 장비)"),
    ("424980", "424980.KQ", "마이크로투나노 (★관심 · 프로브카드)"),
    ("298040", "298040.KS", "효성중공업 (★관심 · 전력기기)"),
    ("267260", "267260.KS", "HD현대일렉트릭 (전력기기)"),
    ("001040", "001040.KS", "CJ (★보유 · 지주사)"),
    ("028260", "028260.KS", "삼성물산 (★보유 · 지주사)"),
    ("004150", "004150.KS", "한솔홀딩스 (지주사 · 상증세/소각)"),
    ("012630", "012630.KS", "HDC (★보유 · 지주사)"),
    ("000150", "000150.KS", "두산 (지주사 · AI CCL)"),
    ("007700", "007700.KS", "F&F홀딩스 (지주사 · 자사주/승계)"),
    ("000810", "000810.KS", "삼성화재 (지주사/금융 · 삼성전자 지분)"),
]

KILL_SWITCH_RULES = [
    {
        "key": "005930",
        "name": "삼성전자 (★보유)",
        "op": "<",
        "threshold": 170000.0,
        "warn_margin_pct": 3.0,
        "unit": "krw",
        "desc": "종가 17만 원 방어선 하향 이탈 여부",
    },
    {
        "key": "001040",
        "name": "CJ (★보유)",
        "op": "<",
        "threshold": 95000.0,
        "warn_margin_pct": 5.0,
        "unit": "krw",
        "desc": "종가 95,000원 하향 이탈 여부 (12/24 Bear 기준선)",
    },
    {
        "key": "028260",
        "name": "삼성물산 (★보유)",
        "op": "<",
        "threshold": 250000.0,
        "warn_margin_pct": 5.0,
        "unit": "krw",
        "desc": "종가 250,000원 하향 이탈 여부 (12/24 Bear 기준선)",
    },
    {
        "key": "012630",
        "name": "HDC (★보유)",
        "op": "<",
        "threshold": 18800.0,
        "warn_margin_pct": 5.0,
        "unit": "krw",
        "desc": "종가 18,800원 하향 이탈 여부 (12/24 Bear 기준선)",
    },
    {
        "key": "000660",
        "name": "SK하이닉스 (★보유)",
        "op": "<",
        "threshold": 1150000.0,
        "warn_margin_pct": 3.0,
        "unit": "krw",
        "desc": "종가 115만 원 방어선 하향 이탈 여부",
    },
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
        return calc_metrics_from_series(closes.tolist(), dates)
    except Exception:
        return None


def fetch_korea_ticker(code: str, yf_symbol: str) -> Optional[Dict[str, Any]]:
    # 1순위: FinanceDataReader (KRX 1차 종가 정밀도 우수)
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

    # 2순위: yfinance fallback
    res = fetch_via_yfinance(yf_symbol)
    if res:
        res["source"] = "YF"
    return res


def fmt_price(price: Optional[float], unit: str) -> str:
    if price is None:
        return "조회 불가"
    if unit == "krw":
        return f"{int(round(price)):,}원"
    if unit == "usd":
        return f"${price:,.2f}"
    if unit == "jpy":
        return f"¥{int(round(price)):,}"
    if unit == "pct":
        return f"{price:.2f}%"
    if unit == "fx":
        return f"{price:,.1f}원"
    return f"{price:,.2f}"


def fmt_pct(val: Optional[float]) -> str:
    if val is None:
        return "—"
    sign = "+" if val > 0 else ""
    return f"{sign}{val:.2f}%"


def evaluate_kill_switches(records: Dict[str, Dict[str, Any]]) -> List[Dict[str, str]]:
    alerts: List[Dict[str, str]] = []
    for rule in KILL_SWITCH_RULES:
        rec = records.get(rule["key"])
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
            "current": f"{fmt_price(cur, rule['unit'])} ({rec.get('date', '')})",
            "threshold": fmt_price(thr, rule["unit"]),
            "status": status,
            "desc": rule["desc"],
        })
    return alerts


def build_markdown(
    now_str: str,
    macro_rows: List[Tuple[str, str, Optional[Dict[str, Any]]]],
    global_rows: List[Tuple[str, str, Optional[Dict[str, Any]]]],
    kr_rows: List[Tuple[str, Optional[Dict[str, Any]]]],
    ks_rows: List[Dict[str, str]],
    success_count: int,
    total_count: int,
) -> str:
    lines: List[str] = []
    lines.append(f"- **자동 스냅샷 기준 시각**: {now_str} (수집 성공: **{success_count} / {total_count}** 종목)")
    lines.append("")
    lines.append("### 🚦 정량 Kill-Switch 자동 체크")
    lines.append("")
    lines.append("| 항목 | 최신 실측치 | 임계 기준 | 판정 상태 | 체크 내용 |")
    lines.append("| --- | :---: | :---: | :---: | --- |")
    for a in ks_rows:
        lines.append(f"| **{a['name']}** | {a['current']} | {a['threshold']} | {a['status']} | {a['desc']} |")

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

    lines.append("")
    lines.append("### 🇰🇷 국내 보유 3종목 · 핵심 관찰/피어 종목")
    lines.append("")
    lines.append("| 종목명 | 기준일 | 최신 종가 | 1D | 5D | 1M | 52주 고점 대비 |")
    lines.append("| --- | :---: | :---: | :---: | :---: | :---: | :---: |")
    for label, rec in kr_rows:
        if rec:
            lines.append(
                f"| **{label}** | {rec['date']} | **{fmt_price(rec['price'], 'krw')}** | "
                f"{fmt_pct(rec['chg_1d'])} | {fmt_pct(rec['chg_5d'])} | {fmt_pct(rec['chg_1m'])} | {fmt_pct(rec['from_52w_high'])} |"
            )
        else:
            lines.append(f"| **{label}** | — | 조회 불가 | — | — | — | — |")

    lines.append("")
    lines.append("### 🇺🇸🇯🇵 글로벌 5+1 섹터 대장주 (피어 벤치마크)")
    lines.append("")
    lines.append("| 종목명 | 기준일 | 최신 종가 | 1D | 5D | 1M | 52주 고점 대비 |")
    lines.append("| --- | :---: | :---: | :---: | :---: | :---: | :---: |")
    for label, unit, rec in global_rows:
        if rec:
            lines.append(
                f"| **{label}** | {rec['date']} | **{fmt_price(rec['price'], unit)}** | "
                f"{fmt_pct(rec['chg_1d'])} | {fmt_pct(rec['chg_5d'])} | {fmt_pct(rec['chg_1m'])} | {fmt_pct(rec['from_52w_high'])} |"
            )
        else:
            lines.append(f"| **{label}** | — | 조회 불가 | — | — | — | — |")

    return "\n".join(lines)


def update_dashboard_auto_section(md_block: str) -> bool:
    if not DASHBOARD_FILE.exists():
        return False
    text = DASHBOARD_FILE.read_text(encoding="utf-8")
    pattern = re.compile(
        re.escape(AUTO_START) + r".*?" + re.escape(AUTO_END),
        flags=re.DOTALL,
    )
    if not pattern.search(text):
        return False
    replacement = f"{AUTO_START}\n{md_block}\n{AUTO_END}"
    updated = pattern.sub(lambda _: replacement, text, count=1)
    DASHBOARD_FILE.write_text(updated, encoding="utf-8")
    return True


def main() -> int:
    LOGDIR.mkdir(parents=True, exist_ok=True)
    now = dt.datetime.now()
    now_str = now.strftime("%Y-%m-%d %H:%M KST")
    today_tag = now.strftime("%Y%m%d")

    records: Dict[str, Dict[str, Any]] = {}
    macro_rows: List[Tuple[str, str, Optional[Dict[str, Any]]]] = []
    global_rows: List[Tuple[str, str, Optional[Dict[str, Any]]]] = []
    kr_rows: List[Tuple[str, Optional[Dict[str, Any]]]] = []

    success_count = 0
    total_count = len(MACRO_TICKERS) + len(GLOBAL_TICKERS) + len(KOREA_TICKERS)

    for sym, label, unit in MACRO_TICKERS:
        rec = fetch_via_yfinance(sym)
        if rec:
            records[sym] = rec
            success_count += 1
        macro_rows.append((label, unit, rec))

    for sym, label, unit in GLOBAL_TICKERS:
        rec = fetch_via_yfinance(sym)
        if rec:
            records[sym] = rec
            success_count += 1
        global_rows.append((label, unit, rec))

    for code, yf_sym, label in KOREA_TICKERS:
        rec = fetch_korea_ticker(code, yf_sym)
        if rec:
            records[code] = rec
            success_count += 1
        kr_rows.append((label, rec))

    ks_rows = evaluate_kill_switches(records)
    md_block = build_markdown(now_str, macro_rows, global_rows, kr_rows, ks_rows, success_count, total_count)

    # 1) scripts/logs/quant_snapshot_latest.md 저장
    latest_md = LOGDIR / "quant_snapshot_latest.md"
    latest_md.write_text(
        f"# 📊 정량 시장 · 보유/관찰 종목 자동 스냅샷 ({today_tag})\n\n{md_block}\n",
        encoding="utf-8",
    )

    # 2) JSON 저장 (최신 + 일자별 히스토리 → 주간 적중률 복기 원천)
    payload = {
        "generated_at": now_str,
        "date": today_tag,
        "success_count": success_count,
        "total_count": total_count,
        "kill_switches": ks_rows,
        "records": records,
    }
    (LOGDIR / "quant_snapshot_latest.json").write_text(
        json.dumps(payload, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    (LOGDIR / f"quant_snapshot_{today_tag}.json").write_text(
        json.dumps(payload, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )

    # 3) quant_dashboard.md 자동 영역 업데이트 (1건 이상 성공 시 덮어쓰기; 0건이면 기존 숫자 보호)
    updated_dashboard = False
    if success_count > 0:
        updated_dashboard = update_dashboard_auto_section(md_block)
    else:
        print("[WARN] Network unavailable or 0 tickers fetched; preserving existing quant_dashboard.md auto section.")

    print(
        f"[QUANT] Done at {now_str} | fetched={success_count}/{total_count} | "
        f"dashboard_updated={updated_dashboard} | md={latest_md}"
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
