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
    ("005930", "005930.KS", "삼성전자 (★보유 · 1군 메모리)"),
    ("005935", "005935.KS", "삼성전자우 (1군 · 교체1순위)"),
    ("000660", "000660.KS", "SK하이닉스 (★보유 · 1군 메모리)"),
    ("476260", "476260.KS", "HANARO 반도체핵심공정주도주 (★보유 · ETF)"),
    ("0167A0", "0167A0.KS", "SOL AI반도체TOP2플러스 (★보유 · ETF 축소권고)"),
    ("101160", "101160.KQ", "월덱스 (1군 신규1순위 · 파츠)"),
    ("104830", "104830.KQ", "원익머트리얼즈 (1군 · 특수가스)"),
    ("402340", "402340.KS", "SK스퀘어 (1군 · SKH 지주)"),
    ("014680", "014680.KS", "한솔케미칼 (2군 1순위 · 소재)"),
    ("319660", "319660.KQ", "피에스케이 (2군 1순위 · 장비)"),
    ("005290", "005290.KQ", "동진쎄미켐 (2군 · PR 소재)"),
    ("357780", "357780.KQ", "솔브레인 (2군 · 식각소재)"),
    ("058470", "058470.KQ", "리노공업 (2군 · 테스트소켓)"),
    ("095340", "095340.KQ", "ISC (2군 · AI소켓)"),
    ("089970", "089970.KQ", "브이엠 (3군 위성 · 전공정장비)"),
    ("388210", "388210.KQ", "씨엠티엑스 (3군 조건부 · 4Q OPM 25%+)"),
    ("166090", "166090.KQ", "하나머티리얼즈 (3군 위성 · 파츠)"),
    ("098120", "098120.KQ", "마이크로컨텍솔 (3군 위성 · 소켓)"),
    ("084370", "084370.KQ", "유진테크 (3군 · 전공정장비)"),
    ("425420", "425420.KQ", "티에프이 (3군 · 소켓)"),
    ("092870", "092870.KQ", "엑시콘 (4군 경계 · 추격금지)"),
    ("003160", "003160.KS", "디아이 (4군 경계 · 추격금지)"),
    ("183300", "183300.KQ", "코미코 (사전제외 · 관찰)"),
    ("424980", "424980.KQ", "마이크로투나노 (사전제외 · 관찰)"),
    ("356860", "356860.KQ", "티엘비 (관찰 · PCB)"),
    ("214450", "214450.KQ", "파마리서치 (관찰 · 에스테틱)"),
    ("353200", "353200.KS", "대덕전자 (PCB)"),
    ("007660", "007660.KS", "이수페타시스 (★관심 · PCB)"),
    ("009150", "009150.KS", "삼성전기 (PCB)"),
    ("222800", "222800.KQ", "심텍 (★관심 · PCB)"),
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

MEMORY_BUY_TRIGGERS = [
    {"key": "101160", "tier": "1군 (신규1순위)", "name": "월덱스", "target": 24400.0, "unit": "krw", "note": "순현금 41.8% · VIP+AVI 23.1% · 3 ~ 5% 분할"},
    {"key": "104830", "tier": "1군", "name": "원익머트리얼즈", "target": 31250.0, "unit": "krw", "note": "3Q 순현금 전환 · PBR 0.71x 분할"},
    {"key": "005935", "tier": "1군 (교체1순위)", "name": "삼성전자우", "target": 149500.0, "unit": "krw", "note": "배당 5.25% 투명계단 · 1월말 우선주 소각 확인"},
    {"key": "402340", "tier": "1군 (조건부)", "name": "SK스퀘어", "target": 707250.0, "unit": "krw", "note": "12/31 우시 통과 + 70만 이하 시만 부분 스왑"},
    {"key": "014680", "tier": "2군 (1순위)", "name": "한솔케미칼", "target": 173500.0, "unit": "krw", "note": "10년 OPM 15%+ · 5.1% 순수소각 · 소재 최우선"},
    {"key": "319660", "tier": "2군 (장비1순위)", "name": "피에스케이", "target": 80250.0, "unit": "krw", "note": "특허 완승 · 모회사 절반 값 · S.6088 제외 확인"},
    {"key": "005290", "tier": "2군", "name": "동진쎄미켐", "target": 31750.0, "unit": "krw", "note": "정상화 PER 9.5 ~ 10x · 혜주 766억 확인"},
    {"key": "357780", "tier": "2군", "name": "솔브레인", "target": 220000.0, "unit": "krw", "note": "인산 독점 · 풋부채 674억·회장 담보 감시"},
    {"key": "058470", "tier": "2군", "name": "리노공업", "target": 48250.0, "unit": "krw", "note": "불황 OPM 45% · 4Q 매출 1,000억 회복 확인"},
    {"key": "095340", "tier": "2군", "name": "ISC", "target": 99500.0, "unit": "krw", "note": "AI 소켓 1위 · 유휴현금 2,800억"},
    {"key": "MU", "tier": "2군", "name": "Micron", "target": 680.0, "unit": "usd", "note": "한국 투톱 대비 P/B 할증 축소 확인"},
    {"key": "089970", "tier": "3군 (위성)", "name": "브이엠", "target": 33750.0, "unit": "krw", "note": "무차입+PEF 해소 · SKH Y1 대형수주 확인"},
    {"key": "388210", "tier": "3군 (조건부)", "name": "씨엠티엑스", "target": 35250.0, "unit": "krw", "note": "4Q OPM 25%+ 증명 전 매수 금지"},
    {"key": "166090", "tier": "3군 (위성)", "name": "하나머티리얼즈", "target": 39750.0, "unit": "krw", "note": "OPM 28.6% 1위 · 베트남 보증으로 3 ~ 5% 상한"},
    {"key": "098120", "tier": "3군 (위성)", "name": "마이크로컨텍솔", "target": 32750.0, "unit": "krw", "note": "4Q 연간 OCF 70%+ 정상화 확인 필수"},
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


def evaluate_buy_triggers(records: Dict[str, Dict[str, Any]]) -> List[Dict[str, str]]:
    rows: List[Dict[str, str]] = []
    for item in MEMORY_BUY_TRIGGERS:
        rec = records.get(item["key"])
        if not rec or rec.get("price") is None:
            rows.append({
                "tier": item["tier"],
                "name": item["name"],
                "current": "조회 불가",
                "target": fmt_price(item["target"], item["unit"]),
                "gap": "—",
                "status": "⚪ 확인 필요",
                "note": item["note"],
            })
            continue
        cur = float(rec["price"])
        tgt = float(item["target"])
        gap_pct = ((cur - tgt) / tgt) * 100.0 if tgt > 0 else 0.0
        if cur <= tgt:
            status = "🟢 진입가 도달"
        elif gap_pct <= 5.0:
            status = "🟡 진입 근접 (5% 내)"
        else:
            status = "⚪ 대기"
        rows.append({
            "tier": item["tier"],
            "name": item["name"],
            "current": f"{fmt_price(cur, item['unit'])} ({fmt_pct(rec.get('chg_1d'))})",
            "target": fmt_price(tgt, item["unit"]),
            "gap": fmt_pct(gap_pct),
            "status": status,
            "note": item["note"],
        })
    return rows


def build_markdown(
    now_str: str,
    macro_rows: List[Tuple[str, str, Optional[Dict[str, Any]]]],
    global_rows: List[Tuple[str, str, Optional[Dict[str, Any]]]],
    kr_rows: List[Tuple[str, Optional[Dict[str, Any]]]],
    ks_rows: List[Dict[str, str]],
    bt_rows: List[Dict[str, str]],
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
    lines.append("### 🎯 메모리 핵심 종목 매수 진입가(`P1.0`) 자동 레이더 (`2026-12-27` 정본 기준)")
    lines.append("")
    lines.append("| 군 | 종목명 | 최신 종가 (1D) | 진입가 `P(1.0)` | 괴리율 | 상태 | 핵심 조건 |")
    lines.append("| :---: | --- | :---: | :---: | :---: | :---: | --- |")
    for b in bt_rows:
        lines.append(
            f"| {b['tier']} | **{b['name']}** | {b['current']} | **{b['target']}** | {b['gap']} | {b['status']} | {b['note']} |"
        )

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
    lines.append("### 🇰🇷 국내 보유 7종목 · 핵심 관찰/피어 종목")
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
    bt_rows = evaluate_buy_triggers(records)
    md_block = build_markdown(now_str, macro_rows, global_rows, kr_rows, ks_rows, bt_rows, success_count, total_count)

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
        "buy_triggers": bt_rows,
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
