#!/usr/bin/env python3
"""
보유·핵심·관찰 국내 종목 OpenDART 공시 자동 스캔 & 가치투자 3단계 분류기.

- 1순위: /Users/jeongwoo/Documents/GitHub/InvestBot/.env (DART_API_KEY, 읽기 전용) +
         InvestBot/scrapers/dart_scraper.py (공식 OpenDART list.json 페이징 재사용)
- 2순위(폴백): API 키 미설정/장애 시 Naver Finance 종목별 공시 스크랩
- 분류 규칙:
  * 🔴 지뢰/희석: CB/BW/EB, 유상증자, 채무보증, 담보제공, 소송, 영업정지, 감자, 임원 매도 등
  * 🟢 촉매/환원: 단일판매/공급계약, 자기주식 취득/소각, 현금배당, 잠정실적, 신규시설투자 등
  * 🟡 지분/M&A: 대량보유(5%), 임원·주요주주 소유상황, 타법인주식, 합병/분할, 밸류업 등
- 출력:
  * scripts/logs/dart_filings_latest.md
  * scripts/logs/dart_filings_YYYYMMDD.json
- 텔레그램 알림: --notify-telegram 플래그가 명시된 경우에만 발송 (기본값 OFF)
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import os
import re
import sys
import time
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from zoneinfo import ZoneInfo

import requests
from bs4 import BeautifulSoup

WORKDIR = Path(__file__).resolve().parents[2]
LOGDIR = WORKDIR / "scripts" / "logs"
REGISTRY_PATH = WORKDIR / "대시보드" / "universe_registry.json"
INVESTBOT_DIR = WORKDIR.parent / "InvestBot"
INVESTBOT_ENV = INVESTBOT_DIR / ".env"
KST = ZoneInfo("Asia/Seoul")

RISK_PATTERNS = [
    r"전환사채", r"신주인수권부사채", r"교환사채", r"유상증자", r"무상감자", r"감자결정",
    r"채무보증", r"담보제공", r"소송등의제기", r"소송등의판결", r"영업정지", r"거래정지",
    r"횡령", r"배임", r"불성실공시", r"관리종목", r"회생절차", r"부도발생", r"해지",
    r"자본잠식", r"감사범위제한", r"부적정", r"의견거절", r"파생상품거래손실",
]
CATALYST_PATTERNS = [
    r"단일판매", r"공급계약", r"자기주식취득", r"자기주식소각", r"주식소각",
    r"현금ㆍ현물배당", r"현금배당", r"배당결정", r"매출액또는손익구조", r"영업\(잠정\)실적",
    r"신규시설투자", r"수주", r"특허권취득", r"기업가치제고계획",
]
GOVERNANCE_PATTERNS = [
    r"주식등의대량보유", r"임원ㆍ주요주주", r"타법인주식", r"합병", r"분할",
    r"영업양수", r"영업양도", r"최대주주변경", r"주요사항보고서", r"자기주식처분",
    r"영업실적.*전망", r"공정공시", r"투자판단관련주요경영사항",
]

NOISE_PATTERNS = [
    r"증권발행실적보고서", r"투자설명서", r"일괄신고추가서류", r"추가상장",
    r"기업설명회\(IR\)개최", r"주주총회소집공고", r"의결권대리행사",
]


def load_env_keys(env_path: Path, keys: List[str]) -> Dict[str, str]:
    found: Dict[str, str] = {}
    for k in keys:
        if os.environ.get(k):
            found[k] = os.environ[k].strip()
    if env_path.is_file():
        for raw in env_path.read_text(encoding="utf-8", errors="ignore").splitlines():
            line = raw.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            k, v = line.split("=", 1)
            k = k.strip()
            v = v.strip().strip('"').strip("'")
            if k in keys and k not in found and v:
                found[k] = v
    return found


def classify_filing(title: str) -> Tuple[str, int]:
    """(badge_label, priority_score) — 낮을수록 상단 노출."""
    t = re.sub(r"\s+", "", title)
    # 자기주식 처분은 희석/오버행 우려로 🟡 또는 주의
    if re.search(r"자기주식처분", t):
        return ("🟡 자사주처분/지분", 2)
    for pat in RISK_PATTERNS:
        if re.search(pat, t):
            return ("🔴 지뢰/희석 경보", 0)
    for pat in CATALYST_PATTERNS:
        if re.search(pat, t):
            return ("🟢 촉매/환원 호재", 1)
    for pat in GOVERNANCE_PATTERNS:
        if re.search(pat, t):
            return ("🟡 지분/M&A 변동", 2)
    for pat in NOISE_PATTERNS:
        if re.search(pat, t):
            return ("⚪ 일반/참고", 9)
    return ("⚪ 기타 공시", 4)


def load_kr_targets() -> List[Dict[str, Any]]:
    data = json.loads(REGISTRY_PATH.read_text(encoding="utf-8"))
    seen = set()
    targets: List[Dict[str, Any]] = []
    for item in data.get("anchored_items", []) + data.get("extra_watch_items", []):
        code = str(item.get("code", "")).strip()
        if not re.fullmatch(r"\d{5}[0-9A-Z]", code) or code in seen:
            continue
        # Exclude ETFs from corporate DART filing alerts
        if item.get("sub_sector") == "1-8_지주ETF" and ("ETF" in item.get("name", "") or "SOL" in item.get("name", "") or "HANARO" in item.get("name", "")):
            continue
        seen.add(code)
        targets.append(item)
    return targets


def fetch_via_investbot_opendart(
    targets: List[Dict[str, Any]], api_key: str, days: int
) -> Optional[List[Dict[str, Any]]]:
    if not INVESTBOT_DIR.is_dir():
        return None
    os.environ["DART_API_KEY"] = api_key
    if str(INVESTBOT_DIR) not in sys.path:
        sys.path.insert(0, str(INVESTBOT_DIR))
    try:
        from scrapers.dart_scraper import fetch_dart_disclosures  # type: ignore
    except Exception as exc:
        print(f"[WARN] InvestBot dart_scraper import failed: {exc}")
        return None

    names = [t["name"] for t in targets]
    codes = {t["name"]: t["code"] for t in targets}
    meta_by_code = {t["code"]: t for t in targets}
    meta_by_name = {t["name"]: t for t in targets}

    today = dt.datetime.now(KST).date()
    first = today - dt.timedelta(days=max(1, days - 1))

    try:
        rows = fetch_dart_disclosures(
            names, fetch_all=True, first=first, last=today, codes=codes, strict=True
        )
    except Exception as exc:
        print(f"[WARN] OpenDART query failed ({exc}); falling back to Naver notice.")
        return None

    out: List[Dict[str, Any]] = []
    seen = set()
    for r in rows:
        rcp = r.get("receipt", "")
        if rcp in seen:
            continue
        seen.add(rcp)
        m = meta_by_code.get(r.get("stock_code", "")) or meta_by_name.get(r.get("watched_name", ""), {})
        badge, prio = classify_filing(r.get("report_nm", ""))
        out.append({
            "date": r.get("date", ""),
            "receipt": rcp,
            "code": r.get("stock_code") or m.get("code", ""),
            "name": m.get("name") or r.get("watched_name") or r.get("keyword", ""),
            "sector": m.get("sector", ""),
            "sub_sector": m.get("sub_sector", ""),
            "held": bool(m.get("held", False)),
            "title": r.get("report_nm", ""),
            "filer": r.get("filer", ""),
            "link": r.get("link", ""),
            "badge": badge,
            "priority": prio,
            "source": "OpenDART",
        })
    return out


def fetch_via_naver_fallback(targets: List[Dict[str, Any]], days: int) -> List[Dict[str, Any]]:
    cutoff = (dt.datetime.now(KST).date() - dt.timedelta(days=days)).strftime("%Y.%m.%d")
    headers = {"User-Agent": "Mozilla/5.0"}
    out: List[Dict[str, Any]] = []
    for t in targets:
        url = f"https://finance.naver.com/item/news_notice.naver?code={t['code']}"
        try:
            res = requests.get(url, headers=headers, timeout=8)
            res.raise_for_status()
            soup = BeautifulSoup(res.content, "html.parser", from_encoding="euc-kr")
            for tr in soup.select("table.type6 tbody tr"):
                tds = tr.select("td")
                if len(tds) < 3:
                    continue
                a = tds[0].select_one("a")
                if not a:
                    continue
                title = a.get_text(strip=True)
                filer = tds[1].get_text(strip=True)
                d_str = tds[2].get_text(strip=True)
                if d_str < cutoff:
                    continue
                href = a.get("href", "")
                link = f"https://finance.naver.com{href}" if href.startswith("/") else href
                badge, prio = classify_filing(title)
                out.append({
                    "date": d_str.replace(".", "-"),
                    "receipt": "",
                    "code": t["code"],
                    "name": t["name"],
                    "sector": t.get("sector", ""),
                    "sub_sector": t.get("sub_sector", ""),
                    "held": bool(t.get("held", False)),
                    "title": title,
                    "filer": filer,
                    "link": link,
                    "badge": badge,
                    "priority": prio,
                    "source": "NaverNotice",
                })
            time.sleep(0.12)
        except Exception:
            continue
    return out


def build_markdown(now_str: str, source_name: str, days: int, target_count: int, filings: List[Dict[str, Any]]) -> str:
    sorted_filings = sorted(
        filings,
        key=lambda x: (x["priority"], 0 if x["held"] else 1, x["date"], x["name"]),
        reverse=False,
    )
    # Keep high-signal filings first; show counts
    cnt_red = sum(1 for x in sorted_filings if x["priority"] == 0)
    cnt_green = sum(1 for x in sorted_filings if x["priority"] == 1)
    cnt_yellow = sum(1 for x in sorted_filings if x["priority"] == 2)
    actionable = [x for x in sorted_filings if x["priority"] <= 4]

    lines = [
        f"# 📢 보유·워치리스트 OpenDART 핵심 공시 스캔 ({dt.datetime.now(KST).strftime('%Y%m%d')})",
        "",
        f"- **스캔 시각 / 소스**: `{now_str}` · **`{source_name}`** (최근 **`{days}`일** · 대상 국내 기업 **`{target_count}`개사**)",
        f"- **요약 집계**: 총 **`{len(filings)}`건** (`🔴 지뢰/희석 {cnt_red}건` · `🟢 촉매/환원 {cnt_green}건` · `🟡 지분/M&A {cnt_yellow}건`)",
        "",
    ]

    if not actionable:
        lines.append("- **직전 조회 기간 내 보유·워치리스트 주요 공시 없음.**")
    else:
        lines.extend([
            "| 일자 | 구분 | 섹터 | 종목명 | 공시 제목 | 제출인 | 원문 |",
            "| :---: | :---: | :---: | --- | --- | --- | :---: |",
        ])
        for f in actionable:
            star = "★" if f["held"] else ""
            short_title = f["title"].replace("|", "/")
            link_md = f"[DART]({f['link']})" if f["source"] == "OpenDART" else f"[공시]({f['link']})"
            lines.append(
                f"| {f['date']} | {f['badge']} | {f['sector']} | **{star}{f['name']}** (`{f['code']}`) | {short_title} | {f['filer']} | {link_md} |"
            )

    noise = [x for x in sorted_filings if x["priority"] > 4]
    if noise:
        lines.append("")
        lines.append(f"- 참고(일반/정기 공시 {len(noise)}건 제외): " + ", ".join(f"{x['name']}({x['title'][:18]})" for x in noise[:12]))
    return "\n".join(lines) + "\n"


def maybe_notify_telegram(filings: List[Dict[str, Any]], env: Dict[str, str]) -> None:
    alerts = [x for x in filings if x["priority"] <= 1]  # 🔴 or 🟢 only
    if not alerts:
        return
    sent_cache_path = LOGDIR / "dart_telegram_sent_receipts.json"
    sent_keys: set[str] = set()
    if sent_cache_path.is_file():
        try:
            raw_list = json.loads(sent_cache_path.read_text(encoding="utf-8"))
            if isinstance(raw_list, list):
                sent_keys = {str(x) for x in raw_list}
        except Exception:
            sent_keys = set()

    def _alert_key(a: Dict[str, Any]) -> str:
        return str(a.get("receipt") or f"{a.get('date')}|{a.get('code')}|{a.get('title')}")

    fresh_alerts = [a for a in alerts if _alert_key(a) not in sent_keys]
    if not fresh_alerts:
        print("[TELEGRAM] No new unsent 🔴/🟢 filings (dedup skipped).")
        return

    token = env.get("TELEGRAM_BOT_TOKEN", "")
    chat_id = env.get("TELEGRAM_CHAT_ID", "")
    if not token or not chat_id:
        print("[WARN] Telegram keys missing; skip notify.")
        return
    try:
        if str(INVESTBOT_DIR) not in sys.path:
            sys.path.insert(0, str(INVESTBOT_DIR))
        from telegram_transport import SafeTeleBot  # type: ignore
        bot = SafeTeleBot(token)
        msg_lines = [f"[DART 핵심 공시 알림 · {dt.datetime.now(KST).strftime('%Y-%m-%d %H:%M')}]"]
        batch = fresh_alerts[:15]
        for a in batch:
            star = "★" if a["held"] else ""
            msg_lines.append(f"{a['badge']} {star}{a['name']} — {a['title']} ({a['date']})\n{a['link']}")
        bot.send_message(chat_id, "\n".join(msg_lines))
        for a in batch:
            sent_keys.add(_alert_key(a))
        # Keep most recent 500 keys bounded
        sent_cache_path.write_text(
            json.dumps(sorted(sent_keys)[-500:], ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        print(f"[TELEGRAM] Sent {len(batch)} new filing alerts (total tracked={len(sent_keys)}).")
    except Exception as exc:
        print(f"[WARN] Telegram send failed: {exc}")


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--days", type=int, default=4, help="최근 조회 일수 (주말/연휴 포함 기본 4일)")
    parser.add_argument("--notify-telegram", action="store_true", help="🔴/🟢 공시만 텔레그램 발송 (기본 OFF)")
    args = parser.parse_args()

    LOGDIR.mkdir(parents=True, exist_ok=True)
    now = dt.datetime.now(KST)
    now_str = now.strftime("%Y-%m-%d %H:%M KST")
    today_tag = now.strftime("%Y%m%d")

    env = load_env_keys(INVESTBOT_ENV, ["DART_API_KEY", "TELEGRAM_BOT_TOKEN", "TELEGRAM_CHAT_ID"])
    targets = load_kr_targets()

    source_name = "OpenDART (InvestBot dart_scraper)"
    filings: Optional[List[Dict[str, Any]]] = None
    if env.get("DART_API_KEY"):
        filings = fetch_via_investbot_opendart(targets, env["DART_API_KEY"], args.days)

    if filings is None:
        source_name = "NaverNotice (폴백)"
        filings = fetch_via_naver_fallback(targets, args.days)

    md_text = build_markdown(now_str, source_name, args.days, len(targets), filings)
    latest_md = LOGDIR / "dart_filings_latest.md"
    latest_md.write_text(md_text, encoding="utf-8")

    payload = {
        "generated_at": now_str,
        "date": today_tag,
        "source": source_name,
        "days": args.days,
        "target_count": len(targets),
        "total_filings": len(filings),
        "risk_count": sum(1 for x in filings if x["priority"] == 0),
        "catalyst_count": sum(1 for x in filings if x["priority"] == 1),
        "governance_count": sum(1 for x in filings if x["priority"] == 2),
        "filings": filings,
    }
    (LOGDIR / "dart_filings_latest.json").write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    (LOGDIR / f"dart_filings_{today_tag}.json").write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")

    if args.notify_telegram:
        maybe_notify_telegram(filings, env)

    print(
        f"[DART] Done at {now_str} | source={source_name} | targets={len(targets)} | "
        f"filings={len(filings)} (red={payload['risk_count']}, green={payload['catalyst_count']}, yellow={payload['governance_count']})"
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
