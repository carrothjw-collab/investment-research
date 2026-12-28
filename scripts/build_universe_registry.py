#!/usr/bin/env python3
"""
5대 섹터 → 세부 분야(Sub-Sector) 계층형 기업 Pool + 밸류에이션 앵커 단일 SSOT 생성기.
- 기존 5대 정본(메모리 12/27 · 전력기기 12/27 · 지주사 12/24 · PCB 12/25 · 보안 12/25)의
  검증 완료 수치만 1원 오차 없이 통합해 universe_registry.json을 생성함.
- 모든 섹터 교차 비교용 기대수익률(EV)·Base R/R·P(1.0)는 통일 확률 20/50/30으로 산출함.
- 지주사(기존 25/50/25 등 비통일 확률)는 목표가를 보존한 채 통일 20/50/30으로 변환한
  첫 번째 valuation_history 브릿지 항목을 자동 기록함.
"""

from __future__ import annotations

import json
from datetime import date
from pathlib import Path
from typing import Any, Dict, List

WORKDIR = Path(__file__).resolve().parents[1]
OUT_PATH = WORKDIR / "universe_registry.json"
MEM_MODEL = Path(
    "/Users/jeongwoo/.gemini/antigravity-cli/brain/c6233445-1698-42a6-9dc6-accbe7b11d7b/scratch/cio_memory_20261227_model.json"
)

UNIFIED_PROBS = {"bull": 0.20, "base": 0.50, "bear": 0.30}

SECTOR_META: Dict[str, Dict[str, Any]] = {
    "메모리": {
        "anchor_report": "섹터분석/메모리/(20261227) 메모리 시나리오별 손익비 최우수 기업 투자 리포트.md",
        "pool_file": "섹터분석/메모리/메모리_기업_풀.md",
        "as_of_date": "2026-12-27",
        "price_date": "2026-12-24",
        "valuation_summary": "IDM: 27E BPS×Gordon P/B + 28E 정규화 PER | 소부장: 27E 사이클조정 PER (P vs Q 분리)",
        "sub_sectors": {
            "1-1_IDM": {"label": "IDM (메모리 본체)", "formula_id": "IDM_DUAL_PB_NORM_PER"},
            "1-2_전공정장비": {"label": "전공정 장비", "formula_id": "FE_EQUIP_CAPEX_PER"},
            "1-3_전공정소재": {"label": "전공정 소재 (가스·화학·PR)", "formula_id": "FE_MAT_Q_PER"},
            "1-4_소모품파츠": {"label": "전공정 소모품 파츠", "formula_id": "FE_PARTS_EXCASH_PER"},
            "1-5_후공정장비": {"label": "후공정 본딩·테스트장비", "formula_id": "BE_EQUIP_CYCLE_PER"},
            "1-6_테스트소켓": {"label": "테스트 소켓·프로브카드", "formula_id": "SOCKET_RND_PER"},
            "1-7_OSAT모듈유통": {"label": "OSAT·모듈·유통 (함정풀)", "formula_id": "EXCLUDED_TRAP"},
            "1-8_지주ETF": {"label": "메모리 지주·ETF", "formula_id": "HOLDING_ETF_LOOKTHROUGH"},
        },
    },
    "전력기기": {
        "anchor_report": "섹터분석/전력기기/(20261228) 전력기기 시나리오별 손익비 최우수 기업 투자 리포트.md",
        "as_of_date": "2026-12-28",
        "price_date": "2026-12-28",
        "valuation_summary": "37개사 전수 · 핵심 16개사 | 27E PER(잔고·B2B 보정) + 28~29E 정상화 OPM + PF SOTP + CABLE_EX_COPPER_EV",
        "sub_sectors": {
            "2-1_초고압송변전": {"label": "초고압 송변전 (변압기·차단기)", "formula_id": "GRID_HV_BACKLOG_PER"},
            "2-2_배전DC": {"label": "배전·데이터센터 전력인프라", "formula_id": "GRID_DIST_ADJ_PER"},
            "2-3_특수변압기": {"label": "신재생·ESS 특수변압기", "formula_id": "GRID_SPECIAL_PER"},
            "2-4_발전가스터빈": {"label": "발전·가스터빈", "formula_id": "POWER_GEN_BACKLOG_PER"},
            "2-5_초고압케이블": {"label": "초고압 케이블·송전선", "formula_id": "CABLE_EX_COPPER_EV"},
        },
    },
    "지주사": {
        "anchor_report": "섹터분석/지주사/(20261224) 지주사 시나리오별 손익비 최우수 기업 투자 리포트.md",
        "as_of_date": "2026-12-24",
        "price_date": "2026-12-24",
        "valuation_summary": "실질 SOTP NAV×(1-할인율) + 별도 배당커버리지 | 보험: P/EV + K-ICS (20/50/30 통일)",
        "sub_sectors": {
            "3-1_비상장합병이벤트": {"label": "핵심 비상장·합병 이벤트형", "formula_id": "HOLDING_SOTP_NAV"},
            "3-2_저PBR고배당환원": {"label": "저PBR·고배당 환원형", "formula_id": "HOLDING_SOTP_NAV"},
            "3-3_사업소재레버리지": {"label": "사업·첨단소재 레버리지형", "formula_id": "HOLDING_SOTP_NAV"},
            "3-4_금융보험지주": {"label": "금융·보험 지주형", "formula_id": "INSURANCE_PEV_KICS"},
            "3-5_재무증여함정": {"label": "재무·증여 함정풀", "formula_id": "EXCLUDED_TRAP"},
        },
    },
    "PCB": {
        "anchor_report": "섹터분석/PCB/(20261225) PCB 시나리오별 손익비 최우수 기업 투자 리포트.md",
        "as_of_date": "2026-12-25",
        "price_date": "2026-12-24",
        "valuation_summary": "글로벌 7사 11.94x 횡단 PER + 28E 증설 감가 BEP + OCF/OP·CB희석 강제 차감",
        "sub_sectors": {
            "4-1_대형종합": {"label": "대형 종합 (FC-BGA·MLCC)", "formula_id": "PCB_GLOBAL_XSEC_PER"},
            "4-2_AIMLB": {"label": "AI 초고다층 MLB", "formula_id": "PCB_GLOBAL_XSEC_PER"},
            "4-3_메모리SOCAMM2": {"label": "메모리 패키지·SOCAMM2", "formula_id": "PCB_GLOBAL_XSEC_PER"},
            "4-4_FPCB전장": {"label": "FPCB·FPCA·전장·수동", "formula_id": "FPCB_AUTO_NORM_PER"},
            "4-5_테스트생태계": {"label": "테스트 PCB & 생태계(CCL/장비)", "formula_id": "PCB_GLOBAL_XSEC_PER"},
            "4-6_적자고부채함정": {"label": "적자·고부채 함정풀", "formula_id": "EXCLUDED_TRAP"},
        },
    },
    "보안": {
        "anchor_report": "섹터분석/보안/(20261225) 보안 시나리오별 손익비 최우수 기업 투자 리포트.md",
        "as_of_date": "2026-12-25",
        "price_date": "2026-12-24",
        "valuation_summary": "미국 SaaS: EV/Strict FCF(SBC차감)+Rule of 40 | 국내: 비지배차감 정상화 PER",
        "sub_sectors": {
            "5-1_네트워크플랫폼": {"label": "글로벌 네트워크·플랫폼 관문", "formula_id": "SAAS_STRICT_FCF_R40"},
            "5-2_단말취약점": {"label": "글로벌 단말·취약점", "formula_id": "SAAS_STRICT_FCF_R40"},
            "5-3_신원복원력": {"label": "글로벌 신원(IAM)·복원력", "formula_id": "SAAS_STRICT_FCF_R40"},
            "5-4_국내SI턴키": {"label": "국내 대형 SI 턴키", "formula_id": "KR_SEC_NORM_PER"},
            "5-5_국내순수보안": {"label": "국내 순수 보안·PQC·인증", "formula_id": "KR_SEC_NORM_PER"},
        },
    },
}

# Memory sub-sector mapping for all 29 core targets
MEM_SUBSECTOR_MAP = {
    "005930": "1-1_IDM", "005935": "1-1_IDM", "000660": "1-1_IDM", "MU": "1-1_IDM",
    "319660": "1-2_전공정장비", "089970": "1-2_전공정장비", "084370": "1-2_전공정장비", "403870": "1-2_전공정장비",
    "014680": "1-3_전공정소재", "104830": "1-3_전공정소재", "005290": "1-3_전공정소재", "357780": "1-3_전공정소재", "102710": "1-3_전공정소재",
    "101160": "1-4_소모품파츠", "166090": "1-4_소모품파츠", "388210": "1-4_소모품파츠",
    "042700": "1-5_후공정장비", "031980": "1-5_후공정장비", "053610": "1-5_후공정장비", "003160": "1-5_후공정장비", "092870": "1-5_후공정장비",
    "058470": "1-6_테스트소켓", "095340": "1-6_테스트소켓", "425420": "1-6_테스트소켓", "098120": "1-6_테스트소켓", "131290": "1-6_테스트소켓",
    "402340": "1-8_지주ETF", "0167A0": "1-8_지주ETF", "476260": "1-8_지주ETF",
}

MEM_YF_MAP = {
    "005930": "005930.KS", "005935": "005935.KS", "000660": "000660.KS", "402340": "402340.KS",
    "014680": "014680.KS", "005290": "005290.KQ", "101160": "101160.KQ", "104830": "104830.KQ",
    "357780": "357780.KQ", "102710": "102710.KQ", "166090": "166090.KQ", "388210": "388210.KQ",
    "319660": "319660.KQ", "089970": "089970.KQ", "084370": "084370.KQ", "403870": "403870.KQ",
    "042700": "042700.KS", "031980": "031980.KQ", "053610": "053610.KQ", "003160": "003160.KS",
    "092870": "092870.KQ", "058470": "058470.KQ", "095340": "095340.KQ", "425420": "425420.KQ",
    "098120": "098120.KQ", "131290": "131290.KQ", "0167A0": "0167A0.KS", "476260": "476260.KS",
    "MU": "MU",
}


def p_entry(base: float, bear: float, k: float) -> float:
    val = (base + k * bear) / (1.0 + k)
    if val >= 10000:
        return round(val, -1)
    if val >= 1000:
        return round(val, 0)
    return round(val, 2)


def calc_unified_metrics(price: float, bear: float, base: float, bull: float, div_yield: float) -> Dict[str, float]:
    r_bull = (bull - price) / price
    r_base = (base - price) / price
    r_bear = (bear - price) / price
    ev = 0.20 * r_bull + 0.50 * r_base + 0.30 * r_bear
    rr = r_base / abs(r_bear) if r_bear < 0 else 9.99
    return {
        "base_rr": round(rr, 2),
        "ev_pct": round(ev * 100, 2),
        "tsr_ev_pct": round((ev + div_yield) * 100, 2),
    }


def make_item(
    *,
    sector: str,
    sub_sector: str,
    code: str,
    yf: str,
    name: str,
    currency: str,
    tier: str,
    held: bool,
    watch: bool,
    anchor_price: float,
    bear: float,
    base: float,
    bull: float,
    div_yield: float = 0.0,
    p10: float | None = None,
    p125: float | None = None,
    formula: str = "",
    sector_kpi: str = "",
    sector_trap: str = "",
    kill_switch_price: float | None = None,
    kill_switch_op: str = "<",
    kill_switch_desc: str = "",
    anchor_date: str = "",
    extra_history: List[Dict[str, Any]] | None = None,
) -> Dict[str, Any]:
    formula_id = SECTOR_META[sector]["sub_sectors"][sub_sector]["formula_id"]
    p10_val = p10 if p10 is not None else p_entry(base, bear, 1.0)
    p125_val = p125 if p125 is not None else p_entry(base, bear, 1.25)
    m = calc_unified_metrics(anchor_price, bear, base, bull, div_yield)
    history = extra_history or []
    return {
        "sector": sector,
        "sub_sector": sub_sector,
        "formula_id": formula_id,
        "code": code,
        "yf": yf,
        "name": name,
        "currency": currency,
        "unit": currency.lower(),
        "tier": tier,
        "held": held,
        "watch": watch,
        "anchor_date": anchor_date or SECTOR_META[sector]["as_of_date"],
        "anchor_price": anchor_price,
        "bear": bear,
        "base": base,
        "bull": bull,
        "div_yield": round(div_yield, 4),
        "p10": p10_val,
        "p125": p125_val,
        "probs": UNIFIED_PROBS,
        "anchor_base_rr": m["base_rr"],
        "anchor_ev_pct": m["ev_pct"],
        "anchor_tsr_ev_pct": m["tsr_ev_pct"],
        "formula": formula,
        "sector_kpi": sector_kpi,
        "sector_trap": sector_trap,
        "kill_switch": (
            {"op": kill_switch_op, "threshold": kill_switch_price, "desc": kill_switch_desc}
            if kill_switch_price is not None
            else None
        ),
        "valuation_history": history,
    }


def build_memory_items() -> List[Dict[str, Any]]:
    raw = json.loads(MEM_MODEL.read_text(encoding="utf-8"))
    items: List[Dict[str, Any]] = []
    ks_map = {
        "005930": (170000.0, "종가 17만 원 방어선 하향 이탈 여부"),
        "000660": (1150000.0, "종가 115만 원 방어선 하향 이탈 여부"),
    }
    for s in raw["stocks"]:
        code = s["code"]
        sub = MEM_SUBSECTOR_MAP[code]
        ks = ks_map.get(code)
        tier_clean = s["tier"].replace("_", " ")
        if s["held"]:
            tier_clean = f"★보유 · {tier_clean}"
        items.append(
            make_item(
                sector="메모리",
                sub_sector=sub,
                code=code,
                yf=MEM_YF_MAP[code],
                name=s["name"],
                currency=s["currency"],
                tier=tier_clean,
                held=bool(s["held"]),
                watch=bool(s["watch"]),
                anchor_price=float(s["price"]),
                bear=float(s["bear"]),
                base=float(s["base"]),
                bull=float(s["bull"]),
                div_yield=float(s["div"]),
                p10=float(s["p10_entry"]),
                formula=s["formula"],
                sector_kpi=f"{s['idea']} | {s['f_notes'][:42]}",
                sector_trap=s["ks_1"][:60],
                kill_switch_price=ks[0] if ks else None,
                kill_switch_desc=ks[1] if ks else "",
                anchor_date="2026-12-27",
                extra_history=[
                    {
                        "date": "2026-12-27",
                        "reason": "전수 76사 독립 네온 포렌식(R1~R6) 및 레드팀 Bear 교정 정본 잠금",
                        "prev_base": None,
                        "new_base": float(s["base"]),
                        "driver": "Method/Audit Fix (20/50/30 + WiseReport 3Q26 IFRS)",
                    }
                ],
            )
        )
    return items


def build_power_items() -> List[Dict[str, Any]]:
    # Verified directly from 전력기기/(20261228) 전력기기 시나리오별 손익비 최우수 기업 투자 리포트.md
    # Existing 8 core Locked Anchors preserved verbatim from 12/27; 8 newly promoted core added!
    rows = [
        ("2-2_배전DC", "SU.PA", "SU.PA", "슈나이더 일렉트릭", "EUR", "2군 (해외1순위)", False, True, 235.65, 165.0, 297.12, 392.0, 0.0178, 231.06,
         "27E Adj EPS 12.38€ × 24x", "27E PER 19.0x · Base R/R 0.87배", "PTC €211억 차입·€60억 유증 희석 점검", "2026-12-27"),
        ("2-3_특수변압기", "062040", "062040.KS", "산일전기", "KRW", "2군 (국내1순위)", False, True, 131700, 80600, 178000, 252000, 0.0095, 129300,
         "27E EPS 8,900원 × 20x", "27E PER 14.8x · Base R/R 0.91배(1위)", "OCF/OP 38.9%·배우자 10% 블록딜·멀티플 의존", "2026-12-27"),
        ("2-5_초고압케이블", "PRY.MI", "PRY.MI", "Prysmian", "EUR", "2군 (케이블1순위)", False, True, 105.65, 74.83, 128.95, 161.61, 0.0085, 101.89,
         "CABLE_EX_COPPER_EV (교차: €6.45×20x)", "해자 A · CLV 8척 · Base R/R 0.76배", "하이브리드 포함 NFD €5.3B·Western Link 전과", "2026-12-28"),
        ("2-2_배전DC", "VRT", "VRT", "Vertiv", "USD", "2군 (위성대기)", False, False, 185.55, 111.16, 238.28, 324.0, 0.0015, 174.72,
         "27E Adj EPS $9.93 × 24x", "52W -50.6% · 순현금 +$783M · R/R 0.71배", "3Q26 수주($) 비공개 전환·재고 +126%·DC 85%", "2026-12-28"),
        ("2-1_초고압송변전", "267260", "267260.KS", "HD현대일렉트릭", "KRW", "2군 (초고압1순위)", False, True, 534000, 336000, 660000, 910000, 0.0133, 498000,
         "27E EPS 30,000원 × 22x", "국내 중전 유일 순현금 +6,407억 · OPM 24.7%", "3Q 북미수주 -40.9%·7,899억 CapEx·아틀란타 보증 935억", "2026-12-27"),
        ("2-2_배전DC", "ETN", "ETN", "이튼", "USD", "2군 (해외배전)", False, False, 335.28, 234.0, 388.8, 504.0, 0.0131, 311.4,
         "27E EPS $16.20 × 24x", "27E PER 20.7x · 미주 마진 29.8%", "Boyd 인수 순차입 $19.29B·이자 +195%", "2026-12-27"),
        ("2-1_초고압송변전", "103590", "103590.KS", "일진전기", "KRW", "3군 (조건부위성)", False, False, 61500, 38000, 73100, 97200, 0.0081, 55550,
         "27E EPS 5,040원 × 14.5x", "중전기 OPM 27.4% · 잔고 69% 고마진 믹스", "9M26 OCF/OP 4.9%·단기차입 급증·현지공장 부재", "2026-12-28"),
        ("2-2_배전DC", "HUBB", "HUBB", "Hubbell", "USD", "2군 (진성분산1위)", False, True, 444.82, 338.25, 495.79, 582.8, 0.0137, 417.02,
         "27E Adj EPS $23.06 × 21.5x", "r_port +0.168(최저)·MDD -32.6%·Vol 29.1%", "NSI $3.0B 인수 후 부채 ~3x·미국 92.6% 편중", "2026-12-28"),
        ("2-1_초고압송변전", "298040", "298040.KS", "효성중공업", "KRW", "3군 (관심·위성)", False, True, 2138000, 1290000, 2520000, 3500000, 0.0035, 1905000,
         "27E EPS 120,000원 × 21x (PF SOTP)", "중공업 잔고 18.9조 (미국 60%)", "PF 6.32조·대위변제 6,340억·OCF 166% 선수금 착시", "2026-12-27"),
        ("2-4_발전가스터빈", "ENR.DE", "ENR.DE", "Siemens Energy", "EUR", "2군 (가격대기)", False, False, 136.46, 88.0, 155.0, 205.0, 0.0169, 121.5,
         "SOTP (Gas+Grid 가이던스 NI €5.0B)", "Gas €74B+Grid €52B · 정부보증 해제", "YF €9.03 vs 가이던스 €5.95(22.9x) 괴리", "2026-12-28"),
        ("2-2_배전DC", "010120", "010120.KS", "LS ELECTRIC", "KRW", "2군 (과열불성립)", False, False, 151300, 84000, 154000, 224000, 0.004, 119000,
         "27E EPS 5,500원 × 28x", "국내/DC 배전반·차단기 1위", "OCF/OP 19.2%·대손 총7.9배(순5.5배)·27.5x", "2026-12-27"),
        ("2-4_발전가스터빈", "GEV", "GEV", "GE 버노바", "USD", "2군 (과열불성립)", False, False, 813.74, 418.0, 821.5, 1216.0, 0.0049, 619.75,
         "27E EPS $26.50 × 31x", "가스터빈 122GW(64GW 확정)·정비 52.7%", "30.7x 극과열·선수금 제외 FCF -$42억", "2026-12-27"),
        ("2-2_배전DC", "042370", "042370.KQ", "비츠로테크", "KRW", "4군 (가치함정)", False, False, 9210, 5470, 8730, 14010, 0.0065, 7100,
         "SOTP (비츠로셀 비지배 65.17% 차감)", "연결 현금 2,023억 중 별도 29.3억(1.4%)", "비지배 누수 1,059억·FVTPL 64.9%·본업 적자", "2026-12-28"),
        ("2-1_초고압송변전", "6501.T", "6501.T", "히타치", "JPY", "2군 (과열불성립)", False, False, 5882.0, 3200.0, 5533.0, 7695.0, 0.0109, 4366.5,
         "27E EPS ¥251.5 × 22x", "글로벌 1위 HVDC · r_port +0.250(2위)", "52W 고점·Base R/R -0.13배·엔화 강세", "2026-12-27"),
        ("2-5_초고압케이블", "001440", "001440.KS", "대한전선", "KRW", "4군 (가치함정)", False, False, 20100, 5600, 16000, 26500, 0.0, 10800,
         "CABLE_EX_COPPER_EV 14.0x", "52W -72.2% · 잔고 4.3조", "OCF -3,146억·반복유증 1.06조·EV/EBITDA 16.3x", "2026-12-28"),
        ("2-3_특수변압기", "033100", "033100.KQ", "제룡전기", "KRW", "4군 (가치함정)", False, False, 37800, 16300, 27900, 54800, 0.029, 22100,
         "27E 정상화 EPS 1,741원 × 16x", "무차입 광의순현금 +1,546억", "관세환입 OPM 61% 착시·잔고 반토막·미국 80~90%", "2026-12-28"),
    ]
    return [
        make_item(
            sector="전력기기", sub_sector=r[0], code=r[1], yf=r[2], name=r[3], currency=r[4],
            tier=r[5], held=r[6], watch=r[7], anchor_price=r[8], bear=r[9], base=r[10], bull=r[11],
            div_yield=r[12], p10=r[13], formula=r[14], sector_kpi=r[15], sector_trap=r[16],
            anchor_date=r[17],
        )
        for r in rows
    ]


def build_holding_items() -> List[Dict[str, Any]]:
    # Verified directly from 지주사/(20261224) 지주사 시나리오별 손익비 최우수 기업 투자 리포트.md
    # Targets preserved verbatim; probability unified from bespoke weights -> 20/50/30 with bridge logged!
    rows = [
        ("3-1_비상장합병이벤트", "001040", "001040.KS", "CJ", "KRW", "★보유 · 1군 핵심", True, True, 124400, 95000, 180000, 235000, 0.0265, "25/50/25 (+38.7%)", 95000.0, "종가 95,000원 하향 이탈 여부",
         "실질 SOTP NAV (올리브영 소각후 66.15%)", "NAV할인 29~48% · 27.09.05 소각시한 · 공정가액", "올리브영 국내 피크아웃 · 행동주의 5% 미공시"),
        ("3-1_비상장합병이벤트", "028260", "028260.KS", "삼성물산", "KRW", "★보유 · 1군 핵심", True, True, 321000, 250000, 440000, 510000, 0.0255, "25/50/25 (+27.7%)", 250000.0, "종가 250,000원 하향 이탈 여부",
         "실질 SOTP NAV + 별도 순현금 1.03조", "할인율 ~64% · 평택 P5 2.315조 · 싱가포르 1.88조", "삼성전자 r=0.735 숨은 반도체 프록시 주의"),
        ("3-2_저PBR고배당환원", "004150", "004150.KS", "한솔홀딩스", "KRW", "1군 (환원우수)", False, True, 3490, 2900, 4400, 5200, 0.0372, "20/55/25 (+19.9%)", None, "",
         "보수적 NAV(4,325원) 할인 + 배당 3.72%", "펀더멘탈 1위 · 소각 진행 · 고배당 방어", "지배구조/상증세 시행령 후퇴 여부"),
        ("3-2_저PBR고배당환원", "012630", "012630.KS", "HDC", "KRW", "★보유 · 1군 정책", True, True, 23700, 18800, 30300, 42400, 0.0190, "20/55/25 (+25.9%)", 18800.0, "종가 18,800원 하향 이탈 여부",
         "실질 SOTP NAV + 잔여 자사주 12.12%", "환원 지출비중 34.6%(1위) · PBR 0.36배 · 현산 1.93조", "시행령 지주사 단독 중앙값 하향 시 Base R/R 축소"),
        ("3-3_사업소재레버리지", "000150", "000150.KS", "두산", "KRW", "3군 (고변동분할)", False, True, 667000, 408000, 1011000, 1650000, 0.0105, "25/50/25 (+52.9%)", None, "",
         "실질 SOTP (SK실트론 2.3조·별도순차입 반영)", "전자BG AI CCL + 실트론 별도상장 불가 명시", "인수 종결 시 별도 순차입 ~2.71조 · Earn-out"),
        ("3-4_금융보험지주", "000810", "000810.KS", "삼성화재", "KRW", "1군 (인컴·방어)", False, True, 598000, 490000, 740000, 840000, 0.0478, "30/45/25 (+18.3%)", None, "",
         "P/EV + K-ICS 280.8% 기반 배당여력", "고배당 4.25~5.32% · 유배당 부담 제로 · 금산법", "캐노피우스 2.26조 현금취득·풋옵션 K-ICS 점검"),
        ("3-2_저PBR고배당환원", "007700", "007700.KS", "F&F홀딩스", "KRW", "3군 (악재해소분할)", False, True, 20950, 17400, 24900, 30400, 0.0239, "30/50/20 (+19.6%)", None, "",
         "SOTP (자회사 F&F 단독 34.73% 정정)", "테일러메이드 ROFR 불행사 확정(2.5조 악재 소멸)", "1M +67% 단기 급등 · 19~19.5k 눌림 대기"),
        ("3-2_저PBR고배당환원", "072710", "072710.KS", "농심홀딩스", "KRW", "3군 (조건부관망)", False, False, 102100, 82000, 115000, 140000, 0.0294, "25/45/30 (+9.1%)", None, "",
         "SOTP + 세우 66억 중간배당 가용현금", "가용현금 ~121억 · 배당 2.94%", "농심 TP 하향(48만) · 결산배당 3,000원 초과 확인"),
    ]
    items: List[Dict[str, Any]] = []
    for r in rows:
        sub, code, yf, name, cur, tier, held, watch, px, bear, base, bull, div, orig_prob, ks_px, ks_desc, formula, kpi, trap = r
        m_u = calc_unified_metrics(px, bear, base, bull, div)
        items.append(
            make_item(
                sector="지주사", sub_sector=sub, code=code, yf=yf, name=name, currency=cur,
                tier=tier, held=held, watch=watch, anchor_price=px, bear=bear, base=base, bull=bull,
                div_yield=div, formula=formula, sector_kpi=kpi, sector_trap=trap,
                kill_switch_price=ks_px, kill_switch_desc=ks_desc, anchor_date="2026-12-24",
                extra_history=[
                    {
                        "date": "2026-12-28",
                        "reason": f"전 섹터 교차 비교 확률 통일: 기존 {orig_prob} → 통일 20/50/30 (가격 EV {m_u['ev_pct']:+.1f}%)",
                        "prev_base": base,
                        "new_base": base,
                        "driver": "Method/Audit Fix (목표가 고정 · 확률만 통일)",
                    }
                ],
            )
        )
    return items


def build_pcb_items() -> List[Dict[str, Any]]:
    # Verified directly from PCB/(20261225) PCB 시나리오별 손익비 최우수 기업 투자 리포트.md §3-1
    rows = [
        ("4-4_FPCB전장", "036010", "036010.KQ", "아비코전자", "KRW", "1군 (소형저평가)", False, True, 5910, 4100, 7500, 11500, 0.0051, 5800,
         "글로벌 횡단 + Ex-Cash EV/OP 2.5x", "순현금 54.3%(426.8억) · PBR 0.62x · 27E PER 5.5x", "일거래 3.2억 초저유동성 · 배당성향 4.2% · FVTPL 점검"),
        ("4-3_메모리SOCAMM2", "195870", "195870.KS", "해성디에스", "KRW", "1군 (턴어라운드)", False, True, 47750, 32000, 63000, 85800, 0.0188, 47500,
         "글로벌 11.94x 횡단 PER + 창원 증설", "27E PER 6.8x · 3Q OP 338억 · 일거래 152억", "계양전기 680억 특관인 거래 전과(추가 시 즉각 손절)"),
        ("4-4_FPCB전장", "092300", "092300.KQ", "현우산업", "KRW", "3군 (소형전장)", False, False, 3245, 2150, 4000, 5400, 0.0216, 3075,
         "전장 정상화 PER + PBR 0.48x", "전장 87.5% · 순현금 205억 · 27E PER 5.4x", "제5회 CB 100억(+21% 희석)"),
        ("4-4_FPCB전장", "090460", "090460.KQ", "비에이치", "KRW", "3군 (FPCB)", False, False, 19620, 13000, 23375, 31500, 0.0127, 18188,
         "정상화 PER + 디케이티 지분 24.89%", "27E PER 7.1x · 3Q OP 305억", "12/24 +21% 급등 단기 변동성"),
        ("4-2_AIMLB", "007660", "007660.KS", "이수페타시스", "KRW", "2군 (AI MLB)", False, True, 73800, 44000, 87000, 117000, 0.0031, 65500,
         "글로벌 횡단 PER (3Q OPM 24.4%)", "AI 초고다층 MLB 마진 1위 · 27E PER 12.7x", "9M OCF -46억 · 7공장 5,000억 · 제이오 소송 159.5억"),
        ("4-2_AIMLB", "353200", "353200.KS", "대덕전자", "KRW", "2군 (기판1순위)", False, True, 79100, 49500, 92300, 118500, 0.0063, 70900,
         "글로벌 11.94x 횡단 PER + 무차입", "순현금 1,799억 · 9M OCF +3,218억 · 27E PER 11.1x", "12/18 포함 누적 1.83조 증설 감가 부담"),
        ("4-4_FPCB전장", "290550", "290550.KQ", "디케이티", "KRW", "3군 (FPCA/BMS)", False, False, 30100, 14500, 33100, 47900, 0.0, 23800,
         "정상화 PER (로봇 BMS 모멘텀)", "휴머노이드 BMS 단독 벤더 · 27E PER 9.6x", "12M +385% · OCF 전환율 12.1%"),
        ("4-3_메모리SOCAMM2", "222800", "222800.KQ", "심텍", "KRW", "3군 (고부채경계)", False, True, 100300, 45100, 105600, 149800, 0.001, 75350,
         "글로벌 횡단 PER (CB 3,000억 차감)", "SOCAMM2 영업레버리지 · 3Q OP 1,018억", "4년 OCF 적자 · 실질부채 232.6% · 영구CB/BW 3,000억"),
        ("4-5_테스트생태계", "219130", "219130.KQ", "타이거일렉", "KRW", "3군 (CB경계)", False, False, 71100, 35500, 71400, 104900, 0.0, 53450,
         "27E PER (CB 300억·파생부채 차감)", "9M OPM 19.9% 테스트PCB", "파생부채 247억(자본 34.4%) · 27E PER 13.4x"),
        ("4-3_메모리SOCAMM2", "356860", "356860.KQ", "티엘비", "KRW", "관찰 (12/24매도)", False, True, 44750, 22900, 42300, 65100, 0.005, 32600,
         "글로벌 12.0x 횡단 PER (유증 희석)", "SOCAMM2 핵심 · 순현금 20억", "1,330억 유증 후 희석 · Base R/R -0.11x"),
        ("4-1_대형종합", "009150", "009150.KS", "삼성전기", "KRW", "2군 (과열대기)", False, True, 932000, 475000, 906000, 1179000, 0.0025, 690500,
         "글로벌 횡단 (이비덴 17.7x 대비)", "MLCC·FC-BGA · 순현금 6,874억", "27E PER 19.0x 할증 · 6.78조 증설 28E BEP 60.9%"),
        ("4-1_대형종합", "011070", "011070.KS", "LG이노텍", "KRW", "4군 (회피)", False, False, 370000, 172000, 307600, 455000, 0.0051, 239800,
         "정상화 PER (광학 83%·증설 반영)", "52W -79% 낙폭", "3Q OPM 1.49% · 신규 2.27조 FC-BGA · 순차입 8,251억"),
        ("4-3_메모리SOCAMM2", "007810", "007810.KS", "코리아써키트", "KRW", "4군 (회피)", False, False, 69200, 21600, 45600, 73200, 0.0014, 33600,
         "우선주 분모 교정 정상화 PER", "메모리 기판 노출", "우선주 375만주 분모 착시 · 자회사 적자 · R/R -0.50x"),
    ]
    return [
        make_item(
            sector="PCB", sub_sector=r[0], code=r[1], yf=r[2], name=r[3], currency=r[4],
            tier=r[5], held=r[6], watch=r[7], anchor_price=r[8], bear=r[9], base=r[10], bull=r[11],
            div_yield=r[12], p10=r[13], formula=r[14], sector_kpi=r[15], sector_trap=r[16],
            anchor_date="2026-12-25",
        )
        for r in rows
    ]


def build_security_items() -> List[Dict[str, Any]]:
    # Verified directly from 보안/보안_시나리오_손익비_시뮬레이터.xlsx Sheet 1 (12/24 close)
    rows = [
        ("5-5_국내순수보안", "053300", "053300.KQ", "한국정보인증", "KRW", "1군 (Type A)", False, True, 10010, 4750, 10725, 15160, 0.0236,
         "KR 정상화 PER + 자사주 소각", "국내 PKI/SSL 1위 · Type A 이벤트형", "자사주 122.5만 주 추가 소각 여부"),
        ("5-4_국내SI턴키", "064400", "064400.KS", "LG씨엔에스", "KRW", "1군 (Type A)", False, True, 104700, 58000, 110000, 144000, 0.0183,
         "KR SI 정상화 PER", "고마진 AI/클라우드/OT 보안 SI · Type A", "LGES VDI 민관조사 결과 · 맥쿼리 오버행"),
        ("5-1_네트워크플랫폼", "CHKP", "CHKP", "Check Point", "USD", "1군 (Type A · 역상관)", False, True, 185.56, 113.0, 187.51, 235.0, 0.0,
         "EV/Strict FCF (SBC차감 5.10%)", "미국 가치 1위 · 보유계좌 r=-0.183(유일 역상관)", "Q3 제품매출 -19% 역성장 · Q4 바닥 확인"),
        ("5-2_단말취약점", "QLYS", "QLYS", "Qualys", "USD", "2군 (Type B)", False, False, 237.87, 136.5, 226.98, 285.2, 0.0,
         "EV/Strict FCF (SBC차감 2.96%)", "무차입 초고마진 컴파운더 · Type B", "빅테크(MSFT/Google+Wiz) 취약점 스캔 압박"),
        ("5-4_국내SI턴키", "018260", "018260.KS", "삼성에스디에스", "KRW", "2군 (Type B)", False, False, 305500, 165000, 287800, 365000, 0.0106,
         "KR 대형 SI 정상화 PER", "프런티어 AI 3사 제휴 · 순현금 6.2조", "시큐아이 OP 2% 미만 · 27F PER 21~22x"),
        ("5-2_단말취약점", "S", "S", "SentinelOne", "USD", "4군 (함정경계)", False, False, 34.57, 14.5, 32.93, 45.21, 0.0,
         "EV/ARR (Rule of 40 · SBC차감)", "Prior Bear 54% 함정", "실질 FCF -$275M 적자 · 감사위원장 사임"),
        ("5-5_국내순수보안", "136540", "136540.KQ", "윈스테크넷", "KRW", "4군 (과열함정)", False, False, 27100, 11000, 23829, 36703, 0.0295,
         "KR 정상화 PER (3년 역성장 할인)", "무차입 · 배당 2.95% vs Prior Bear 52%", "3년 역성장 + 1M +130% 폭등"),
        ("5-2_단말취약점", "TENB", "TENB", "Tenable", "USD", "3군 (Type B)", False, False, 56.62, 29.0, 51.87, 70.2, 0.0,
         "EV/Strict FCF (Rule of 40)", "OT/ICS 전력망 보안 노출", "Prior Bear 54% · 빅테크 취약점 침식"),
        ("5-1_네트워크플랫폼", "FTNT", "FTNT", "Fortinet", "USD", "2군 (Type B)", False, True, 202.14, 105.0, 167.58, 242.5, 0.0,
         "EV/Strict FCF (SBC차감 2.08%)", "ASIC 방화벽·초고마진 · FortiOS PQC 지원", "현가 P(1.0) 괴리 과다 · 조정 대기"),
        ("5-1_네트워크플랫폼", "NET", "NET", "Cloudflare", "USD", "2군 (Type B)", False, False, 396.92, 170.0, 355.0, 465.0, 0.0,
         "EV/NTM ARR (Rule of 40)", "엣지·제로트러스트·Workers AI", "실질 FCF -$206M 적자 · 극단 고밸류"),
        ("5-3_신원복원력", "RBRK", "RBRK", "Rubrik", "USD", "2군 (Type B)", False, False, 142.82, 60.0, 123.13, 177.22, 0.0,
         "EV/NTM ARR (데이터 복원력)", "제로트러스트 DSPM 1위", "실질 FCF -$60M 적자 · 조정 필수"),
        ("5-2_단말취약점", "CRWD", "CRWD", "CrowdStrike", "USD", "2군 (Type B)", False, True, 259.64, 110.0, 225.0, 295.0, 0.0,
         "EV/Strict FCF (0.14% · Zscaler 합병)", "엔드포인트·XDR·SIEM 1위", "Zscaler $43.9B 합병 변수 · Bull 99% 선반영"),
        ("5-3_신원복원력", "OKTA", "OKTA", "Okta", "USD", "3군 (Type B)", False, False, 230.47, 97.5, 195.8, 265.0, 0.0,
         "EV/Strict FCF (IAM)", "AI 에이전트 신원(Auth0)", "좌석 기반 모델 MSFT/빅테크 압박"),
        ("5-1_네트워크플랫폼", "PANW", "PANW", "Palo Alto Networks", "USD", "2군 (Type B)", False, True, 500.95, 195.0, 405.0, 575.0, 0.0,
         "EV/Strict FCF (0.60% · 대형M&A)", "5계층 초대형 플랫폼 1위 · 신고가", "대형 M&A 통합 리스크 · Bull 94% 선반영"),
        ("5-5_국내순수보안", "456010", "456010.KQ", "아이씨티케이", "KRW", "4군 (불성립)", False, False, 32100, 6500, 20552, 46140, 0.0,
         "비지배 38.65% 차감 정상화", "PQC 양자보안칩 테마 · Prior Bear 65%", "위드네트웍스 비지배 누수·부채 228억·P(1.0)도 켈리 0%"),
        ("5-5_국내순수보안", "263860", "263860.KQ", "지니언스", "KRW", "4군 (과열대기)", False, False, 75000, 20000, 52380, 87500, 0.0052,
         "KR 순수 SW 정상화 PER", "국내 NAC/공공 EDR 58% 1위", "1M 폭등 과열 · Min Bull 92%"),
        ("5-5_국내순수보안", "053800", "053800.KQ", "안랩", "KRW", "4군 (극단과열)", False, False, 358000, 58000, 146400, 300000, 0.0043,
         "KR 정상화 PER", "시총 1위 V3/EDR/N2SF", "현가가 Bull(30만) 초과! Min Bull 155%"),
    ]
    return [
        make_item(
            sector="보안", sub_sector=r[0], code=r[1], yf=r[2], name=r[3], currency=r[4],
            tier=r[5], held=r[6], watch=r[7], anchor_price=r[8], bear=r[9], base=r[10], bull=r[11],
            div_yield=r[12], formula=r[13], sector_kpi=r[14], sector_trap=r[15],
            anchor_date="2026-12-25",
        )
        for r in rows
    ]


def build_extra_watch_only() -> List[Dict[str, Any]]:
    # Extra watch/benchmark stocks tracked for price/DART without valuation anchors
    return [
        {"sector": "메모리", "sub_sector": "1-4_소모품파츠", "code": "183300", "yf": "183300.KQ", "name": "코미코", "currency": "KRW", "tier": "사전제외·관찰", "held": False, "watch": True},
        {"sector": "메모리", "sub_sector": "1-6_테스트소켓", "code": "424980", "yf": "424980.KQ", "name": "마이크로투나노", "currency": "KRW", "tier": "사전제외·관찰", "held": False, "watch": True},
        {"sector": "기타관찰", "sub_sector": "에스테틱", "code": "214450", "yf": "214450.KQ", "name": "파마리서치", "currency": "KRW", "tier": "관찰 (기매도)", "held": False, "watch": True},
        {"sector": "신규주도섹터", "sub_sector": "광네트워킹", "code": "COHR", "yf": "COHR", "name": "코히어런트", "currency": "USD", "tier": "벤치마크", "held": False, "watch": False},
        {"sector": "신규주도섹터", "sub_sector": "광네트워킹", "code": "LITE", "yf": "LITE", "name": "루멘텀", "currency": "USD", "tier": "벤치마크", "held": False, "watch": False},
        {"sector": "신규주도섹터", "sub_sector": "저궤도우주", "code": "RKLB", "yf": "RKLB", "name": "로켓랩", "currency": "USD", "tier": "벤치마크", "held": False, "watch": False},
        {"sector": "메모리", "sub_sector": "글로벌벤치마크", "code": "NVDA", "yf": "NVDA", "name": "엔비디아", "currency": "USD", "tier": "벤치마크", "held": False, "watch": False},
        {"sector": "메모리", "sub_sector": "글로벌벤치마크", "code": "TSM", "yf": "TSM", "name": "TSMC", "currency": "USD", "tier": "벤치마크", "held": False, "watch": False},
        {"sector": "PCB", "sub_sector": "글로벌벤치마크", "code": "TTMI", "yf": "TTMI", "name": "TTM테크놀로지스", "currency": "USD", "tier": "벤치마크", "held": False, "watch": False},
        {"sector": "PCB", "sub_sector": "글로벌벤치마크", "code": "4062.T", "yf": "4062.T", "name": "이비덴", "currency": "JPY", "tier": "벤치마크", "held": False, "watch": False},
    ]


def _sync_from_google_sheet(
    anchored_items: List[Dict[str, Any]],
    extra_items: List[Dict[str, Any]],
) -> tuple[List[Dict[str, Any]], List[Dict[str, Any]], Dict[str, Any]]:
    sheet_path = WORKDIR / "scripts" / "logs" / "google_sheet_portfolio_latest.json"
    if not sheet_path.is_file():
        return anchored_items, extra_items, {"synced": False}

    import re
    from unicodedata import normalize

    def norm(s: str) -> str:
        s = re.sub(r"\s+", "", normalize("NFKC", str(s or "")).casefold())
        aliases = {
            "현대자동차": "현대차",
            "ls일렉트릭": "lselectric",
            "solai반도체top2플러스": "solai반도체top2+",
            "hanaro반도체핵심공정주도주": "hanaro반도체핵심공정",
        }
        return aliases.get(s, s)

    sheet = json.loads(sheet_path.read_text(encoding="utf-8"))
    weights: Dict[str, float] = sheet.get("portfolio_weights") or {}
    active_held_keys = {norm(n) for n in (sheet.get("active_held_companies") or [])}
    watch_names: List[str] = list(sheet.get("watch_companies") or [])
    watch_codes: Dict[str, str] = sheet.get("company_codes") or {}
    watch_markets: Dict[str, str] = sheet.get("company_markets") or {}
    watch_tickers: Dict[str, str] = sheet.get("company_tickers") or {}
    watch_name_keys = {norm(n) for n in watch_names}
    watch_code_set = {str(c).upper() for c in watch_codes.values() if c}

    weight_by_key = {norm(k): float(v) for k, v in weights.items() if v is not None}

    def match_held(item: Dict[str, Any]) -> bool:
        return norm(item.get("name", "")) in active_held_keys

    def match_watch(item: Dict[str, Any]) -> bool:
        code = str(item.get("code", "")).upper()
        return (code and code in watch_code_set) or (norm(item.get("name", "")) in watch_name_keys)

    seen_codes = set()
    seen_names = set()
    for item in anchored_items:
        code = str(item.get("code", "")).upper()
        nkey = norm(item.get("name", ""))
        if code:
            seen_codes.add(code)
        seen_names.add(nkey)
        is_held = match_held(item)
        item["held"] = is_held
        item["sheet_watch"] = match_watch(item)
        if item["sheet_watch"]:
            item["watch"] = True
        if nkey in weight_by_key:
            item["portfolio_weight_pct"] = weight_by_key[nkey]
        else:
            item["portfolio_weight_pct"] = 0.0
        # Preserve SOL AI반도체TOP2+ sold status
        if code == "0167A0" and not is_held:
            item["tier"] = "기매도 (12/28 전액매도)"

    for item in extra_items:
        code = str(item.get("code", "")).upper()
        nkey = norm(item.get("name", ""))
        if code:
            seen_codes.add(code)
        seen_names.add(nkey)
        item["held"] = match_held(item)
        item["sheet_watch"] = match_watch(item)
        if item["sheet_watch"]:
            item["watch"] = True

    added_from_sheet = 0
    for name in watch_names:
        nkey = norm(name)
        code = str(watch_codes.get(name, "")).upper()
        tkr = str(watch_tickers.get(name, "")).upper()
        mkt = str(watch_markets.get(name, "")).upper()
        if (code and code in seen_codes) or nkey in seen_names:
            continue
        yf_symbol = tkr if tkr else (f"{code}.KS" if mkt == "KS" else (f"{code}.KQ" if mkt == "KQ" else code))
        currency = "KRW" if mkt in ("KS", "KQ") or yf_symbol.endswith((".KS", ".KQ")) else "USD"
        extra_items.append({
            "sector": "구글시트관심",
            "sub_sector": mkt or "WATCH",
            "code": code or tkr or name,
            "yf": yf_symbol or name,
            "name": name,
            "currency": currency,
            "tier": "구글시트 관심",
            "held": nkey in active_held_keys,
            "watch": True,
            "sheet_watch": True,
            "source": "google_sheet",
        })
        if code:
            seen_codes.add(code)
        seen_names.add(nkey)
        added_from_sheet += 1

    meta = {
        "synced": True,
        "origin": sheet.get("origin"),
        "synced_at": sheet.get("synced_at"),
        "source_url": (sheet.get("source") or {}).get("url"),
        "cash_weight_pct": float(sheet.get("cash_weight", 0.0) or 0.0),
        "active_held_count": sum(1 for x in anchored_items if x.get("held")),
        "added_extra_watch": added_from_sheet,
    }
    return anchored_items, extra_items, meta


def main() -> None:
    items = (
        build_memory_items()
        + build_power_items()
        + build_holding_items()
        + build_pcb_items()
        + build_security_items()
    )
    extra_items = build_extra_watch_only()
    items, extra_items, sheet_meta = _sync_from_google_sheet(items, extra_items)
    registry = {
        "schema_version": "2.1",
        "updated_at": date.today().isoformat(),
        "google_sheet_sync": sheet_meta,
        "governance": {
            "no_change_lock": True,
            "bridge_required_pct": 5.0,
            "reject_without_bridge_pct": 10.0,
            "bridge_factors": [
                "① 실적·자산 추정 변화 (ΔEPS / ΔBPS / ΔNAV / ΔStrict FCF)",
                "② 멀티플·할인율 변화 (ΔMultiple / ΔHaircut)",
                "③ 기준·확률·포렌식 오류 정정 (Method / Audit Fix)",
                "④ 주식수·환율·거시 변화 (ΔShares / ΔFX)",
            ],
        },
        "unified_probs": UNIFIED_PROBS,
        "sectors": SECTOR_META,
        "anchored_items": items,
        "extra_watch_items": extra_items,
    }
    OUT_PATH.write_text(json.dumps(registry, ensure_ascii=False, indent=2), encoding="utf-8")
    by_sec: Dict[str, int] = {}
    for x in items:
        by_sec[x["sector"]] = by_sec.get(x["sector"], 0) + 1
    print(f"[REGISTRY] Wrote {OUT_PATH} | total_anchored={len(items)} | by_sector={by_sec} | extra={len(registry['extra_watch_items'])} | sheet_sync={sheet_meta.get('synced')} (held={sheet_meta.get('active_held_count')}, added={sheet_meta.get('added_extra_watch')})")


if __name__ == "__main__":
    main()
