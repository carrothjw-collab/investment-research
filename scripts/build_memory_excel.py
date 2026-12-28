#!/usr/bin/env python3
"""
메모리 반도체 전수 76개사 (핵심 29개 대상 + 국내 제외 38사 + 글로벌 제외 9사)
업그레이드 7시트 실시간 수식 손익비 · 내재확률/5팩터 기저율 · 베이지안 · 1/4 켈리 & 2Y 실측 상관관계 시뮬레이터 생성기.

- 단일 정본(SSOT, 2026-12-27 전수 재조사):
    scratch/neon_redteam_calibrated_20261227.json  (핵심 29개 대상 레드팀 20/50/30 교정)
    scratch/memory_universe_enriched_20261227.json (76개사 전수 스크리닝 원장)
    scratch/memory_2y_correlations_20261227.json   (2개년 주간 수익률 실측 상관·변동성)
- 기준일: 2026-12-24 마감 종가 · USD/KRW = 1,336.25원 · 미 10Y = 5.03%
- 산출물:
    1) scratch/cio_memory_20261227_model.json
    2) 메모리/메모리_시나리오_손익비_시뮬레이터.xlsx (7시트 완전체)
"""

import json
from pathlib import Path
import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

SCRATCH_DIR = Path("/Users/jeongwoo/.gemini/antigravity-cli/brain/c6233445-1698-42a6-9dc6-accbe7b11d7b/scratch")
OUT_PATH = Path("/Users/jeongwoo/Documents/GitHub/record to text/메모리/메모리_시나리오_손익비_시뮬레이터.xlsx")
MODEL_OUT = SCRATCH_DIR / "cio_memory_20261227_model.json"

RT_RAW = json.loads((SCRATCH_DIR / "neon_redteam_calibrated_20261227.json").read_text(encoding="utf-8"))
UNIV_RAW = json.loads((SCRATCH_DIR / "memory_universe_enriched_20261227.json").read_text(encoding="utf-8"))
CORR_RAW = json.loads((SCRATCH_DIR / "memory_2y_correlations_20261227.json").read_text(encoding="utf-8"))

FX_USDKRW = 1336.25
US10Y = 5.03

# 29개 핵심 대상 가치투자 메타 (4군 · 주력 아이디어 · 3Q26 공식 광의 순현금[억/MU $B] · 5팩터 사전확률 · 베이지안 신호)
# prior = (Bull, Base, Bear) 합계 1.00
TARGET_META = {
    "402340": ("1군_조건부", "⑤자산 · ⑥환원", +11756, (0.22, 0.46, 0.32),
               "본사 무차입(+6,885억)·할인 46%·4.3조+ 환원 예고 vs 변동성 76.5%·SKH 20% 세제절벽",
               [("27.01초 FY26 4.3조+ 환원 및 감액배당 확정", [1.85, 1.15, 0.35], "27.1Q"),
                ("SKH 115만 이탈·할인율 50% 재확대", [0.45, 0.85, 2.00], "수시"),
                ("환원 결의 <4.0조 또는 SKH 지분 <20.0% 절벽", [0.10, 0.25, 4.50], "27.1Q")],
               "보수 SOTP NAV 173.97조 × (1-42%) | 본사 순현금 +6,885억(12월 ~9,626억)"),
    "000660": ("1군_보유코어", "③사이클 · ①해자", +963371, (0.21, 0.46, 0.33),
               "3Q OPM 79.7%·27E P/B 1.36x 절대저평가 vs 12/31 우시만료·삼성 HBM4(40%) 추격·4Q 45.3조 유출",
               [("12/31 우시/다롄 연장 + 4Q 계약가 인상·소각 정례화", [1.90, 1.15, 0.35], "26.12말"),
                ("종가 115만 이탈 + 외인 대량매도·우시 업그레이드 제한", [0.45, 0.85, 2.00], "27.1Q"),
                ("12/31 우시 장비 허가 불허 또는 1Q27 DRAM 계약가 음전", [0.10, 0.25, 4.50], "26.12.31")],
               "27E BPS 864k × 1.875x (28E 정규화 OP 220조 / PER 6.6x 이중앵커)"),
    "089970": ("3군_공격위성", "②신제품 · ⑦오버행", +2237, (0.20, 0.45, 0.35),
               "무차입 순현금 2,237억·PEF 엑시트 완료·배당 2.54% vs SKH 90%+ 단일고객·변동성 85.5%·용인 CapEx",
               [("SKH Y1 300억+ 단일수주 공시 + Leo WS 퀄 통과", [1.95, 1.15, 0.35], "27.1Q"),
                ("4Q OPM <27% 또는 Y1 수주 1분기 순연", [0.45, 0.85, 2.00], "27.1Q"),
                ("27.1Q말까지 Y1 대형수주 전무 + 엔노피아 지분축소", [0.10, 0.25, 4.50], "27.1Q말")],
               "27E EPS 3,731원 × PER 13.0x (단일고객 -20% 할인 유지)"),
    "005935": ("1군_교체최우선", "⑥투명계단 · ④괴리", +1976317, (0.22, 0.48, 0.30),
               "배당 5.25% 투명계단·27년 HBM 40% 탈환·외인 17년 최저 vs 12/31 시안·1M +20.3% 괴리축소",
               [("27.01말 우선주 소각 배정 3조+ 확정 + 12/31 시안 연장", [1.90, 1.15, 0.35], "27.01말"),
                ("괴리율 -12% 이내 축소 또는 1Q DRAM 계약가 둔화", [0.50, 0.85, 1.90], "27.1Q"),
                ("27.01말 우선주 소각 <3.0조 확정 또는 12/31 시안 불허", [0.10, 0.25, 4.50], "27.01말")],
               "보통주 Base(232k) × 0.90 (-10% 괴리) · 27E P/B 1.18x"),
    "388210": ("3군_증명대기", "②2nm확장 · ④괴리", +576, (0.17, 0.40, 0.43),
               "TSMC 2nm 1차 벤더·고점 -77.5% 거품해소 vs 3Q OPM 21.6% 쇼크·9M FCF -237억·PEF 13.6% 오버행",
               [("4Q26 잠정 매출 500억+ & OPM 25%+ 복귀 증명", [1.95, 1.15, 0.35], "27.02"),
                ("4Q OPM 23 ~ 24.9% 부진 + FCF 적자 지속", [0.45, 0.80, 2.10], "27.02"),
                ("4Q OPM <24.0% 또는 PEF 13.59% 장내 대량매도", [0.10, 0.25, 4.50], "27.1Q")],
               "27E Base EPS 5,000원 × PER 10.0x (마진 검증 전 할인)"),
    "166090": ("3군_위성상한", "④회계착시 · ②확장", -181, (0.19, 0.45, 0.36),
               "본업 OPM 28.6% 1위·27E PER 8.2x vs 모회사 베트남 2,608억 보증(자본 90.5%)·담보 6회차",
               [("베트남 보증 축소 공시 + TEL 극저온 식각 수주 확대", [1.90, 1.15, 0.35], "27.1H"),
                ("하나마이크론 38,000원 하회 또는 분기 OPM <24%", [0.45, 0.85, 2.00], "수시"),
                ("하나마이크론 34,388원 하회+7회차 담보 / 보증 대위변제", [0.10, 0.25, 4.50], "수시")],
               "27E EPS 5,044원 × PER 11.4x (거버넌스 영구 할인 반영)"),
    "104830": ("1군하단_대기", "④괴리 · ⑤자산", +33, (0.21, 0.49, 0.30),
               "3Q26 순현금 +33.4억 전환·9M OCF 675억(OP 133%)·PBR 0.71x vs 삼성 75% 편중·서안 보증 535억",
               [("삼성 P4/P5 본격 가동 + 4Q OPM 20%+ 유지", [1.85, 1.15, 0.35], "27.1Q"),
                ("분기 OPM 15%대 하락 또는 P4 램프업 지연", [0.45, 0.85, 2.00], "27.1H"),
                ("2분기 연속 OPM <14% 또는 서안 보증 대위변제·CB 발행", [0.10, 0.25, 4.50], "수시")],
               "27E EPS 5,274원 × PER 8.0x (3Q 공식 순현금 +33.4억)"),
    "101160": ("1군_신규1순위", "④착시 · ⑤현금 · ⑥밸류업", +1621, (0.23, 0.49, 0.28),
               "순현금 +1,621억(41.8%)·변동성 42.7% 최저·VIP+AVI 23.1%·3Q 적자 비현금 환산손 확정 vs 얇은 유동성",
               [("27.03 주총 순익 40% 환원 확정 + 4Q 비영업 환손실 반전", [1.90, 1.15, 0.35], "27.03"),
                ("중국 저가 파츠 경쟁 심화·OPM 16 ~ 17% 하락", [0.45, 0.85, 2.00], "27.1H"),
                ("27.03 주총 환원 파기·VIP/AVI <5% 이탈 또는 OPM <15%", [0.10, 0.25, 4.50], "27.03")],
               "27E OP 704억 × 4.8x + 순현금 1,621억 (소각후 15.79M주)"),
    "005930": ("1군_보유코어", "③턴어라운드 · ⑥환원", +1976317, (0.20, 0.48, 0.32),
               "27E HBM 40% 탈환·외인 45.5% 최저·배당 4.5% vs Modexus 19조 인수·12/31 시안 라이선스",
               [("12/31 시안 연장 + 27.01말 자사주 소각 50%+ 발표", [1.85, 1.15, 0.35], "27.01말"),
                ("12/29 배당락 후 173k 이탈 + 파운드리 적자 확대", [0.45, 0.85, 2.00], "27.1Q"),
                ("27.01말 소각 비중 <30% 또는 12/31 시안 불허", [0.10, 0.25, 4.50], "27.01말")],
               "27E BPS 133.3k × 1.74x (28E 정규화 EPS 33.15k × 7.0x)"),
    "098120": ("3군_위성대기", "④괴리 · ②MSL수출", +227, (0.17, 0.43, 0.40),
               "9M OP +148%·MSL 순익률 38.1%·EV/EBIT 6.6x vs 9M OCF/OP 16%(FCF -24억)·변동성 94.2%",
               [("4Q26 OCF/OP 60%+ 정상화 확인 + MSL 수출 호조", [1.95, 1.15, 0.35], "27.02"),
                ("4Q OCF/OP <40% 지속 + 에셋플러스 추가 매도", [0.45, 0.80, 2.10], "27.02"),
                ("2분기 연속 OCF/OP <30%·재고손상 또는 MSL 순익률 <25%", [0.10, 0.25, 4.50], "27.1H")],
               "27E EPS 4,511원 × PER 10.0x (현금전환 할인 반영)"),
    "319660": ("2군_장비1순위", "④모자역전 · ⑦특허완승", +2765, (0.21, 0.48, 0.31),
               "PR 스트립 세계1위·46.4% 반복매출·모회사 본업 EV 절반·특허 완승 vs S.6088 중국 규제·용인 차입",
               [("S.6088/BIS Dry Clean·Bevel 제외 확정 + 북미 PRECIA 수주", [1.90, 1.15, 0.35], "27.02"),
                ("원/달러 <1,280원 급락 또는 재고 >1,400억 누적", [0.45, 0.85, 2.00], "27.1H"),
                ("S.6088/BIS 직접 규제 포함 확정 또는 GPM <49%", [0.10, 0.25, 4.50], "27.02")],
               "27E EPS 6,858원 × PER 16.0x (본업 EV/EBIT 10.8x)"),
    "084370": ("3군_규제대기", "④역기저 · ⑤순현금", +3251, (0.18, 0.45, 0.37),
               "순현금 3,251억(20.5%)·27E 본업 +57% vs MATCH Act·02/17 BIS 규제 직격·초저배당 0.33%",
               [("02/17 BIS 유지보수 규제 완화 + SKH Y1 ALD 대형 수주", [1.90, 1.15, 0.35], "27.02"),
                ("중국 신규 장비 발주 공백 또는 3Q 기타손실 재발", [0.45, 0.85, 2.00], "27.1Q"),
                ("중국 기존팹 유지보수 전면 차단 확정 또는 4Q OPM <15%", [0.10, 0.25, 4.50], "27.02")],
               "27E EPS 4,889원 × PER 17.8x (규제 부분할인)"),
    "0167A0": ("축소필수_ETF", "중복패시브(축소)", 0, (0.18, 0.47, 0.35),
               "개별 투톱 68.3% 중복·연변동성 79.8%·보수 0.51% → 12/30 전 50% 현금화가 유일한 실질 방파제",
               [("12/31 중국팹 무난 연장 + 4Q 잠정 서프라이즈", [1.80, 1.15, 0.40], "27.01"),
                ("SKH 115만 이탈·반도체 슬리브 변동성 급등", [0.45, 0.85, 2.00], "27.1Q"),
                ("12/31 중국팹 불허 + SKH 115만/삼성 17만 동시 이탈", [0.10, 0.25, 4.50], "26.12.31")],
               "구성종목(삼성·SKH 68.3%+) 가중 목표가 Look-Through"),
    "005290": ("2군_눌림대기", "④착시해소 · ②텍사스", -68, (0.20, 0.48, 0.32),
               "9M 계속OP +42.9%·정상화 PER 9.5 ~ 10x vs 중단영업 1,464억 착시·혜주 766억·3Q 환손실 -650억",
               [("혜주동진 단순 지분정리 확인 + 텍사스 램프업 순항", [1.85, 1.15, 0.35], "27.1Q"),
                ("텍사스 초기 감가상각 확대·OPM 15%대 하락", [0.45, 0.85, 2.00], "27.1H"),
                ("혜주 766억 부실 떠안기 판명 또는 국내 OPM 2분기 <17%", [0.10, 0.25, 4.50], "27.1Q")],
               "27E 정상화 EPS 3,473원 × PER 12.0x (중국 LCD 처분익 제거)"),
    "357780": ("2군_눌림대기", "①인산독점 · ④소외", +2682, (0.19, 0.47, 0.34),
               "HSN 인산 독점·3Q OP +47%·보수 순현금 +2,008억 vs 기타비유동금융부채 674억·회장 담보 100만주+",
               [("V9/V10 NAND 전환 가속 + SFS OPM 16%+ 회복", [1.85, 1.15, 0.35], "27.1H"),
                ("경쟁사(ENF) 불산 점유율 확대 또는 OCI 환손실 확대", [0.45, 0.85, 2.00], "27.1H"),
                ("경쟁사 HSN 인산 퀄 통과 또는 OPM 2분기 <13%·회장 담보악화", [0.10, 0.25, 4.50], "수시")],
               "27E EPS 23,000원 × PER 12.4x (풋부채 674억 차감 순현금 +2,008억)"),
    "425420": ("3군_할인대기", "②SOCAMM2 확장", +622, (0.17, 0.44, 0.39),
               "SOCAMM2 성장성·순현금 +622억 vs 4년 무배당·자기CB 재매각·11/25 전무 39.1억(84%) 매도",
               [("4Q OPM 25%+ 확인 + SOCAMM2 양산 매출 본격화", [1.90, 1.15, 0.35], "27.1Q"),
                ("분기 매출 <550억 둔화 + 배당 미실시 지속", [0.45, 0.85, 2.00], "27.1Q"),
                ("대표/특수관계인 추가 매도·사모 CB/EB 재발행 또는 OPM <20%", [0.10, 0.25, 4.50], "수시")],
               "27E EPS 4,650원 × PER 16.5x (거버넌스 할인 적용)"),
    "014680": ("2군_명품1순위", "①복리해자 · ⑥소각", -1357, (0.21, 0.49, 0.30),
               "10년 연속 OPM 15%+·5.1% 순수소각 완료·High-K 성장 vs 26~27F 대형 CapEx 1,500~2,350억",
               [("M15X/P5 H2O2 출하 확대 + 2H27 High-K 고객 확정", [1.85, 1.15, 0.35], "27.1H"),
                ("QD-LCD 급감 + 증설 감가 J-커브(OPM 15% 하단)", [0.45, 0.85, 2.00], "27.1H"),
                ("H2O2 출하 <10.5만톤 또는 OPM 2분기 <14%·자사주 EB 처분", [0.10, 0.25, 4.50], "27.2H")],
               "27E EPS 17,500원 × PER 12.7x (5년 평균 17.6x 대비 대폭 할인)"),
    "058470": ("2군_명품대기", "①최강해자(가격대기)", +4865, (0.18, 0.47, 0.35),
               "불황 OPM 44.8%·무차입 +4,865억 최강 해자 vs PER 22.9x 고밸류·첫 62일 파업·회장 700만주 블록딜",
               [("1Q27 매출 1,100억+ 돌파(파업 후 고객이탈 제로 입증)", [1.85, 1.15, 0.35], "27.1Q"),
                ("1Q27 매출 950 ~ 1,000억 부진·인건비 상승(OPM 45% 하회)", [0.45, 0.85, 2.00], "27.1Q"),
                ("2분기 연속 매출 <950억(이원화 확정) 또는 OPM <42%·추가 블록딜", [0.10, 0.25, 4.50], "27.1H")],
               "27E EPS 2,559원 × PER 24.8x (명품 해자·가격 조정 필수)"),
    "095340": ("2군_가격대기", "①해자 · ②AI소켓", +2800, (0.17, 0.46, 0.37),
               "AI 데이터센터 소켓 1위·순현금 +2,800억 vs 27E PER 22.6x·2,800억 현금 사장·1Q27 공백·달러 95%",
               [("WiDER-Max 조기 양산 + 유휴현금 주주환원/핵심 M&A 공시", [1.85, 1.15, 0.35], "27.1H"),
                ("1Q27 공백 심화(매출 750 ~ 800억) + 원화 강세", [0.45, 0.85, 2.00], "27.1Q"),
                ("1Q27 매출 <750억·OPM <25% 2분기 이탈 또는 현금 오용", [0.10, 0.25, 4.50], "27.1H")],
               "27E EPS 4,864원 × PER 27.5x (Ex-Cash 24.0x)"),
    "476260": ("3군_조건유지", "소부장바스켓(ETF)", 0, (0.17, 0.46, 0.37),
               "투톱 중복 0% 소부장 분산 vs AUM 321억·무분배 0%·주성/SFA 15% 오염·소재6종 상관 0.7~0.8",
               [("분기 리밸런싱 주성/SFA 축소 + 소부장 Q사이클 동반 반등", [1.80, 1.15, 0.40], "27.1Q"),
                ("AUM 250억 하회 또는 편입종목 실적 쇼크", [0.45, 0.85, 2.00], "수시"),
                ("AUM 200억 하회 또는 코미코 재편입·오염비중 >20%", [0.10, 0.25, 4.50], "수시")],
               "구성 소부장 바스켓 가중 목표가 Look-Through"),
    "102710": ("3군_위성대기", "②불산국산화", -770, (0.17, 0.45, 0.38),
               "DRAM 램프업·불산 국산화 vs 미국 ENF(Kyle) 자본잠식 -362억·보증 1,929억(27.03 만기)·배당 0.48%",
               [("27.03 미국 1,929억 보증 무난 연장 + 미국 적자 축소 확인", [1.85, 1.15, 0.35], "27.03"),
                ("원재료 상승·OPM 11%대 하락 또는 Miri Capital 매도", [0.45, 0.85, 2.00], "27.1H"),
                ("27.03 보증 연장 난항·본사 추가 수혈 또는 OPM 2분기 <10.5%", [0.10, 0.25, 4.50], "27.03")],
               "27E EPS 5,319원 × PER 9.2x (미국 보증 리스크 할인)"),
    "053610": ("3군_관망대기", "⑤현금 · ⑥소각", +1259, (0.16, 0.45, 0.39),
               "언더필 70% 1위·18.2% 소각·VIP 7.82% vs 9M FCF +19.8억(운전자본 -442억)·피엠티 적자·감리 전과",
               [("4Q26 OCF 대폭 회복 + 피엠티 흑자전환 + LCB 수주", [1.85, 1.15, 0.35], "27.1Q"),
                ("4Q OCF 재부진 + 1M 급등 후 차익매물 출회", [0.45, 0.85, 2.00], "27.1Q"),
                ("2분기 연속 OCF 적자 또는 피엠티 추가 유증/대여·VIP <5%", [0.10, 0.25, 4.50], "27.1H")],
               "27E 정상화 EPS 7,500원 × PER 11.1x (2Q FVTPL 298억 제거)"),
    "MU": ("2군_가격대기", "①해자 · ③사이클", +114.4, (0.16, 0.46, 0.38),
           "순현금 $114.4B·GM 87% 고원 vs 27E P/B 2.96x(한국 투톱 2.15배 할증)·대만 50~60% 편중·배당 0.08%",
           [("AI 추론 가속 + SCA 확대 + 자사주 $40B+ 조기 소진", [1.85, 1.15, 0.35], "27.1H"),
            ("Q2 FY27 GM 84%대 하락 또는 대만 노이즈 확대", [0.45, 0.85, 2.00], "27.1Q"),
            ("1H27 DRAM 계약가 QoQ 음전 또는 Q2 GM <83%·대만 파업", [0.10, 0.25, 4.50], "27.1H")],
           "FY27E BPS $256.69 × 3.50x (FY28E EPS $120 × 7.5x) | 순현금 +$114.4B"),
    "131290": ("3군_관망대기", "②프로브카드", +1008, (0.15, 0.42, 0.43),
               "3Q OP 527억·HBM4 프로브카드 vs 4년 FCF 적자·CB 1,000억·대손충당금 129억·비지배 13.5%·중국 노출",
               [("SKH HBM4 프로브카드 퀄 통과 + FCF 흑자 전환", [1.90, 1.15, 0.35], "27.1H"),
                ("대손충당금 추가 적립 + 중국 매출 둔화", [0.45, 0.80, 2.10], "27.1Q"),
                ("대중국 프로브카드 수출통제 발효 또는 OPM 2분기 <20%", [0.10, 0.25, 4.50], "27.1H")],
               "27E 지배 EPS 12,808원 × PER 14.0x (비지배 11~13.5% 누수)"),
    "403870": ("2군_고평가대기", "①기술우위(축소)", +2108, (0.14, 0.42, 0.44),
               "HPA OPM 50%+·1,000억 자사주 매입 vs 대법 특허 최종패소·PEF 20.5% 담보(1,600억)·cPER 30.1x",
               [("4Q 사상최대(1,150억+) + 1,000억 자사주 전량 소각 확정", [1.85, 1.15, 0.35], "27.1Q"),
                ("예스티 삼성 양산 물량 확대 조짐·GPM 68% 하회", [0.45, 0.80, 2.10], "27.1H"),
                ("GPM <65%·OPM <45% 또는 예스티 SKH/TSMC 퀄 통과", [0.10, 0.25, 4.50], "27.1H")],
               "27E EPS 1,507원 × PER 29.9x (2Q26 단독 순현금 +2,108억)"),
    "003160": ("4군_추격금지", "🚫 아이디어 불성립", +525, (0.13, 0.40, 0.47),
               "1M +32.4% 과열 + 자회사 DF(67.3%) 비지배 23.2% 누수(정상화 PER 15~18x) + EB 유출 전과",
               [("SKH HBM4e 초대형 연속 수주 + DF 합병/지분확대 공시", [1.80, 1.15, 0.40], "27.1H"),
                ("1M 급등 차익매물 출회 + 분기 수주 공백", [0.45, 0.80, 2.10], "27.1Q"),
                ("디지털프론티어 별도 IPO 공식화 또는 추가 EB/CB 발행", [0.10, 0.25, 4.50], "수시")],
               "27E 지배 EPS 2,580원 × PER 11.5x (표면 PER 5.3x 착시 제거)"),
    "042700": ("2군_고평가관망", "①해자(균열·고평가)", +1394, (0.14, 0.41, 0.45),
               "TCB 리더십·무차입 vs 27E PER 42.8x(BESI 2배)·한화세미텍 이원화·9M OCF/OP 14.6%(FCF -8.5억)",
               [("글로벌 Logic TCB 대형 수주 + 4Q OCF 80%+ 완전 회복", [1.85, 1.15, 0.35], "27.1Q"),
                ("4Q OCF 부진 고착 + 한화세미텍 HBM4 물량 확대", [0.45, 0.80, 2.10], "27.1Q"),
                ("52W 저점 118.3k 이탈 또는 한화세미텍 비중 >40%·OCF <70%", [0.10, 0.25, 4.50], "27.1H")],
               "27E EPS 3,850원 × PER 42.0x (이원화 멀티플 압축)"),
    "031980": ("2군_과열회피", "①해자(과열·교체)", +2084, (0.13, 0.41, 0.46),
               "GPM 60%+ 우수하나 1M +37.1% 과열·본업 EV가 자회사 PSK의 2배·48.4% 비현금 지분법",
               [("계약부채 600억+ 지속 + BTU 진입 지연 확인", [1.80, 1.15, 0.40], "27.1Q"),
                ("과열 해소 조정 + 계약부채 300억 미만 둔화", [0.45, 0.80, 2.10], "27.1Q"),
                ("계약부채 <185.5억 급감 또는 BTU 대만 대형 OSAT 퀄 통과", [0.10, 0.25, 4.50], "27.1H")],
               "Stub EV 2.38조 (EV/EBIT 21.7x) vs 자회사 PSK 10.8x → PSK 우위"),
    "092870": ("4군_절대금지", "🚫 전유형 불성립", +148, (0.12, 0.36, 0.52),
               "52W 저점 대비 6.4배 폭등·5.75년 누적 OCF -170.5억·4Q 샘씨 416억 일회성 착시·변동성 96.1%",
               [("4Q OCF 흑자 전환 + 삼성 CLT 2차 대형 수주 공시", [1.80, 1.15, 0.35], "27.1Q"),
                ("4Q 매각차익 셀온 + 재고 550억 이상 누적", [0.45, 0.80, 2.10], "27.1Q"),
                ("4Q 재고 >600억+연속 OCF 적자 또는 삼성 CLT 2차 공백", [0.10, 0.25, 4.50], "27.1Q")],
               "Core EPS 3,295원 × PER 17.0x = 56k (샘씨 416억 일회성 제거)"),
}

# 사전제외 38 KR + 9 Global 사유 사전
EXCL_KR_REASON = {
    "140860": ("2군_참고", "AFM 계측 우량이나 절대 PER 30.6x 고밸류 · 메모리 비중 제한적"),
    "348210": ("함정 제외", "9M26 영업적자 -92억(OPM -23.7%) · 중국 매출 변동성 과다"),
    "322310": ("함정 제외", "초소형(시총 887억) + 9M26 영업적자 -87억(OPM -24.8%) 지속"),
    "036930": ("치명 함정", "9M OP 121억(6.3%) · OCF 적자 대비 PER 124.9x · PBR 10.5x 극과열"),
    "240810": ("피어 앵커", "대형 종합 장비 앵커 · OPM 13.3%로 핵심 피어(PSK/VM) 대비 마진 열위"),
    "281820": ("과열 제외", "CMP 슬러리/장비 우량이나 1M +46.3% 단기 급등 · PER 23x 안전마진 소멸"),
    "095610": ("과열 제외", "1M +45.0% 급등 · PBR 4.19x · 증착 피어 유진테크 대비 가격 매력 열위"),
    "122640": ("과열 제외", "HPSP 특허 승소로 1M +31.0% 선반영 · PER 33.9x 고평가"),
    "079370": ("함정 제외", "9M26 영업적자 -198억(OPM -8.9%) + 1M +31.3% 급등"),
    "265520": ("관찰 제외", "디스플레이 비중 잔존 + OPM 6.5% 저마진 구조"),
    "183300": ("치명 함정", "12/21 CB 발행 · 부채비율 254.2% · 순차입 -5,845억 · 모회사 미코 담보 77.1%"),
    "059090": ("치명 함정", "부채비율 393.9% · 순적자 · 코미코 지분 담보 리스크 직결"),
    "036830": ("지주 중복", "지주사 중복 상장 · 본업 순수 노출은 핵심 분석 솔브레인(357780) 직투 우위"),
    "064760": ("피어 앵커", "Solid-SiC 링 우량 앵커 · PER 19.5x로 월덱스/하나머티 대비 가격 열위"),
    "074600": ("레버리지 제외", "쿼츠 양호하나 모멘티브 차입(부채 160.2%)·OPM 12.0%로 월덱스 열위"),
    "272110": ("레버리지 제외", "SiC 저PER이나 초소형(1,746억) · 부채비율 149.0% 고레버리지"),
    "146320": ("함정 제외", "초소형(950억) · OPM 6.3% · 부채비율 144.4% · PER 35.2x"),
    "382840": ("함정 제외", "2차전지 열처리 주력 · 초소형(517억) · 대규모 적자(OPM -412.5%)"),
    "112290": ("치명 함정", "부채비율 238.4% · OPM 6.8% · PER 38.8x · 1M +34.3% 급등"),
    "425040": ("열위 제외", "희귀가스 판가 정상화 후 OPM 5.6% 저마진 — 원익머티(19.8%) 압도 우위"),
    "092070": ("열위 제외", "솔브레인 자회사 편입 후 저수익(OPM 4.0%) · 소형(1,136억)"),
    "039030": ("2군_참고", "레이저 어닐링/그루빙 최우량이나 절대 PER 29.9x · PBR 4.76x 고밸류"),
    "489790": ("과열 제외", "한화세미텍 TCB로 1M +42.3% 급등 · 부채 140.2% · CCTV 혼재"),
    "412350": ("함정 제외", "초소형(567억) · 9M26 영업적자 -37억(OPM -58.7%)"),
    "098460": ("고밸류 제외", "SMT/의료로봇 비중 높고 절대 PER 39.4x 과열"),
    "064290": ("치명 함정", "9M26 영업적자 -35억 · 부채비율 211.7% · PBR 9.49x"),
    "168360": ("치명 함정", "9M OPM 1.6% · 순적자 · 부채비율 164.4% · 1M +35.2% 급등"),
    "089030": ("레버리지 제외", "큐브프로버 기대 대비 순차입 -2,722억 · 부채비율 149.4% · PER 25.1x"),
    "217190": ("소형 제외", "초소형(747억) · OPM 7.8% · 부채비율 104.3%"),
    "036540": ("함정 제외", "9M26 영업적자 -190억 · PBR 3.40x (HANARO ETF 오염 종목)"),
    "067310": ("레버리지 제외", "OSAT 부채비율 186.4% · 베트남 보증·담보 리스크로 하나머티 열위"),
    "232140": ("고밸류 제외", "엑시콘 형제사 · PER 39.6x 고평가 + 순차입 -215억"),
    "253590": ("관찰 후보", "Gen6 SSD 테스터 OPM 30.8%이나 1M +27.1% 급등 · OCF 6.8억 검증 필요"),
    "080580": ("세미나 정정", "세미나 '커넥터 8→16%' 실제 귀속사 · 소형(3,001억)·순차입 -194억"),
    "424980": ("함정 제외", "초소형(401억) · 9M OCF -38.5억 · FY25 영업적자"),
    "192650": ("치명 함정", "9M OPM 1.7% · OCF -185억 · 부채 103.3% 속 차입성 배당 유출"),
    "078350": ("저마진 제외", "메모리 모듈 SMT 조립 OPM 3.3% 구조적 저마진 · 부채 131.9%"),
    "254490": ("치명 함정", "표면 PER 3.1x 착시 — 유통 구조상 9M OCF -1,258억 유출 · 부채 176.4%"),
}

EXCL_GLOBAL_REASON = {
    "285A.T": ("함정 제외", "순수 NAND · HBM 부재 · 소비자 낸드 변동성 직격 (SKH 간접 14.1% 보유)"),
    "2408.TW": ("함정 제외", "레거시 DRAM · HBM 부재 · 중국 CXMT 증설 직격 (Peak PER 2.2x 함정)"),
    "2344.TW": ("함정 제외", "특수/레거시 메모리 · 중국 경쟁 노출 · HBM 수혜 제한적"),
    "SNDK": ("함정 제외", "순수 NAND · PBR 5.56x · HBM 부재 · K자형 양극화 하단 노출"),
    "LRCX": ("장비 앵커", "글로벌 식각 1위 벤치마크 (브이엠 · 피에스케이 특허/멀티플 비교 앵커)"),
    "AMAT": ("장비 앵커", "글로벌 종합 전공정 1위 벤치마크 (BESI 지분 보유)"),
    "8035.T": ("장비 앵커", "하나머티리얼즈 2대주주(13.78%) · 최대고객(64%) · 극저온 식각 선도"),
    "BESI.AS": ("본딩 앵커", "글로벌 하이브리드 본딩 1위 (한미반도체 27E PER 42.8x 과열 검증 앵커)"),
    "0522.HK": ("본딩 앵커", "후공정 TCB/패키징 벤치마크 (OPM 12.2% 저마진)"),
}

HELD_CODES = {"005930", "000660", "0167A0", "476260"}
WATCH_STAR = {"089970", "388210", "092870"}
DEFAULT_ALLOC = {"005930": 3500, "000660": 3000, "0167A0": 2000, "476260": 1500}

# Build unified 29-target SSOT list
STOCKS = []
for idx, t in enumerate(RT_RAW["targets"], 1):
    code = t["code"]
    tier, idea, net_cash, prior, f_notes, bayes_raw, formula = TARGET_META[code]
    cs = CORR_RAW["summary"].get(code, {})
    ccy = "USD" if code == "MU" else "KRW"
    STOCKS.append({
        "rank": idx,
        "code": code,
        "name": t["name"],
        "group": t["group"],
        "tier": tier,
        "idea": idea,
        "currency": ccy,
        "held": code in HELD_CODES,
        "watch": code in WATCH_STAR,
        "amount_man": DEFAULT_ALLOC.get(code, 0),
        "price": t["close"],
        "div": round(t["div_pct"] / 100.0, 4),
        "bull": t["redteam_bull"],
        "base": t["redteam_base"],
        "bear": t["redteam_bear"],
        "base_rr": t["base_rr"],
        "fixed_ev_pct": t["fixed_ev_pct"],
        "tsr_ev_pct": t["fixed_tsr_ev_pct"],
        "p10_entry": t["p10_entry"],
        "vol2y": round((cs.get("ann_vol_pct", t["ann_vol_2y_pct"])) / 100.0, 4),
        "r_port": round(cs.get("corr_port_5held", t["corr_port_5held"]), 4),
        "r_semi": round(cs.get("corr_semi_top2", t["corr_semi_top2"]), 4),
        "r_sox": round(cs.get("corr_sox", 0.40), 4),
        "net_cash": net_cash,
        "prior": prior,
        "f_notes": f_notes,
        "bayes": [{"signal": s[0], "L": s[1], "timing": s[2]} for s in bayes_raw],
        "formula": formula,
        "rt_note": t["calibration_note"],
        "ks_1": t["kill_switch_1"],
        "rt_verdict": t["redteam_verdict"],
        "helium_weights": t["helium_weights"],
        "helium_raw_ev_pct": t["helium_raw_ev_pct"],
    })

# Save SSOT model JSON
MODEL_OUT.write_text(json.dumps({
    "as_of_date": "2026-12-27",
    "price_date": "2026-12-24",
    "fx_usdkrw": FX_USDKRW,
    "us10y": US10Y,
    "universe_counts": {"total": 76, "core": 29, "excl_kr": 38, "excl_global": 9},
    "stocks": STOCKS,
}, ensure_ascii=False, indent=2), encoding="utf-8")

# Styling palette
FONT_NAME = "Apple SD Gothic Neo"
NAVY = "1E293B"; BLUE_HEADER = "1E3A8A"; SUB_HEADER = "334155"; ACCENT_BLUE = "DBEAFE"
INPUT_BG = "FFFBEB"; INPUT_FONT = "1D4ED8"; FORMULA_BG = "FFFFFF"; ALT_BG = "F8FAFC"
TOTAL_BG = "EFF6FF"; GREEN_BG = "DCFCE7"; GREEN_FG = "166534"
YELLOW_BG = "FEF9C3"; YELLOW_FG = "854D0E"; RED_BG = "FEE2E2"; RED_FG = "991B1B"; GRAY_BORDER = "CBD5E1"

thin_side = Side(style="thin", color=GRAY_BORDER)
med_navy = Side(style="medium", color=NAVY)
double_bottom = Side(style="double", color=NAVY)

BORDER_DATA = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
BORDER_HEADER = Border(left=thin_side, right=thin_side, top=med_navy, bottom=med_navy)
BORDER_TOTAL = Border(left=thin_side, right=thin_side, top=med_navy, bottom=double_bottom)

FILL_HEADER = PatternFill("solid", fgColor=BLUE_HEADER)
FILL_SUB = PatternFill("solid", fgColor=SUB_HEADER)
FILL_NAVY = PatternFill("solid", fgColor=NAVY)
FILL_INPUT = PatternFill("solid", fgColor=INPUT_BG)
FILL_ALT = PatternFill("solid", fgColor=ALT_BG)
FILL_WHITE = PatternFill("solid", fgColor=FORMULA_BG)
FILL_TOTAL = PatternFill("solid", fgColor=TOTAL_BG)
FILL_BANNER = PatternFill("solid", fgColor=ACCENT_BLUE)
FILL_GREEN = PatternFill("solid", fgColor=GREEN_BG)
FILL_YELLOW = PatternFill("solid", fgColor=YELLOW_BG)
FILL_RED = PatternFill("solid", fgColor=RED_BG)

FONT_TITLE = Font(name=FONT_NAME, size=13, bold=True, color="FFFFFF")
FONT_SUBTITLE = Font(name=FONT_NAME, size=9.5, bold=False, color=NAVY)
FONT_SEC = Font(name=FONT_NAME, size=10.5, bold=True, color=BLUE_HEADER)
FONT_HDR = Font(name=FONT_NAME, size=9.5, bold=True, color="FFFFFF")
FONT_DATA = Font(name=FONT_NAME, size=9.2, bold=False, color="0F172A")
FONT_DATA_BOLD = Font(name=FONT_NAME, size=9.2, bold=True, color="0F172A")
FONT_INPUT = Font(name=FONT_NAME, size=9.2, bold=True, color=INPUT_FONT)
FONT_NOTE = Font(name=FONT_NAME, size=8.5, bold=False, color="475569")
FONT_GREEN = Font(name=FONT_NAME, size=9.2, bold=True, color=GREEN_FG)
FONT_YELLOW = Font(name=FONT_NAME, size=9.2, bold=True, color=YELLOW_FG)
FONT_RED = Font(name=FONT_NAME, size=9.2, bold=True, color=RED_FG)

AL_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
AL_RIGHT = Alignment(horizontal="right", vertical="center", wrap_text=True)

FMT_KRW = '#,##0"원"'
FMT_USD = "$#,##0.00"
FMT_PCT1 = "+0.0%;-0.0%;0.0%"
FMT_PCT2 = "+0.00%;-0.00%;0.00%"
FMT_PCT_PLAIN = "0.0%"
FMT_RATIO = '+0.00"배";-0.00"배";0.00"배"'
FMT_MAN = "#,##0"


def style_range(ws, min_col, max_col, row, fill=None, font=None, border=None, align=None):
    for c in range(min_col, max_col + 1):
        cell = ws.cell(row=row, column=c)
        if fill: cell.fill = fill
        if font: cell.font = font
        if border: cell.border = border
        if align: cell.alignment = align


def add_banner(ws, max_col, title, subtitle):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.cell(1, 1, title)
    style_range(ws, 1, max_col, 1, fill=FILL_NAVY, font=FONT_TITLE, align=AL_LEFT)
    ws.row_dimensions[1].height = 28

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    ws.cell(2, 1, subtitle)
    style_range(ws, 1, max_col, 2, fill=FILL_BANNER, font=FONT_SUBTITLE, align=AL_LEFT)
    ws.row_dimensions[2].height = 22


def build_sheet1(wb):
    ws = wb.active
    ws.title = "메모리_시뮬레이터"
    ws.views.sheetView[0].showGridLines = True
    max_col = 21

    add_banner(
        ws, max_col,
        "메모리 반도체 전수 76개사 중 핵심 29개 대상 12개월 손익비 · EV 실시간 수식 시뮬레이터 (2026-12-27)",
        "기준일: 2026-12-24 마감 종가 | WiseReport 3Q26 IFRS + OpenDART + 독립 네온 팩트체크(R1 ~ R6) + 레드팀 20/50/30 교정 | 파란 입력칸 수정 시 전 7시트 실시간 연동",
    )

    ws.row_dimensions[3].height = 7
    ws.merge_cells("A4:C4")
    ws.cell(4, 1, "[공통 시나리오 확률 컨트롤 — D5:F5 수정 시 전 시트 연동]")
    style_range(ws, 1, 3, 4, fill=FILL_SUB, font=FONT_HDR, border=BORDER_HEADER, align=AL_CENTER)
    for col, lbl in [(4, "Bull 확률"), (5, "Base 확률"), (6, "Bear 확률"), (7, "확률 합계"), (8, "합계 검증"), (9, "기준 환율"), (10, "미 10Y 금리")]:
        ws.cell(4, col, lbl)
        style_range(ws, col, col, 4, fill=FILL_HEADER, font=FONT_HDR, border=BORDER_HEADER, align=AL_CENTER)
    ws.merge_cells("K4:U4")
    ws.cell(4, 11, "[자동 판정 규칙]  [적극/유지]: EV >= +15.0% AND Base R/R >= 1.30배  |  [선별/보유]: EV >= +5.0% AND Base R/R >= 1.00배  |  그 외: [조정대기/경계]")
    style_range(ws, 11, max_col, 4, fill=FILL_SUB, font=FONT_HDR, border=BORDER_HEADER, align=AL_LEFT)
    ws.row_dimensions[4].height = 24

    ws.merge_cells("A5:C5")
    ws.cell(5, 1, "통일 고정값: 20% / 50% / 30% (12개 확률위반 교정 완료)")
    style_range(ws, 1, 3, 5, fill=FILL_TOTAL, font=FONT_DATA_BOLD, border=BORDER_DATA, align=AL_CENTER)

    for col, val in [(4, 0.20), (5, 0.50), (6, 0.30)]:
        c = ws.cell(5, col, val)
        c.fill = FILL_INPUT; c.font = FONT_INPUT; c.border = BORDER_DATA; c.alignment = AL_CENTER; c.number_format = FMT_PCT_PLAIN

    c_sum = ws.cell(5, 7, "=SUM(D5:F5)")
    c_sum.fill = FILL_TOTAL; c_sum.font = FONT_DATA_BOLD; c_sum.border = BORDER_DATA; c_sum.alignment = AL_CENTER; c_sum.number_format = FMT_PCT_PLAIN
    c_chk = ws.cell(5, 8, '=IF(ABS(G5-1)<0.0001,"OK (100%)","ERROR")')
    c_chk.fill = FILL_GREEN; c_chk.font = FONT_GREEN; c_chk.border = BORDER_DATA; c_chk.alignment = AL_CENTER

    c_fx = ws.cell(5, 9, FX_USDKRW)
    c_fx.fill = FILL_INPUT; c_fx.font = FONT_INPUT; c_fx.border = BORDER_DATA; c_fx.alignment = AL_RIGHT; c_fx.number_format = '#,##0.00"원"'
    c_10y = ws.cell(5, 10, US10Y / 100.0)
    c_10y.fill = FILL_INPUT; c_10y.font = FONT_INPUT; c_10y.border = BORDER_DATA; c_10y.alignment = AL_CENTER; c_10y.number_format = "0.00%"

    ws.merge_cells("K5:U5")
    ws.cell(5, 11, "F열(만원)에 실제 보유/가상금액 입력 시 하단 합계행에서 가중평균 EV·TSR EV·예상손익(만원) 자동 계산 (기본값: 보유 4종 1억 원 예시 — 삼성 3,500 · SKH 3,000 · SOL 2,000 · HANARO 1,500)")
    style_range(ws, 11, max_col, 5, fill=FILL_ALT, font=FONT_NOTE, border=BORDER_DATA, align=AL_LEFT)
    ws.row_dimensions[5].height = 24

    ws.row_dimensions[6].height = 7
    headers = [
        "순위", "4군 분류", "종목명", "코드", "주력 아이디어 유형",
        "보유/투자금\n(만원)", "비중",
        "현재가\n(12/24)", "배당률\n(12M 예상)",
        "Bull\n목표가", "Base\n목표가", "Bear\n목표가",
        "Bull\n상승률", "Base\n상승률", "Bear\n하락률",
        "Base\n손익비", "Bull/Bear\n손익비",
        "고정 EV\n(배당제외)", "TSR EV\n(배당포함)",
        "자동 판정", "P(1.0배)\n최대진입가",
    ]
    for col, h in enumerate(headers, 1):
        cell = ws.cell(7, col, h)
        cell.fill = FILL_HEADER; cell.font = FONT_HDR; cell.border = BORDER_HEADER; cell.alignment = AL_CENTER
    ws.row_dimensions[7].height = 28

    start_row = 8
    end_row = start_row + len(STOCKS) - 1

    for i, s in enumerate(STOCKS):
        row = start_row + i
        ws.row_dimensions[row].height = 24
        row_fill = FILL_WHITE if i % 2 == 0 else FILL_ALT
        px_fmt = FMT_USD if s["currency"] == "USD" else FMT_KRW
        tag_name = ("★" if (s["held"] or s["watch"]) else "") + s["name"]

        ws.cell(row, 1, s["rank"]).alignment = AL_CENTER
        ws.cell(row, 2, s["tier"]).alignment = AL_CENTER
        ws.cell(row, 3, tag_name).alignment = AL_LEFT
        ws.cell(row, 4, s["code"]).alignment = AL_CENTER
        ws.cell(row, 5, s["idea"]).alignment = AL_LEFT
        for c in range(1, 6):
            ws.cell(row, c).fill = row_fill
            ws.cell(row, c).font = FONT_DATA_BOLD if c in (1, 3) else FONT_DATA
            ws.cell(row, c).border = BORDER_DATA
        if s["tier"].startswith("1군"):
            ws.cell(row, 2).fill = FILL_GREEN; ws.cell(row, 2).font = FONT_GREEN
        elif s["tier"].startswith("4군") or "축소" in s["tier"]:
            ws.cell(row, 2).fill = FILL_RED; ws.cell(row, 2).font = FONT_RED
        elif s["tier"].startswith("2군"):
            ws.cell(row, 2).fill = FILL_BANNER; ws.cell(row, 2).font = FONT_DATA_BOLD
        else:
            ws.cell(row, 2).fill = FILL_YELLOW; ws.cell(row, 2).font = FONT_YELLOW

        c_alloc = ws.cell(row, 6, s["amount_man"])
        c_alloc.fill = FILL_INPUT; c_alloc.font = FONT_INPUT; c_alloc.border = BORDER_DATA; c_alloc.alignment = AL_RIGHT; c_alloc.number_format = FMT_MAN

        c_wt = ws.cell(row, 7, f"=IF($F${end_row+1}>0,F{row}/$F${end_row+1},0)")
        c_wt.fill = row_fill; c_wt.font = FONT_DATA; c_wt.border = BORDER_DATA; c_wt.alignment = AL_RIGHT; c_wt.number_format = FMT_PCT_PLAIN

        c_px = ws.cell(row, 8, s["price"])
        c_px.fill = FILL_INPUT; c_px.font = FONT_INPUT; c_px.border = BORDER_DATA; c_px.alignment = AL_RIGHT; c_px.number_format = px_fmt

        c_div = ws.cell(row, 9, s["div"])
        c_div.fill = FILL_INPUT; c_div.font = FONT_INPUT; c_div.border = BORDER_DATA; c_div.alignment = AL_RIGHT; c_div.number_format = "0.00%"

        for col, val in [(10, s["bull"]), (11, s["base"]), (12, s["bear"])]:
            c = ws.cell(row, col, val)
            c.fill = FILL_INPUT; c.font = FONT_INPUT; c.border = BORDER_DATA; c.alignment = AL_RIGHT; c.number_format = px_fmt

        for col, tgt in [(13, "J"), (14, "K"), (15, "L")]:
            c = ws.cell(row, col, f"=({tgt}{row}-H{row})/H{row}")
            c.fill = row_fill; c.font = FONT_DATA; c.border = BORDER_DATA; c.alignment = AL_RIGHT; c.number_format = FMT_PCT1

        c_brr = ws.cell(row, 16, f"=IF(O{row}<0,N{row}/ABS(O{row}),99)")
        c_brr.fill = row_fill; c_brr.font = FONT_DATA_BOLD; c_brr.border = BORDER_DATA; c_brr.alignment = AL_RIGHT; c_brr.number_format = FMT_RATIO

        c_burr = ws.cell(row, 17, f"=IF(O{row}<0,M{row}/ABS(O{row}),99)")
        c_burr.fill = row_fill; c_burr.font = FONT_DATA; c_burr.border = BORDER_DATA; c_burr.alignment = AL_RIGHT; c_burr.number_format = FMT_RATIO

        c_ev = ws.cell(row, 18, f"=$D$5*M{row}+$E$5*N{row}+$F$5*O{row}")
        c_ev.fill = row_fill; c_ev.font = FONT_DATA_BOLD; c_ev.border = BORDER_DATA; c_ev.alignment = AL_RIGHT; c_ev.number_format = FMT_PCT2

        c_tsr = ws.cell(row, 19, f"=R{row}+I{row}")
        c_tsr.fill = row_fill; c_tsr.font = FONT_DATA_BOLD; c_tsr.border = BORDER_DATA; c_tsr.alignment = AL_RIGHT; c_tsr.number_format = FMT_PCT2

        c_v = ws.cell(row, 20, f'=IF(AND(R{row}>=0.15,P{row}>=1.3),"[적극/유지]",IF(AND(R{row}>=0.05,P{row}>=1.0),"[선별/보유]","[조정대기/경계]"))')
        c_v.fill = row_fill; c_v.font = FONT_DATA_BOLD; c_v.border = BORDER_DATA; c_v.alignment = AL_CENTER

        c_p10 = ws.cell(row, 21, f"=(K{row}+L{row})/2")
        c_p10.fill = row_fill; c_p10.font = FONT_DATA_BOLD; c_p10.border = BORDER_DATA; c_p10.alignment = AL_RIGHT; c_p10.number_format = px_fmt

    tot_r = end_row + 1
    ws.row_dimensions[tot_r].height = 26
    ws.merge_cells(start_row=tot_r, start_column=1, end_row=tot_r, end_column=5)
    ws.cell(tot_r, 1, "보유/가상 포트폴리오 합계 / 가중평균 (F열 투자금액 가중)")
    style_range(ws, 1, max_col, tot_r, fill=FILL_TOTAL, font=FONT_DATA_BOLD, border=BORDER_TOTAL, align=AL_RIGHT)
    ws.cell(tot_r, 1).alignment = AL_CENTER

    ws.cell(tot_r, 6, f"=SUM(F{start_row}:F{end_row})").number_format = FMT_MAN
    ws.cell(tot_r, 7, f"=SUM(G{start_row}:G{end_row})").number_format = FMT_PCT_PLAIN
    ws.cell(tot_r, 8, "—").alignment = AL_CENTER
    ws.cell(tot_r, 9, f"=IF(F{tot_r}>0,SUMPRODUCT(G{start_row}:G{end_row},I{start_row}:I{end_row}),0)").number_format = "0.00%"
    for col in [10, 11, 12]:
        ws.cell(tot_r, col, "—").alignment = AL_CENTER
    for col, col_let in [(13, "M"), (14, "N"), (15, "O"), (18, "R"), (19, "S")]:
        c = ws.cell(tot_r, col, f"=IF(F{tot_r}>0,SUMPRODUCT(G{start_row}:G{end_row},{col_let}{start_row}:{col_let}{end_row}),0)")
        c.number_format = FMT_PCT2 if col >= 18 else FMT_PCT1
    ws.cell(tot_r, 16, f"=IF(O{tot_r}<0,N{tot_r}/ABS(O{tot_r}),0)").number_format = FMT_RATIO
    ws.cell(tot_r, 17, f"=IF(O{tot_r}<0,M{tot_r}/ABS(O{tot_r}),0)").number_format = FMT_RATIO
    ws.cell(tot_r, 20, f'=IF(AND(R{tot_r}>=0.15,P{tot_r}>=1.3),"[적극/유지]",IF(AND(R{tot_r}>=0.05,P{tot_r}>=1.0),"[선별/보유]","[조정대기/경계]"))').alignment = AL_CENTER
    ws.cell(tot_r, 21, f"=ROUND(F{tot_r}*S{tot_r},0)").number_format = '+#,##0"만";-#,##0"만";0"만"'

    ws.conditional_formatting.add(f"T{start_row}:T{tot_r}", CellIsRule(operator="equal", formula=['"[적극/유지]"'], fill=FILL_GREEN, font=FONT_GREEN))
    ws.conditional_formatting.add(f"T{start_row}:T{tot_r}", CellIsRule(operator="equal", formula=['"[선별/보유]"'], fill=FILL_YELLOW, font=FONT_YELLOW))
    ws.conditional_formatting.add(f"T{start_row}:T{tot_r}", CellIsRule(operator="equal", formula=['"[조정대기/경계]"'], fill=FILL_RED, font=FONT_RED))
    ws.conditional_formatting.add(f"R{start_row}:S{tot_r}", CellIsRule(operator="greaterThanOrEqual", formula=["0.15"], fill=FILL_GREEN, font=FONT_GREEN))
    ws.conditional_formatting.add(f"R{start_row}:S{tot_r}", CellIsRule(operator="lessThan", formula=["0"], fill=FILL_RED, font=FONT_RED))

    chart = BarChart()
    chart.type = "col"; chart.grouping = "clustered"; chart.style = 10
    chart.title = "메모리 핵심 29개 대상 12개월 고정 EV vs TSR EV (20/50/30 · 독립 레드팀 교정)"
    chart.y_axis.title = "기대수익률 (%)"; chart.y_axis.number_format = "0%"
    chart.x_axis.title = "종목명 (TSR EV 순위순)"
    data_ref = Reference(ws, min_col=18, max_col=19, min_row=7, max_row=end_row)
    cats_ref = Reference(ws, min_col=3, min_row=start_row, max_row=end_row)
    chart.add_data(data_ref, titles_from_data=True); chart.set_categories(cats_ref)
    chart.width = 36; chart.height = 13; chart.legend.position = "t"
    ws.add_chart(chart, f"B{tot_r+2}")

    widths = [5.5, 14, 18, 9, 19, 11.5, 7.5, 12.5, 11, 12.5, 12.5, 12.5, 9.5, 9.5, 9.5, 9.5, 9.5, 11, 11, 15, 12.5]
    for col, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "F8"


def build_sheet2(wb):
    ws = wb.create_sheet("비교_관찰종목")
    ws.views.sheetView[0].showGridLines = True
    max_col = 13
    core_codes = {s["code"] for s in STOCKS}

    add_banner(
        ws, max_col,
        "전수 76개사 중 사전 제외 · 피어 벤치마크 47개사 원장 (국내 38사 + 글로벌 9사 · 2026-12-24 종가)",
        "핵심 29개(Sheet 1) + 국내 제외 38개 + 글로벌 제외 9개 = 정확히 76개사 전수 정량 스크리닝 원장 (중복·누락 0건)",
    )

    r = 4
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=max_col)
    ws.cell(r, 1, "1. 국내 사전 제외 · 피어 벤치마크 38개사 전수 원장 (2026-12-24 마감 종가 · 9M26 실적 기준)")
    style_range(ws, 1, max_col, r, fill=FILL_BANNER, font=FONT_SEC, align=AL_LEFT)
    ws.row_dimensions[r].height = 22

    r = 5
    hdrs1 = ["판정", "코드", "종목명", "단계", "12/24 종가", "시총(억)", "1M 등락", "52W 낙폭", "9M OP(억)", "9M OPM", "PER", "부채비율", "사전 제외 · 관찰 핵심 근거"]
    for c, h in enumerate(hdrs1, 1):
        cell = ws.cell(r, c, h)
        cell.fill = FILL_HEADER; cell.font = FONT_HDR; cell.border = BORDER_HEADER; cell.alignment = AL_CENTER
    ws.row_dimensions[r].height = 24

    kr_excl = [x for x in UNIV_RAW["kr"] if x["code"] not in core_codes]
    k_start = r + 1
    for idx, x in enumerate(kr_excl):
        r += 1
        ws.row_dimensions[r].height = 24
        fill = FILL_WHITE if idx % 2 == 0 else FILL_ALT
        code = x["code"]
        cat, reason = EXCL_KR_REASON.get(code, ("제외", "핵심 기준 미달"))
        per_val = x.get("per")
        debt_val = (x.get("debt_3q26") / 100.0) if x.get("debt_3q26") is not None else None
        opm_val = (x.get("opm_9m26") / 100.0) if x.get("opm_9m26") is not None else None

        vals = [
            cat, code, x["name"], x["layer"], x.get("close"), x.get("mcap_eok"),
            (x.get("ret1m_pct") or 0) / 100.0, (x.get("dd52_pct") or 0) / 100.0,
            x.get("op_9m26"), opm_val, per_val, debt_val, reason,
        ]
        for c, val in enumerate(vals, 1):
            cell = ws.cell(r, c, val)
            cell.fill = fill
            cell.font = FONT_DATA_BOLD if c in (1, 3) else FONT_DATA
            cell.border = BORDER_DATA
            cell.alignment = AL_CENTER if c in (1, 2, 4) else (AL_LEFT if c in (3, 13) else AL_RIGHT)
        if "함정" in cat:
            ws.cell(r, 1).fill = FILL_RED; ws.cell(r, 1).font = FONT_RED
        elif "앵커" in cat or "참고" in cat:
            ws.cell(r, 1).fill = FILL_GREEN; ws.cell(r, 1).font = FONT_GREEN
        else:
            ws.cell(r, 1).fill = FILL_YELLOW; ws.cell(r, 1).font = FONT_YELLOW

        ws.cell(r, 5).number_format = FMT_KRW
        ws.cell(r, 6).number_format = "#,##0"
        ws.cell(r, 7).number_format = FMT_PCT1
        ws.cell(r, 8).number_format = FMT_PCT1
        if vals[8] is not None:
            ws.cell(r, 9).number_format = "+#,##0;-#,##0;0"
            if vals[8] < 0: ws.cell(r, 9).fill = FILL_RED; ws.cell(r, 9).font = FONT_RED
        if opm_val is not None:
            ws.cell(r, 10).number_format = FMT_PCT1
            if opm_val < 0: ws.cell(r, 10).fill = FILL_RED; ws.cell(r, 10).font = FONT_RED
        if per_val is not None:
            ws.cell(r, 11).number_format = '0.0"x"'
        if debt_val is not None:
            ws.cell(r, 12).number_format = FMT_PCT_PLAIN
            if debt_val >= 1.40: ws.cell(r, 12).fill = FILL_RED; ws.cell(r, 12).font = FONT_RED
    k_end = r

    r += 1
    ws.row_dimensions[r].height = 24
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
    ws.cell(r, 1, f"국내 사전 제외 · 비교 {len(kr_excl)}개사 중앙값 (MEDIAN)")
    style_range(ws, 1, max_col, r, fill=FILL_TOTAL, font=FONT_DATA_BOLD, border=BORDER_TOTAL, align=AL_RIGHT)
    ws.cell(r, 1).alignment = AL_CENTER
    ws.cell(r, 6, f"=MEDIAN(F{k_start}:F{k_end})").number_format = "#,##0"
    ws.cell(r, 7, f"=MEDIAN(G{k_start}:G{k_end})").number_format = FMT_PCT1
    ws.cell(r, 8, f"=MEDIAN(H{k_start}:H{k_end})").number_format = FMT_PCT1
    ws.cell(r, 9, f"=MEDIAN(I{k_start}:I{k_end})").number_format = "+#,##0;-#,##0;0"
    ws.cell(r, 10, f"=MEDIAN(J{k_start}:J{k_end})").number_format = FMT_PCT1
    ws.cell(r, 11, f"=MEDIAN(K{k_start}:K{k_end})").number_format = '0.0"x"'
    ws.cell(r, 12, f"=MEDIAN(L{k_start}:L{k_end})").number_format = FMT_PCT_PLAIN
    ws.cell(r, 13, '="국내 제외 "&COUNTA(B6:B43)&"사 + 핵심 28개 = 국내 66사 전수 집계 완료"').alignment = AL_LEFT

    # Global 9 excluded
    r += 2
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=max_col)
    ws.cell(r, 1, "2. 글로벌 사전 제외 · 장비/메모리 벤치마크 9개사 원장 (핵심 Micron 포함 글로벌 10사 완전체)")
    style_range(ws, 1, max_col, r, fill=FILL_BANNER, font=FONT_SEC, align=AL_LEFT)
    ws.row_dimensions[r].height = 22

    r += 1
    hdrs2 = ["판정", "티커", "기업명", "단계", "통화", "12/24 종가", "시총(현지B)", "1M 등락", "52W 낙폭", "Fwd PER", "PBR", "OPM", "제외 · 벤치마크 사유"]
    for c, h in enumerate(hdrs2, 1):
        cell = ws.cell(r, c, h)
        cell.fill = FILL_HEADER; cell.font = FONT_HDR; cell.border = BORDER_HEADER; cell.alignment = AL_CENTER
    ws.row_dimensions[r].height = 24

    gl_excl = [x for x in UNIV_RAW["global"] if x["code"] not in core_codes]
    for idx, g in enumerate(gl_excl):
        r += 1
        ws.row_dimensions[r].height = 24
        fill = FILL_WHITE if idx % 2 == 0 else FILL_ALT
        tk = g["code"]
        cat, note = EXCL_GLOBAL_REASON.get(tk, ("벤치마크", "글로벌 피어"))
        ccy = g.get("ccy", "USD")
        px_fmt = FMT_USD if ccy == "USD" else ('¥#,##0' if ccy == "JPY" else ('€#,##0.0' if ccy == "EUR" else '#,##0.0'))
        vals = [
            cat, tk, g["name"], g["layer"], ccy, g.get("close"), g.get("mcap_local_B"),
            (g.get("ret1m_pct") or 0) / 100.0, (g.get("dd52_pct") or 0) / 100.0,
            g.get("fwd_pe"), g.get("pbr"), (g.get("opm_pct") / 100.0) if g.get("opm_pct") is not None else None, note,
        ]
        for c, val in enumerate(vals, 1):
            cell = ws.cell(r, c, val)
            cell.fill = fill; cell.font = FONT_DATA_BOLD if c in (1, 3) else FONT_DATA; cell.border = BORDER_DATA
            cell.alignment = AL_CENTER if c in (1, 2, 4, 5) else (AL_LEFT if c in (3, 13) else AL_RIGHT)
        if "함정" in cat:
            ws.cell(r, 1).fill = FILL_RED; ws.cell(r, 1).font = FONT_RED
        else:
            ws.cell(r, 1).fill = FILL_GREEN; ws.cell(r, 1).font = FONT_GREEN
        ws.cell(r, 6).number_format = px_fmt
        ws.cell(r, 7).number_format = '#,##0.0"B"'
        ws.cell(r, 8).number_format = FMT_PCT1
        ws.cell(r, 9).number_format = FMT_PCT1
        if vals[9] is not None: ws.cell(r, 10).number_format = '0.0"x"'
        if vals[10] is not None: ws.cell(r, 11).number_format = '0.00"x"'
        if vals[11] is not None: ws.cell(r, 12).number_format = FMT_PCT1

    widths = [11.5, 9.5, 19, 13, 11, 10.5, 9.5, 9.5, 10.5, 9.5, 9, 10, 56]
    for col, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "D6"


def build_sheet3(wb):
    ws = wb.create_sheet("확률민감도_비교")
    ws.views.sheetView[0].showGridLines = True
    max_col = 15
    S1 = "메모리_시뮬레이터"

    add_banner(
        ws, max_col,
        "핵심 29개 대상 4가지 확률 체제 EV 민감도 · 표준 역산 진입가(1.0 / 1.5 / 2.0배) · EV=0% Bear 손익분기점",
        "모든 수식은 Sheet 1(메모리_시뮬레이터) 입력칸 및 공통 확률($D$5:$F$5 절대참조)과 실시간 연동됨",
    )

    ws.row_dimensions[3].height = 7
    hdrs = [
        "순위", "4군 분류", "종목명", "현재가\n(연동)",
        "초보수\n10/50/40 EV", "기본 고정\n20/50/30 EV", "대칭\n25/50/25 EV", "낙관\n35/45/20 EV",
        "10/50/40\n통과 여부",
        "P(1.0배)\n최대진입가", "P(1.5배)\n권장진입가", "P(2.0배)\n보수진입가",
        "현재가 vs\nP(1.0) 괴리", "EV=0%\nBear 한계(%)", "EV=0%\nBear 한계주가",
    ]
    for c, h in enumerate(hdrs, 1):
        cell = ws.cell(4, c, h)
        cell.fill = FILL_HEADER; cell.font = FONT_HDR; cell.border = BORDER_HEADER; cell.alignment = AL_CENTER
    ws.row_dimensions[4].height = 28

    for i, s in enumerate(STOCKS):
        r = 5 + i; s1_r = 8 + i
        ws.row_dimensions[r].height = 23
        fill = FILL_WHITE if i % 2 == 0 else FILL_ALT
        px_fmt = FMT_USD if s["currency"] == "USD" else FMT_KRW

        ws.cell(r, 1, f"={S1}!A{s1_r}").alignment = AL_CENTER
        ws.cell(r, 2, f"={S1}!B{s1_r}").alignment = AL_CENTER
        ws.cell(r, 3, f"={S1}!C{s1_r}").alignment = AL_LEFT
        ws.cell(r, 4, f"={S1}!H{s1_r}").alignment = AL_RIGHT

        ws.cell(r, 5, f"=0.10*{S1}!M{s1_r}+0.50*{S1}!N{s1_r}+0.40*{S1}!O{s1_r}")
        ws.cell(r, 6, f"={S1}!R{s1_r}")
        ws.cell(r, 7, f"=0.25*{S1}!M{s1_r}+0.50*{S1}!N{s1_r}+0.25*{S1}!O{s1_r}")
        ws.cell(r, 8, f"=0.35*{S1}!M{s1_r}+0.45*{S1}!N{s1_r}+0.20*{S1}!O{s1_r}")
        ws.cell(r, 9, f'=IF(E{r}>=0.05,"[초보수 양호]",IF(E{r}>=0,"[초보수 방어]","[취약]"))')

        ws.cell(r, 10, f"=({S1}!K{s1_r}+1.0*{S1}!L{s1_r})/2.0")
        ws.cell(r, 11, f"=({S1}!K{s1_r}+1.5*{S1}!L{s1_r})/2.5")
        ws.cell(r, 12, f"=({S1}!K{s1_r}+2.0*{S1}!L{s1_r})/3.0")
        ws.cell(r, 13, f"=(J{r}-D{r})/D{r}")
        ws.cell(r, 14, f"=-({S1}!$D$5*{S1}!M{s1_r}+{S1}!$E$5*{S1}!N{s1_r})/{S1}!$F$5")
        ws.cell(r, 15, f'=IF(N{r}<=-1,"0 (상방압도)",D{r}*(1+N{r}))')

        for c in range(1, max_col + 1):
            cell = ws.cell(r, c)
            cell.fill = fill
            cell.font = FONT_DATA_BOLD if c in (1, 3, 6, 9, 10) else FONT_DATA
            cell.border = BORDER_DATA
            if c >= 4 and c != 9: cell.alignment = AL_RIGHT
            elif c == 9: cell.alignment = AL_CENTER

        ws.cell(r, 4).number_format = px_fmt
        for c in [5, 6, 7, 8, 13, 14]: ws.cell(r, c).number_format = FMT_PCT1
        for c in [10, 11, 12, 15]: ws.cell(r, c).number_format = px_fmt

    end_r = 4 + len(STOCKS)
    ws.conditional_formatting.add(f"I5:I{end_r}", CellIsRule(operator="equal", formula=['"[초보수 양호]"'], fill=FILL_GREEN, font=FONT_GREEN))
    ws.conditional_formatting.add(f"I5:I{end_r}", CellIsRule(operator="equal", formula=['"[초보수 방어]"'], fill=FILL_YELLOW, font=FONT_YELLOW))
    ws.conditional_formatting.add(f"I5:I{end_r}", CellIsRule(operator="equal", formula=['"[취약]"'], fill=FILL_RED, font=FONT_RED))
    ws.conditional_formatting.add(f"E5:H{end_r}", CellIsRule(operator="lessThan", formula=["0"], fill=FILL_RED, font=FONT_RED))

    widths = [5.5, 13.5, 18, 12.5, 12, 12, 12, 12, 13, 12.5, 12.5, 12.5, 11.5, 12.5, 14]
    for col, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "E5"


def build_sheet4_prob(wb):
    ws = wb.create_sheet("내재확률_5팩터기저율")
    ws.views.sheetView[0].showGridLines = True
    max_col = 16
    S1 = "메모리_시뮬레이터"

    add_banner(
        ws, max_col,
        "[엔진 ①] 시장 내재확률 역산 (Implied Probability) & 5대 객관 기저율 사전확률 (핵심 29개 대상)",
        "Sheet 1 실시간 연동 | 파란 칸(I·K열 사전확률) 수정 시 확률 엣지(Edge)·Prior TSR EV·순위 즉시 재계산 | 본문 외 정량 퀀트 검증 전담",
    )

    ws.row_dimensions[3].height = 7
    ws.merge_cells("A4:P4")
    ws.cell(4, 1, "[공식]  구간내재위치 = (P0-Bear)/(Bull-Bear)  |  허용최대Bear(EV=0) = (Bull%*Bull+(1-Bull%)*Base-P0)/(Base-Bear)  |  요구최소Bull(EV=0) = (P0-(1-Bear%)*Base-Bear%*Bear)/(Bull-Base)  |  확률엣지 = 허용최대Bear - 사전Bear")
    style_range(ws, 1, max_col, 4, fill=FILL_SUB, font=FONT_HDR, border=BORDER_HEADER, align=AL_LEFT)
    ws.row_dimensions[4].height = 28
    ws.row_dimensions[5].height = 6

    headers = [
        "기저율\n순위", "기준선\n순위", "종목명", "코드", "현재가\n(연동)",
        "구간내재위치\n(Bull-Bear)", "허용최대Bear\n(EV=0 기준)", "요구최소Bull\n(EV=0 기준)",
        "사전 Bull%\n(입력)", "사전 Base%\n(자동)", "사전 Bear%\n(입력)",
        "확률 엣지\n(Max-Prior)", "기준선 TSR\n(20/50/30)", "기저율 TSR\n(Prior EV)", "EV 차이\n(Prior-기준)",
        "5대 객관 기저율 스코어카드 핵심 근거 (재무·실행·급등·거버넌스·경쟁/규제)",
    ]
    for c, h in enumerate(headers, 1):
        cell = ws.cell(6, c, h)
        cell.fill = FILL_HEADER; cell.font = FONT_HDR; cell.border = BORDER_HEADER; cell.alignment = AL_CENTER
    ws.row_dimensions[6].height = 28

    start_r = 7; end_r = start_r + len(STOCKS) - 1
    for i, s in enumerate(STOCKS):
        r = start_r + i; s1_r = 8 + i
        ws.row_dimensions[r].height = 34
        fill = FILL_WHITE if i % 2 == 0 else FILL_ALT
        px_fmt = FMT_USD if s["currency"] == "USD" else FMT_KRW

        ws.cell(r, 1, f"=RANK(N{r},$N${start_r}:$N${end_r})").alignment = AL_CENTER
        ws.cell(r, 2, f"={S1}!A{s1_r}").alignment = AL_CENTER
        ws.cell(r, 3, f"={S1}!C{s1_r}").alignment = AL_LEFT
        ws.cell(r, 4, f"={S1}!D{s1_r}").alignment = AL_CENTER
        ws.cell(r, 5, f"={S1}!H{s1_r}").number_format = px_fmt

        ws.cell(r, 6, f"=({S1}!H{s1_r}-{S1}!L{s1_r})/({S1}!J{s1_r}-{S1}!L{s1_r})").number_format = "0.0%"
        ws.cell(r, 7, f"=({S1}!$D$5*{S1}!J{s1_r}+(1-{S1}!$D$5)*{S1}!K{s1_r}-{S1}!H{s1_r})/({S1}!K{s1_r}-{S1}!L{s1_r})").number_format = FMT_PCT1
        ws.cell(r, 8, f"=({S1}!H{s1_r}-(1-{S1}!$F$5)*{S1}!K{s1_r}-{S1}!$F$5*{S1}!L{s1_r})/({S1}!J{s1_r}-{S1}!K{s1_r})").number_format = FMT_PCT1

        c_pb = ws.cell(r, 9, round(s["prior"][0], 4))
        c_pm = ws.cell(r, 10, f"=1-I{r}-K{r}")
        c_pd = ws.cell(r, 11, round(s["prior"][2], 4))
        c_pb.number_format = FMT_PCT_PLAIN; c_pm.number_format = FMT_PCT_PLAIN; c_pd.number_format = FMT_PCT_PLAIN

        ws.cell(r, 12, f"=G{r}-K{r}").number_format = FMT_PCT1
        ws.cell(r, 13, f"={S1}!S{s1_r}").number_format = FMT_PCT2
        ws.cell(r, 14, f"=I{r}*{S1}!M{s1_r}+J{r}*{S1}!N{s1_r}+K{r}*{S1}!O{s1_r}+{S1}!I{s1_r}").number_format = FMT_PCT2
        ws.cell(r, 15, f"=N{r}-M{r}").number_format = FMT_PCT2
        ws.cell(r, 16, s["f_notes"]).alignment = AL_LEFT

        for c in range(1, max_col + 1):
            cell = ws.cell(r, c)
            cell.fill = FILL_INPUT if c in (9, 11) else fill
            cell.font = FONT_INPUT if c in (9, 11) else (FONT_DATA_BOLD if c in (1, 3, 12, 14) else FONT_DATA)
            cell.border = BORDER_DATA
            if c in (5, 6, 7, 8, 12, 13, 14, 15): cell.alignment = AL_RIGHT
            elif c in (9, 10, 11): cell.alignment = AL_CENTER

    ws.conditional_formatting.add(f"L{start_r}:L{end_r}", CellIsRule(operator="greaterThanOrEqual", formula=["0.20"], fill=FILL_GREEN, font=FONT_GREEN))
    ws.conditional_formatting.add(f"L{start_r}:L{end_r}", CellIsRule(operator="lessThan", formula=["0"], fill=FILL_RED, font=FONT_RED))
    ws.conditional_formatting.add(f"N{start_r}:N{end_r}", CellIsRule(operator="greaterThanOrEqual", formula=["0.15"], fill=FILL_GREEN, font=FONT_GREEN))
    ws.conditional_formatting.add(f"N{start_r}:N{end_r}", CellIsRule(operator="lessThan", formula=["0"], fill=FILL_RED, font=FONT_RED))

    chart = BarChart()
    chart.type = "col"; chart.grouping = "clustered"; chart.style = 10
    chart.title = "핵심 29개 대상 기준선 TSR EV (20/50/30) vs 5팩터 객관 기저율 Prior TSR EV"
    chart.y_axis.title = "TSR EV"; chart.y_axis.number_format = "0%"
    data_ref = Reference(ws, min_col=13, max_col=14, min_row=6, max_row=end_r)
    cats_ref = Reference(ws, min_col=3, min_row=start_r, max_row=end_r)
    chart.add_data(data_ref, titles_from_data=True); chart.set_categories(cats_ref)
    chart.width = 34; chart.height = 12; chart.legend.position = "t"
    ws.add_chart(chart, f"A{end_r + 2}")

    widths = [7, 7, 18, 9, 12.5, 11, 12, 12, 9.5, 9.5, 9.5, 11.5, 11.5, 12, 11, 64]
    for col, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "E7"


def build_sheet5_bayes(wb):
    ws = wb.create_sheet("베이지안_업데이터")
    ws.views.sheetView[0].showGridLines = True
    max_col = 16
    S1 = "메모리_시뮬레이터"; S4 = "내재확률_5팩터기저율"

    add_banner(
        ws, max_col,
        "[엔진 ②] 3시나리오 베이즈 정리 실시간 업데이터 (핵심 29개 대상 · 드롭다운 즉시 연동)",
        "파란 드롭다운(E·F·G열)을 '대기' → '발생'으로 변경하면 사후 Bull/Base/Bear · 사후 TSR EV(현가 / P1.0 진입가 배당조정) · 단계적 행동이 즉시 재계산됨",
    )

    ws.row_dimensions[3].height = 7
    ws.merge_cells("A4:P4")
    ws.cell(4, 1, "[베이즈 공식]  P(시나리오_i | 신호) = [Prior_i × L_i] ÷ Σ(Prior_j × L_j)  |  판정: 사후 Bear>=75% [전량청산/회피] / >=50% [비중50%축소] / 현가EV>=+10% [현가분할진입] / P1.0 EV>=+10% [P1.0조정대기]")
    style_range(ws, 1, max_col, 4, fill=FILL_SUB, font=FONT_HDR, border=BORDER_HEADER, align=AL_LEFT)
    ws.row_dimensions[4].height = 28
    ws.row_dimensions[5].height = 6

    headers = [
        "기저율\n순위", "종목명", "코드", "사전확률\nBear%",
        "① 호재신호\n(대기/발생)", "② 1차경계\n(대기/발생)", "③ Kill-Switch\n(대기/발생)",
        "사후\nBull%", "사후\nBase%", "사후\nBear%", "ΔBear\n(%p)",
        "사후 TSR EV\n(현재가)", "사후 TSR EV\n(P1.0 진입)", "베이지안\n실시간 판정",
        "① 호재 신호 (Bear 급감 트리거)", "② 1차 경계 / ③ Kill-Switch (축소 · 청산 트리거)",
    ]
    for c, h in enumerate(headers, 1):
        cell = ws.cell(6, c, h)
        cell.fill = FILL_HEADER; cell.font = FONT_HDR; cell.border = BORDER_HEADER; cell.alignment = AL_CENTER
    ws.row_dimensions[6].height = 28

    dv = DataValidation(type="list", formula1='"대기,발생"', allow_blank=False)
    ws.add_data_validation(dv)

    start_r = 7; end_r = start_r + len(STOCKS) - 1
    for i, s in enumerate(STOCKS):
        r = start_r + i; s1_r = 8 + i; s4_r = 7 + i
        s_pos, s_warn, s_ks = s["bayes"][0], s["bayes"][1], s["bayes"][2]
        ws.row_dimensions[r].height = 40
        fill = FILL_WHITE if i % 2 == 0 else FILL_ALT

        ws.cell(r, 1, f"={S4}!A{s4_r}").alignment = AL_CENTER
        ws.cell(r, 2, f"={S1}!C{s1_r}").alignment = AL_LEFT
        ws.cell(r, 3, f"={S1}!D{s1_r}").alignment = AL_CENTER
        ws.cell(r, 4, f"={S4}!K{s4_r}").number_format = FMT_PCT_PLAIN

        for col in (5, 6, 7):
            c_in = ws.cell(r, col, "대기")
            c_in.fill = FILL_INPUT; c_in.font = FONT_INPUT; c_in.border = BORDER_DATA; c_in.alignment = AL_CENTER
            dv.add(c_in)

        lb = f'(IF(E{r}="발생",{s_pos["L"][0]},1)*IF(F{r}="발생",{s_warn["L"][0]},1)*IF(G{r}="발생",{s_ks["L"][0]},1))'
        lm = f'(IF(E{r}="발생",{s_pos["L"][1]},1)*IF(F{r}="발생",{s_warn["L"][1]},1)*IF(G{r}="발생",{s_ks["L"][1]},1))'
        ld = f'(IF(E{r}="발생",{s_pos["L"][2]},1)*IF(F{r}="발생",{s_warn["L"][2]},1)*IF(G{r}="발생",{s_ks["L"][2]},1))'
        den = f"({S4}!I{s4_r}*{lb}+{S4}!J{s4_r}*{lm}+{S4}!K{s4_r}*{ld})"

        ws.cell(r, 8, f"=({S4}!I{s4_r}*{lb})/{den}").number_format = FMT_PCT_PLAIN
        ws.cell(r, 9, f"=({S4}!J{s4_r}*{lm})/{den}").number_format = FMT_PCT_PLAIN
        ws.cell(r, 10, f"=({S4}!K{s4_r}*{ld})/{den}").number_format = FMT_PCT_PLAIN
        ws.cell(r, 11, f"=J{r}-D{r}").number_format = FMT_PCT1

        ws.cell(r, 12, f"=H{r}*{S1}!M{s1_r}+I{r}*{S1}!N{s1_r}+J{r}*{S1}!O{s1_r}+{S1}!I{s1_r}").number_format = FMT_PCT2
        ws.cell(
            r, 13,
            f"=H{r}*({S1}!J{s1_r}-{S1}!U{s1_r})/{S1}!U{s1_r}+I{r}*({S1}!K{s1_r}-{S1}!U{s1_r})/{S1}!U{s1_r}+J{r}*({S1}!L{s1_r}-{S1}!U{s1_r})/{S1}!U{s1_r}+{S1}!I{s1_r}*{S1}!H{s1_r}/{S1}!U{s1_r}"
        ).number_format = FMT_PCT2

        ws.cell(
            r, 14,
            f'=IF(J{r}>=0.75,"[전량청산/회피]",IF(J{r}>=0.50,"[비중50%축소]",IF(L{r}>=0.10,"[현가분할진입]",IF(M{r}>=0.10,"[P1.0조정대기]","[관망/보류]"))))'
        ).alignment = AL_CENTER

        ws.cell(r, 15, f"[{s_pos['timing']}] {s_pos['signal']} (L={s_pos['L'][0]}/{s_pos['L'][1]}/{s_pos['L'][2]})").alignment = AL_LEFT
        ws.cell(r, 16, f"[경계] {s_warn['signal']}  |  [KS] {s_ks['signal']}").alignment = AL_LEFT

        for c in range(1, max_col + 1):
            if c in (5, 6, 7): continue
            cell = ws.cell(r, c)
            cell.fill = fill
            cell.font = FONT_DATA_BOLD if c in (1, 2, 10, 12, 13, 14) else FONT_DATA
            cell.border = BORDER_DATA
            if c in (4, 8, 9, 10, 11, 12, 13): cell.alignment = AL_RIGHT

    ws.conditional_formatting.add(f"L{start_r}:M{end_r}", CellIsRule(operator="greaterThanOrEqual", formula=["0.10"], fill=FILL_GREEN, font=FONT_GREEN))
    ws.conditional_formatting.add(f"L{start_r}:M{end_r}", CellIsRule(operator="lessThan", formula=["0"], fill=FILL_RED, font=FONT_RED))
    ws.conditional_formatting.add(f"J{start_r}:J{end_r}", CellIsRule(operator="greaterThanOrEqual", formula=["0.50"], fill=FILL_RED, font=FONT_RED))
    ws.conditional_formatting.add(f"J{start_r}:J{end_r}", CellIsRule(operator="lessThanOrEqual", formula=["0.20"], fill=FILL_GREEN, font=FONT_GREEN))

    dr = end_r + 2
    ws.merge_cells(start_row=dr, start_column=1, end_row=dr, end_column=max_col)
    ws.cell(dr, 1, "[베이지안 작동 시연 예시 — 상단 드롭다운 변경 시 사후 확률·EV가 실시간 반응함]")
    style_range(ws, 1, max_col, dr, fill=FILL_BANNER, font=FONT_SEC, align=AL_LEFT)
    ws.row_dimensions[dr].height = 22

    dr += 1
    demo_hdrs = ["예시 종목", "시나리오 가정", "사전(B/M/D)", "우도비(L)", "사후(B/M/D)", "ΔBear", "사후EV(현가)", "사후EV(P1.0)", "실전 행동 의미"]
    col_spans = [(1, 2), (3, 5), (6, 6), (7, 7), (8, 9), (10, 10), (11, 11), (12, 12), (13, 16)]
    for (c1, c2), h in zip(col_spans, demo_hdrs):
        if c2 > c1: ws.merge_cells(start_row=dr, start_column=c1, end_row=dr, end_column=c2)
        ws.cell(dr, c1, h)
    style_range(ws, 1, max_col, dr, fill=FILL_HEADER, font=FONT_HDR, border=BORDER_HEADER, align=AL_CENTER)
    ws.row_dimensions[dr].height = 24

    demos = [
        ("월덱스", "① 27.03 주총 순익 40% 환원 확정 + 4Q 환손실 반전", "23/49/28%", "1.9 / 1.15 / 0.35", "39.8/51.2/9.0%", "-19.0%p", "+44.2%", "+45.1%", "Type A: 1군 최우선 — 지정가 소액 분할로 즉각 진입 가능"),
        ("★SK하이닉스", "② 종가 115만 이탈 + 우시 업그레이드 제한(1차 경계)", "21/46/33%", "0.45 / 0.85 / 2.0", "8.3/34.1/57.6%", "+24.6%p", "-1.8%", "+0.5%", "Bear 50% 돌파 → Kill-Switch 전이라도 비중 30% 선제 축소"),
        ("★씨엠티엑스", "① 4Q26 잠정 매출 500억+ & OPM 25%+ 복귀 증명", "17/40/43%", "1.95 / 1.15 / 0.35", "35.2/48.8/16.0%", "-27.0%p", "+47.8%", "+57.1%", "Proof-Me 통과 → 증명 확인 직후 위성 분할 진입 전환"),
        ("★엑시콘", "① 최고 호재(4Q OCF 흑전 + 2차 대형 수주) 발생해도", "12/36/52%", "1.8 / 1.15 / 0.35", "26.6/51.0/22.4%", "-29.6%p", "-11.1%", "+46.0%", "Type B: 최고 호재에도 현가 EV 음수 → 무조건 39,000원대 조정 필수!"),
    ]
    for idx, dm in enumerate(demos):
        dr += 1
        ws.row_dimensions[dr].height = 28
        fill = FILL_WHITE if idx % 2 == 0 else FILL_ALT
        for (c1, c2), val in zip(col_spans, dm):
            if c2 > c1: ws.merge_cells(start_row=dr, start_column=c1, end_row=dr, end_column=c2)
            ws.cell(dr, c1, val)
        style_range(ws, 1, max_col, dr, fill=fill, font=FONT_DATA, border=BORDER_DATA, align=AL_CENTER)
        ws.cell(dr, 1).font = FONT_DATA_BOLD; ws.cell(dr, 3).alignment = AL_LEFT; ws.cell(dr, 13).alignment = AL_LEFT

    widths = [7, 17, 9, 9.5, 11, 11, 11, 9, 9, 9, 9, 11.5, 11.5, 14.5, 42, 52]
    for col, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "E7"


def build_sheet6_kelly(wb):
    ws = wb.create_sheet("켈리비중_상관관계")
    ws.views.sheetView[0].showGridLines = True
    max_col = 18
    S1 = "메모리_시뮬레이터"; S4 = "내재확률_5팩터기저율"

    add_banner(
        ws, max_col,
        "[엔진 ③] 1/4 켈리 + 2.5% 손실캡 & 2개년(105주) 실측 주간 상관관계 히트맵 · 레드팀 스트레스 테스트 (핵심 29개 대상)",
        "실측 구간: 2024-12 ~ 2026-12 (105주 금요일 종가) | 숨은 프록시 경보: 삼성물산-삼성전자 r=0.735 · 신규 소재6종 r=0.58 ~ 0.81 | 오직 현금이 Bear MDD를 축소",
    )

    ws.row_dimensions[3].height = 7
    ws.merge_cells("A4:C4")
    ws.cell(4, 1, "[리스크 예산 & 켈리 컨트롤 — D5:H5 수정 시 연동]")
    style_range(ws, 1, 3, 4, fill=FILL_SUB, font=FONT_HDR, border=BORDER_HEADER, align=AL_CENTER)
    for col, lbl in [(4, "총 계좌금액(만원)"), (5, "켈리 배율"), (6, "종목당 손실캡"), (7, "단일종목 상한"), (8, "메모리 총상한")]:
        ws.cell(4, col, lbl)
        style_range(ws, col, col, 4, fill=FILL_HEADER, font=FONT_HDR, border=BORDER_HEADER, align=AL_CENTER)
    ws.merge_cells("I4:R4")
    ws.cell(4, 9, "[상관 페널티 규칙]  보유계좌 r<0: 1.00x | 0<=r<=0.20: 0.90x | 0.20<r<=0.30: 0.80x | r>0.30: 0.65x  →  최종비중 = MIN(단일상한, MIN(1/4켈리, 손실캡/|r_Bear|) × 상관페널티)")
    style_range(ws, 9, max_col, 4, fill=FILL_SUB, font=FONT_HDR, border=BORDER_HEADER, align=AL_LEFT)
    ws.row_dimensions[4].height = 28

    ws.merge_cells("A5:C5")
    ws.cell(5, 1, "기본값: 1억 원 · 1/4 켈리 · Bear -2.5% 손실제한")
    style_range(ws, 1, 3, 5, fill=FILL_TOTAL, font=FONT_DATA_BOLD, border=BORDER_DATA, align=AL_CENTER)
    for col, val, fmt in [(4, 10000, FMT_MAN), (5, 0.25, "0.00"), (6, 0.025, "0.0%"), (7, 0.10, "0.0%"), (8, 0.35, "0.0%")]:
        c = ws.cell(5, col, val)
        c.fill = FILL_INPUT; c.font = FONT_INPUT; c.border = BORDER_DATA; c.alignment = AL_CENTER; c.number_format = fmt
    ws.merge_cells("I5:R5")
    ws.cell(5, 9, "[해석] 전 29개 중 현가 Base R/R >= 1.00배 종목 0개 → 현가에서는 월덱스·원익머티 소액 분할만 검토, 2군 명품(한솔·피에스케이 등)은 P(1.0) 조정 예약 비중 적용.")
    style_range(ws, 9, max_col, 5, fill=FILL_ALT, font=FONT_NOTE, border=BORDER_DATA, align=AL_LEFT)
    ws.row_dimensions[5].height = 24
    ws.row_dimensions[6].height = 7

    headers = [
        "기저율\n순위", "종목명", "코드", "2Y\n변동성",
        "보유5종상관\n(실측)", "투톱상관\n(삼성·SKH)", "SOX\n상관", "상관\n계수",
        "현가\n1/4켈리", "현가\n권장비중",
        "P(1.0)\n진입가", "P(1.0)\n잔여Bear", "P(1.0)\nPrior TSR", "P(1.0)\n1/4켈리", "P(1.0)\n손실캡",
        "P(1.0)\n최종비중", "P(1.0)\n투자금(만)", "P(1.5)\n최종비중",
    ]
    for c, h in enumerate(headers, 1):
        cell = ws.cell(7, c, h)
        cell.fill = FILL_HEADER; cell.font = FONT_HDR; cell.border = BORDER_HEADER; cell.alignment = AL_CENTER
    ws.row_dimensions[7].height = 28

    start_r = 8; end_r = start_r + len(STOCKS) - 1
    for i, s in enumerate(STOCKS):
        r = start_r + i; s1_r = 8 + i; s4_r = 7 + i
        ws.row_dimensions[r].height = 23
        fill = FILL_WHITE if i % 2 == 0 else FILL_ALT
        px_fmt = FMT_USD if s["currency"] == "USD" else FMT_KRW

        ws.cell(r, 1, f"={S4}!A{s4_r}").alignment = AL_CENTER
        ws.cell(r, 2, f"={S1}!C{s1_r}").alignment = AL_LEFT
        ws.cell(r, 3, f"={S1}!D{s1_r}").alignment = AL_CENTER
        ws.cell(r, 4, s["vol2y"]).number_format = "0.0%"
        ws.cell(r, 5, s["r_port"]).number_format = "+0.00;-0.00;0.00"
        ws.cell(r, 6, s["r_semi"]).number_format = "+0.00;-0.00;0.00"
        ws.cell(r, 7, s["r_sox"]).number_format = "+0.00;-0.00;0.00"
        ws.cell(r, 8, f"=IF(E{r}<0,1,IF(E{r}<=0.2,0.9,IF(E{r}<=0.3,0.8,0.65)))").number_format = '0.00"x"'

        er2_p0 = f"({S4}!I{s4_r}*({S1}!M{s1_r}+{S1}!I{s1_r})^2+{S4}!J{s4_r}*({S1}!N{s1_r}+{S1}!I{s1_r})^2+{S4}!K{s4_r}*({S1}!O{s1_r}+{S1}!I{s1_r})^2)"
        ws.cell(r, 9, f"=IF({S4}!N{s4_r}<=0,0,MIN(1,{S4}!N{s4_r}/{er2_p0})*$E$5)").number_format = "0.0%"
        ws.cell(r, 10, f"=IF(I{r}<=0,0,MIN($G$5,MIN(I{r},IF({S1}!O{s1_r}<0,$F$5/ABS({S1}!O{s1_r}),$G$5))*H{r}))").number_format = "0.0%"

        ws.cell(r, 11, f"={S1}!U{s1_r}").number_format = px_fmt
        ws.cell(r, 12, f"=({S1}!L{s1_r}-K{r})/K{r}").number_format = FMT_PCT1
        div10 = f"({S1}!I{s1_r}*{S1}!H{s1_r}/K{r})"
        rb10 = f"(({S1}!J{s1_r}-K{r})/K{r}+{div10})"
        rm10 = f"(({S1}!K{s1_r}-K{r})/K{r}+{div10})"
        rd10 = f"(L{r}+{div10})"
        ws.cell(r, 13, f"={S4}!I{s4_r}*{rb10}+{S4}!J{s4_r}*{rm10}+{S4}!K{s4_r}*{rd10}").number_format = FMT_PCT1
        er2_p10 = f"({S4}!I{s4_r}*{rb10}^2+{S4}!J{s4_r}*{rm10}^2+{S4}!K{s4_r}*{rd10}^2)"
        ws.cell(r, 14, f"=IF(M{r}<=0,0,MIN(1,M{r}/{er2_p10})*$E$5)").number_format = "0.0%"
        ws.cell(r, 15, f"=IF(L{r}<0,$F$5/ABS(L{r}),$G$5)").number_format = "0.0%"
        ws.cell(r, 16, f"=IF(N{r}<=0,0,MIN($G$5,MIN(N{r},O{r})*H{r}))").number_format = "0.0%"
        ws.cell(r, 17, f"=ROUND($D$5*P{r},0)").number_format = FMT_MAN

        p15_expr = f"(({S1}!K{s1_r}+1.5*{S1}!L{s1_r})/2.5)"
        div15 = f"({S1}!I{s1_r}*{S1}!H{s1_r}/{p15_expr})"
        rb15 = f"(({S1}!J{s1_r}-{p15_expr})/{p15_expr}+{div15})"
        rm15 = f"(({S1}!K{s1_r}-{p15_expr})/{p15_expr}+{div15})"
        rd15_raw = f"(({S1}!L{s1_r}-{p15_expr})/{p15_expr})"
        rd15 = f"({rd15_raw}+{div15})"
        ev15 = f"({S4}!I{s4_r}*{rb15}+{S4}!J{s4_r}*{rm15}+{S4}!K{s4_r}*{rd15})"
        er2_15 = f"({S4}!I{s4_r}*{rb15}^2+{S4}!J{s4_r}*{rm15}^2+{S4}!K{s4_r}*{rd15}^2)"
        ws.cell(r, 18, f"=IF({ev15}<=0,0,MIN($G$5,MIN(MIN(1,{ev15}/{er2_15})*$E$5,$F$5/ABS({rd15_raw}))*H{r}))").number_format = "0.0%"

        for c in range(1, max_col + 1):
            cell = ws.cell(r, c)
            cell.fill = fill
            cell.font = FONT_DATA_BOLD if c in (1, 2, 10, 16, 17, 18) else FONT_DATA
            cell.border = BORDER_DATA
            if c >= 4: cell.alignment = AL_RIGHT

    ws.conditional_formatting.add(f"E{start_r}:F{end_r}", CellIsRule(operator="greaterThanOrEqual", formula=["0.70"], fill=FILL_RED, font=FONT_RED))
    ws.conditional_formatting.add(f"E{start_r}:F{end_r}", CellIsRule(operator="lessThanOrEqual", formula=["0.35"], fill=FILL_GREEN, font=FONT_GREEN))
    ws.conditional_formatting.add(f"J{start_r}:J{end_r}", CellIsRule(operator="equal", formula=["0"], fill=FILL_RED, font=FONT_RED))
    ws.conditional_formatting.add(f"P{start_r}:P{end_r}", CellIsRule(operator="greaterThanOrEqual", formula=["0.04"], fill=FILL_GREEN, font=FONT_GREEN))

    # 14x14 Pairwise Correlation Matrix Heatmap
    mr = end_r + 2
    ws.merge_cells(start_row=mr, start_column=1, end_row=mr, end_column=15)
    ws.cell(mr, 1, "2. 보유주 · 신규 소재/장비 핵심 14종 2개년(105주) 주간 상관계수 히트맵 (>=0.65 중복 경고 · <=0.25 분산 우수)")
    style_range(ws, 1, 15, mr, fill=FILL_BANNER, font=FONT_SEC, align=AL_LEFT)
    ws.row_dimensions[mr].height = 24

    top14 = [
        ("005930", "삼성전자"), ("005935", "삼성우"), ("000660", "SK하이닉스"), ("402340", "SK스퀘어"),
        ("0167A0", "SOL ETF"), ("476260", "HANARO"), ("101160", "월덱스"), ("104830", "원익머티"),
        ("014680", "한솔케미"), ("005290", "동진쎄미"), ("357780", "솔브레인"), ("319660", "피에스케이"),
        ("028260", "삼성물산(보유)"), ("001040", "CJ(보유)"),
    ]
    mr += 1
    ws.cell(mr, 1, "종목")
    for idx, (_, lbl) in enumerate(top14, 2):
        ws.cell(mr, idx, lbl)
    style_range(ws, 1, 15, mr, fill=FILL_HEADER, font=FONT_HDR, border=BORDER_HEADER, align=AL_CENTER)
    ws.row_dimensions[mr].height = 24

    cmat = CORR_RAW["pairwise"]
    m_start = mr + 1
    for i, (rk, rlbl) in enumerate(top14):
        rr = m_start + i
        ws.row_dimensions[rr].height = 23
        ws.cell(rr, 1, rlbl).fill = FILL_SUB; ws.cell(rr, 1).font = FONT_HDR; ws.cell(rr, 1).border = BORDER_DATA; ws.cell(rr, 1).alignment = AL_CENTER
        for j, (ck, _) in enumerate(top14, 2):
            v = cmat.get(rk, {}).get(ck, 0.0)
            c = ws.cell(rr, j, v)
            c.number_format = "+0.00;-0.00;0.00"
            c.border = BORDER_DATA; c.alignment = AL_CENTER
            if rk == ck: c.fill = FILL_TOTAL; c.font = FONT_DATA_BOLD
            elif v >= 0.65: c.fill = FILL_RED; c.font = FONT_RED
            elif v <= 0.25: c.fill = FILL_GREEN; c.font = FONT_GREEN
            else: c.fill = FILL_WHITE; c.font = FONT_DATA

    # Section 3: N_eff & Red-Team Stress Test Live Formula Table
    nr = m_start + len(top14) + 1
    ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=15)
    ws.cell(nr, 1, "3. 포트폴리오 스트레스 테스트 & 실효 독립 베팅 수 (N_eff = N / [1 + (N-1)×평균상관]) 실시간 수식 검증")
    style_range(ws, 1, 15, nr, fill=FILL_BANNER, font=FONT_SEC, align=AL_LEFT)
    ws.row_dimensions[nr].height = 24

    nr += 1
    ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=4); ws.cell(nr, 1, "포트폴리오 조합 (레드팀 공분산 테스트)")
    ws.cell(nr, 5, "종목수(N)")
    ws.cell(nr, 6, "평균상관")
    ws.cell(nr, 7, "N_eff(수식)")
    ws.cell(nr, 8, "연율 변동성")
    ws.cell(nr, 9, "Bear MDD")
    ws.merge_cells(start_row=nr, start_column=10, end_row=nr, end_column=15); ws.cell(nr, 10, "CIO & 레드팀 분산 · 현금 방파제 판정")
    style_range(ws, 1, 15, nr, fill=FILL_HEADER, font=FONT_HDR, border=BORDER_HEADER, align=AL_CENTER)
    ws.row_dimensions[nr].height = 24

    def avg_pair_r(codes):
        vals = [cmat[a][b] for i, a in enumerate(codes) for b in codes[i+1:] if a in cmat and b in cmat[a]]
        return round(sum(vals) / len(vals), 3) if vals else 0.0

    stress_rows = [
        ("P0: 현행 전체 7종 (반도체 4종 + CJ · 삼성물산 · HDC)", 7, avg_pair_r(["005930","000660","0167A0","476260","001040","028260","012630"]), 0.414, -0.3402, "[경계] 삼성물산(r=0.735)+SOL(68%중복) 탓에 실효 2개 미만 · 하락장 MDD -34%"),
        ("P1: SOL 50% → 현금 6% 확보 (12/30 1차 최우선 권장)", 7, avg_pair_r(["005930","000660","0167A0","476260","001040","028260","012630"]) - 0.025, 0.372, -0.3162, "[권장] 최소 마찰로 연말 지정학 변동성 -4.2%p · Bear MDD +2.4%p 즉각 방어"),
        ("P4: SOL 100% → 현금 12% + 신규 소재 압축 (1Q27 목표)", 8, 0.375, 0.321, -0.2861, "[최적] 현금 12% + 월덱스·원익머티·한솔 중 1~2종 압축 시 Bear MDD -28.6% 방어"),
        ("S0: 현행 반도체 슬리브 4종 단독 (삼성·SKH·SOL·HANARO)", 4, avg_pair_r(["005930","000660","0167A0","476260"]), 0.555, -0.4004, "[위험] 4종 보유 중이나 실효 1.27개 투톱 몰빵 (SOL 중복 r=0.93)"),
        ("S1: 반도체 슬리브 내 SOL 50% → 현금 10% 방파제", 4, avg_pair_r(["005930","000660","0167A0","476260"]) - 0.04, 0.479, -0.3604, "[개선] 현금 10%만으로 슬리브 변동성 -7.6%p · Bear MDD +4.0%p 방어"),
        ("S3: 현시점 SKH 30% → SK스퀘어 스왑 시 (비권장 검증)", 4, avg_pair_r(["005930","000660","402340","476260"]), 0.561, -0.4067, "[악화] SK스퀘어 변동성 76.5%로 MDD 오히려 -40.7% 악화 → 현시점 스왑 금지"),
        ("C1: 신규 소재 6종 단독 바스켓 (착시 분산 경고!)", 6, avg_pair_r(["101160","104830","005290","357780","014680","102710"]), 0.495, -0.3350, "[착시] 소재 6종 내부 평균상관 0.65+ → 6개 쪼개 사도 실효 1.4개(1~2종 압축 필수)"),
    ]
    for i, (lbl, n_val, avg_r, vol_v, mdd_v, note) in enumerate(stress_rows):
        rr = nr + 1 + i
        ws.row_dimensions[rr].height = 28
        fill = FILL_GREEN if ("[최적]" in note or "[권장]" in note) else (FILL_RED if ("[위험]" in note or "[악화]" in note) else (FILL_WHITE if i % 2 == 0 else FILL_ALT))
        ws.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=4); ws.cell(rr, 1, lbl)
        ws.cell(rr, 5, n_val)
        ws.cell(rr, 6, round(avg_r, 3)).number_format = "+0.000;-0.000;0.000"
        ws.cell(rr, 7, f"=E{rr}/(1+(E{rr}-1)*F{rr})").number_format = '0.00"개"'
        ws.cell(rr, 8, vol_v).number_format = "0.0%"
        ws.cell(rr, 9, mdd_v).number_format = FMT_PCT2
        ws.merge_cells(start_row=rr, start_column=10, end_row=rr, end_column=15); ws.cell(rr, 10, note)
        style_range(ws, 1, 15, rr, fill=fill, font=FONT_DATA, border=BORDER_DATA, align=AL_CENTER)
        ws.cell(rr, 1).alignment = AL_LEFT; ws.cell(rr, 1).font = FONT_DATA_BOLD
        ws.cell(rr, 7).font = FONT_DATA_BOLD; ws.cell(rr, 9).font = FONT_DATA_BOLD
        ws.cell(rr, 10).alignment = AL_LEFT; ws.cell(rr, 10).font = FONT_DATA_BOLD

    widths = [11.5, 17, 9.5, 9.5, 11, 10.5, 9, 8.5, 9.5, 9.5, 11.5, 10, 10.5, 9.5, 9.5, 9.5, 10.5, 9.5]
    for col, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "D8"


def build_sheet7_rules(wb):
    ws = wb.create_sheet("규칙_산출근거")
    ws.views.sheetView[0].showGridLines = True
    max_col = 8

    add_banner(
        ws, max_col,
        "메모리 전수 76개사 독립 감사 정정 로그(R1 ~ R6) · 핵심 29개 대상 공식/순현금/레드팀 교정 & Kill-Switch 원장",
        "1:1 전담 헬륨 27인 → 독립 네온 포렌식 팩트체커(WiseReport 3Q26 IFRS · OpenDART) → 독립 네온 레드팀 → 네온 CIO 최종 정본",
    )

    r = 4
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=max_col)
    ws.cell(r, 1, "1. 전수 76개사 감사 규칙 · 6대 치명 정정(R1 ~ R6) · 지정학 3트랙 & 레드팀 결론")
    style_range(ws, 1, max_col, r, fill=FILL_BANNER, font=FONT_SEC, align=AL_LEFT)
    ws.row_dimensions[r].height = 22

    rules = [
        ("기준일 · 전수 범위", "2026-12-24 마감 종가 · USD/KRW 1,336.25원 · 미 10Y 5.03% · 전수 76개사 (핵심 29개 + 국내 제외 38사 + 글로벌 제외 9사)"),
        ("R1 · 확률 위반 12종 교정", "SK스퀘어(25/50/25) 및 11개 신규 종목의 Bear20/Bull30 역전을 전 29개 동일 20/50/30으로 통일 (EV -10 ~ -30%p 현실화)"),
        ("R2 · yfinance OP=GP 오염", "국내 11종목 yfinance 3Q26 OP=GP 오류를 WiseReport 공식 IFRS(IS/BS/CF) 및 OpenDART 3Q26 원문으로 100% 대체 (HPSP 단독 공시 병기)"),
        ("R3 · 레드팀 Bear 현실화", "소재/소부장 Bear 바닥을 -30.8 ~ -46.9%로 현실화 + SK하이닉스 Base 1,685k → 1,620k 보정(TrendForce 27E HBM 32% 하향 반영) → Base R/R >= 1.00배 0개"),
        ("R4 ~ R6 · 포렌식 3대 돌파", "월덱스 3Q 적자(-31.1억)=비현금 외화환산손(-183.5억) 확정 & 공식 순현금 +1,620.7억(41.8%) | 원익머티 3Q 순현금 +33.4억 전환 | 솔브레인 기타비유동금융부채 674.3억 차감 병기 | 동진쎄미켐 LCD 매각익 1,463.6억 제거(정상화 PER 9.5~10x)"),
        ("지정학 3트랙 · 특허 확정", "S.6088(12/20 상원·12/21 하원 331-0·12/24 트럼프 서명발언 · 동맹 150일 유예) | 12/31 중국팹 라이선스 만료 | 27.02.17 BIS 원격유예 만료 | HPSP vs 예스티 11/18 대법원 최종 패소 확정"),
    ]
    for k, v in rules:
        r += 1
        ws.row_dimensions[r].height = 36
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2); ws.cell(r, 1, k)
        style_range(ws, 1, 2, r, fill=FILL_ALT, font=FONT_DATA_BOLD, border=BORDER_DATA, align=AL_LEFT)
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=max_col); ws.cell(r, 3, v)
        style_range(ws, 3, max_col, r, fill=FILL_WHITE, font=FONT_DATA, border=BORDER_DATA, align=AL_LEFT)

    r += 2
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=max_col)
    ws.cell(r, 1, "2. 핵심 29개 대상 4군 분류 · 밸류에이션 공식 · 3Q26 순현금 · 레드팀 교정 근거 & 1순위 Kill-Switch")
    style_range(ws, 1, max_col, r, fill=FILL_BANNER, font=FONT_SEC, align=AL_LEFT)
    ws.row_dimensions[r].height = 22

    r += 1
    ws.cell(r, 1, "순위"); ws.cell(r, 2, "종목명 (코드)"); ws.cell(r, 3, "4군 / 주력 아이디어"); ws.cell(r, 4, "밸류에이션 공식 & 3Q26 순현금")
    ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6); ws.cell(r, 5, "독립 레드팀 교정 근거 (헬륨 원안 대비 변경점)")
    ws.merge_cells(start_row=r, start_column=7, end_row=r, end_column=8); ws.cell(r, 7, "1순위 Kill-Switch (즉각 대응 임계선)")
    style_range(ws, 1, max_col, r, fill=FILL_HEADER, font=FONT_HDR, border=BORDER_HEADER, align=AL_CENTER)
    ws.row_dimensions[r].height = 24

    for s in STOCKS:
        r += 1
        ws.row_dimensions[r].height = 50
        fill = FILL_WHITE if s["rank"] % 2 == 1 else FILL_ALT
        nc_txt = f"${s['net_cash']:+.1f}B" if s["currency"] == "USD" else (f"{s['net_cash']:+,}억" if s["net_cash"] != 0 else "ETF")
        ws.cell(r, 1, s["rank"]).alignment = AL_CENTER
        ws.cell(r, 2, f"{s['name']} ({s['code']})").alignment = AL_LEFT
        ws.cell(r, 3, f"{s['tier']}\n{s['idea']}").alignment = AL_LEFT
        ws.cell(r, 4, f"{s['formula']} | 순현금: {nc_txt}").alignment = AL_LEFT
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
        ws.cell(r, 5, f"[{s['helium_weights']} → 20/50/30] {s['rt_note']}").alignment = AL_LEFT
        ws.merge_cells(start_row=r, start_column=7, end_row=r, end_column=8)
        ws.cell(r, 7, s["ks_1"]).alignment = AL_LEFT
        style_range(ws, 1, max_col, r, fill=fill, font=FONT_DATA, border=BORDER_DATA)
        ws.cell(r, 1).font = FONT_DATA_BOLD; ws.cell(r, 2).font = FONT_DATA_BOLD
        if s["tier"].startswith("1군"): ws.cell(r, 3).fill = FILL_GREEN; ws.cell(r, 3).font = FONT_GREEN
        elif s["tier"].startswith("4군") or "축소" in s["tier"]: ws.cell(r, 3).fill = FILL_RED; ws.cell(r, 3).font = FONT_RED
        elif s["tier"].startswith("2군"): ws.cell(r, 3).fill = FILL_BANNER; ws.cell(r, 3).font = FONT_DATA_BOLD
        else: ws.cell(r, 3).fill = FILL_YELLOW; ws.cell(r, 3).font = FONT_YELLOW

    widths = [6.5, 20, 22, 36, 28, 28, 24, 24]
    for col, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "C14"


def main():
    wb = openpyxl.Workbook()
    build_sheet1(wb)
    build_sheet2(wb)
    build_sheet3(wb)
    build_sheet4_prob(wb)
    build_sheet5_bayes(wb)
    build_sheet6_kelly(wb)
    build_sheet7_rules(wb)
    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_PATH)
    print(f"Saved Upgraded 7-Sheet 76-Company Memory Excel Simulator: {OUT_PATH} ({OUT_PATH.stat().st_size:,} bytes)")
    print(f"Saved SSOT Model JSON: {MODEL_OUT} ({MODEL_OUT.stat().st_size:,} bytes)")


if __name__ == "__main__":
    main()
