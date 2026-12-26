#!/usr/bin/env python3
"""
글로벌(미국 10사 + 한국 7사) 핵심 보안 · PQC · AI 보안 17개 종목
(+ 미국 비핵심/벤치마크 16사 · ETF 3종 · 한국 사전제외 43개사 = 총 76개 기업)
12개월 시나리오(Bull/Base/Bear) 손익비 · EV 실시간 수식 시뮬레이터 엑셀 생성기.

- 단일 정본:
    scratch/security/cio_security_final_model.json
    scratch/security/us_security_universe.json
    scratch/security/kr_security_universe.json
    scratch/security/neon_factcheck_audit.json
    scratch/security/neon_redteam_audit.json
- 기준일: 2026-12-24 미국/한국 마감 종가 · USD/KRW = 1,338.01원 · 미 10Y = 5.03%
- 파란 글씨 / 연노란 배경 입력칸(현재가, 목표가, 공통 확률 D5:F5, 환율 K5, 투자금액, 배당률)을
  수정하면 4개 시트 전체가 즉시 재계산됨.
"""

import json
from pathlib import Path
import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

SEC_DIR = Path("/Users/jeongwoo/.gemini/antigravity-cli/brain/73f31969-272b-436b-a4d7-7bd764ad3827/scratch/security")
OUT_PATH = Path("/Users/jeongwoo/Documents/GitHub/record to text/보안/보안_시나리오_손익비_시뮬레이터.xlsx")

model = json.loads((SEC_DIR / "cio_security_final_model.json").read_text(encoding="utf-8"))
us_univ = json.loads((SEC_DIR / "us_security_universe.json").read_text(encoding="utf-8"))
kr_univ = json.loads((SEC_DIR / "kr_security_universe.json").read_text(encoding="utf-8"))
fc_audit = json.loads((SEC_DIR / "neon_factcheck_audit.json").read_text(encoding="utf-8"))
rt_audit = json.loads((SEC_DIR / "neon_redteam_audit.json").read_text(encoding="utf-8"))
prob_bundle = json.loads((SEC_DIR / "probabilistic_security_model.json").read_text(encoding="utf-8"))
corr_raw = json.loads((SEC_DIR / "empirical_correlations.json").read_text(encoding="utf-8"))
prob_by_id = {s["id"]: s for s in prob_bundle["stocks"]}

FONT_NAME = "Apple SD Gothic Neo"

NAVY = "1E293B"
BLUE_HEADER = "1E3A8A"
SUB_HEADER = "334155"
ACCENT_BLUE = "DBEAFE"
INPUT_BG = "FFFBEB"
INPUT_FONT = "1D4ED8"
FORMULA_BG = "FFFFFF"
ALT_BG = "F8FAFC"
TOTAL_BG = "EFF6FF"
GREEN_BG = "DCFCE7"
GREEN_FG = "166534"
YELLOW_BG = "FEF9C3"
YELLOW_FG = "854D0E"
RED_BG = "FEE2E2"
RED_FG = "991B1B"
GRAY_BORDER = "CBD5E1"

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

FONT_TITLE = Font(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
FONT_SUBTITLE = Font(name=FONT_NAME, size=9.5, bold=False, color=NAVY)
FONT_SEC = Font(name=FONT_NAME, size=11, bold=True, color=BLUE_HEADER)
FONT_HDR = Font(name=FONT_NAME, size=9.5, bold=True, color="FFFFFF")
FONT_DATA = Font(name=FONT_NAME, size=9.5, bold=False, color="0F172A")
FONT_DATA_BOLD = Font(name=FONT_NAME, size=9.5, bold=True, color="0F172A")
FONT_INPUT = Font(name=FONT_NAME, size=9.5, bold=True, color=INPUT_FONT)
FONT_NOTE = Font(name=FONT_NAME, size=8.5, bold=False, color="475569")
FONT_GREEN = Font(name=FONT_NAME, size=9.5, bold=True, color=GREEN_FG)
FONT_YELLOW = Font(name=FONT_NAME, size=9.5, bold=True, color=YELLOW_FG)
FONT_RED = Font(name=FONT_NAME, size=9.5, bold=True, color=RED_FG)

AL_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
AL_RIGHT = Alignment(horizontal="right", vertical="center", wrap_text=True)

FMT_KRW = '#,##0"원"'
FMT_USD = "$#,##0.00"
FMT_PCT1 = "+0.0%;-0.0%;0.0%"
FMT_PCT2 = "+0.00%;-0.00%;0.00%"
FMT_PCT_PLAIN = "0.0%"
FMT_RATIO = '+0.00"배";-0.00"배";0.00"배"'
FMT_X = '0.0"x"'
FMT_MAN = "#,##0"

US_NONCORE_NOTE = {
    "ZS": "2026-11-23 CRWD $43.9B 올스탁 인수 합의 (1.135 CRWD/ZS · 아비트라지 +1.82%)",
    "VRNS": "Proofpoint/Thoma Bravo 피인수 합의 (Buyout Pending · 상방 캡)",
    "SAIL": "Thoma Bravo Re-IPO IGA 전문 (성장 +16.5% · Fwd PE 68.5x)",
    "NTSK": "신규 SASE/AI 데이터보안 IPO (1M +56.7% · EV/Rev 19.2x 과열)",
    "RPD": "매출 역성장(-2.5%) 레거시 VM (EV/Rev 2.0x · TENB Bear 앵커)",
    "GEN": "소비자(B2C) 백신 Norton/Avast 중심 (Fwd PE 9.8x)",
    "AKAM": "CDN·엣지 + Guardicore 혼합 (성장 +6.4% · Fwd PE 17.2x)",
    "RDWR": "DDoS/ADC 틈새 소형주 (시총 $2.03B · 1M +36.7%)",
    "OSPN": "인증/전자서명 소형주 (시총 $0.97B · KICA 비교 참조)",
    "BB": "QNX 전장 OS + 보안통신 혼합 (YTD +244.6%)",
    "LAES": "PQC 하드웨어 보안칩 피어 (52W -56.9% · EV/Rev 3.1x · ICTK 버블 대조)",
    "ARQQ": "영국 양자암호 SW 적자주 (EV/Rev 416.5x · 52W -37.8%)",
    "CSCO": "네트워킹 + Splunk($28B) 보안 메가캡 (Fwd PE 22.0x)",
    "DDOG": "클라우드 옵저버빌리티 + Cloud SIEM 벤치마크 (성장 +35.2%)",
    "MSFT": "글로벌 보안 최대 공룡 ($30B+ ARR · Entra/Defender · Fwd PE 19.2x)",
    "ANT": "2026-12 IPO 프런티어 AI (시총 $2.1T · Claude Code Security 위협/제휴)",
    "CIBR": "미국 사이버보안 ETF 벤치마크 (1M +26.4% · 신고가 근접)",
    "HACK": "미국 사이버보안 ETF 벤치마크 (1M +28.2% · 신고가 근접)",
    "BUG": "미국 사이버보안 ETF 벤치마크 (1M +30.4% · 신고가 근접)",
}

KR_EXCL_REASON = {
    "307950": "현대차그룹 캡티브 SI (피지컬AI/SDV 본체 · 보안 비중 미미)",
    "012750": "물리/출동 경비·건물관리 중심 (사이버/PQC 팩터 상이)",
    "0091L0": "2026-12 신규 상장 (정기 DART 미누적 · 시총 1.09조 투기 과열)",
    "356680": "1M +125.6% 폭등 대비 9M26 적자(-8.6억) · OCF -35.4억 · PSR 16.3x",
    "079940": "클라우드/IDC(케이아이엔엑스 모회사) 본체 · 보안관제 비중 제한",
    "203650": "9M26 OCF -417.6억 유출 · 부채비율 305.1% · 비보안 자회사 비중 큼",
    "042510": "1M +120.2% 폭등 대비 9M26 영업적자(-18.6억) · 만성 저마진",
    "046970": "QKD 단일광자검출기 광통신 부품사 (FY25 적자 · 시총 3,015억 과열)",
    "158430": "1M +104.3% 폭등 대비 9M26 OCF -115.0억 순유출",
    "488280": "신규 상장 CTI (9M26 매출 64억 / OP -83.4억 대규모 적자)",
    "170790": "1M +138.6% 폭등 대비 9M26 OP 9.9억(OPM 2.1%) · OCF -10.0억",
    "115440": "QKD/PQC 광전송장비 — 9M26 OP -34.4억 · OCF -75.4억 적자전환",
    "067920": "SIEM/관제 — 9M26 OP -14.9억 · OCF -67.0억 적자전환",
    "150900": "1M +117.0% 폭등 대비 9M26 OP 2.4억 (OPM 0.7%)",
    "411080": "9M26 매출 46억 / OP -31.8억 · FY25 -17.7억 연속 적자",
    "053350": "FY25 -23.9억 · 9M26 -15.8억 연속 영업적자",
    "041460": "전자인증 흑자이나 시총 887억 소형 (동종 1위 한국정보인증 대표 분석)",
    "056360": "광전송장비 — 9M26 OP -35.9억 · OCF -30.8억 적자전환",
    "331740": "차량보안 — FY25 -135억 · 9M26 -88억 · 부채 168% 대규모 적자",
    "192250": "DB암호화/PKI — 시총 795억 소형주 제외",
    "050960": "SSL 가시성 흑자이나 시총 674억 소형주 제외",
    "465480": "SAP 보안 흑자이나 시총 580억 소형주 제외",
    "184230": "9M26 OCF -69.8억 순유출 · 부채비율 195.1%",
    "232830": "연속 적자 · 9M26 OCF -353억 · 부채비율 824.8% 극단 레버리지",
    "418250": "연속 적자(FY25 -43억 · 9M26 -10억) · 부채 123%",
    "430690": "망연계 — 연속 적자(FY25 -20억 · 9M26 -15억)",
    "290270": "1M +114.6% 폭등 대비 9M26 OP -2.5억 · OCF -49.5억 적자전환",
    "189690": "전자문서/리포팅 SW 비중 과다 (순수 보안 아님)",
    "434480": "시총 422억 초소형 · 9M26 OP -3.4억 적자전환",
    "131090": "시총 386억 초소형주 제외",
    "091440": "양자장비 — 연속 대규모 적자(FY25 -246억 · 9M26 -99억 · 부채 267%)",
    "356890": "시총 375억 초소형 · 9M26 OCF -9.3억 유출",
    "258790": "시총 360억 초소형 · 9M26 적자(-9.4억) · 부채 160%",
    "446840": "연속 적자(9M26 -34억) · 부채비율 289.9%",
    "208350": "시총 314억 초소형 · 9M26 OP -3.7억 적자전환",
    "075130": "시총 309억 초소형 · 저성장 제외",
    "333050": "시총 294억 초소형 · 9M26 OCF -10.1억 유출",
    "275630": "시총 224억 초소형 · 9M26 OP -22.7억 적자",
    "317120": "시총 222억 초소형 · 연속 적자(9M26 -38억) · 부채 150%",
    "424760": "시총 215억 초소형 · 9M26 OP -14.8억 적자",
    "290560": "시총 194억 초소형 · 디지털자산 테마 혼재",
    "083640": "시총 174억 초소형 · 9M26 OP -18.5억 적자",
    "303030": "시총 110억 초소형 · 연속 적자(9M26 -35억) · 부채 146%",
}


def style_range(ws, min_col, max_col, row, fill=None, font=None, border=None, align=None):
    for c in range(min_col, max_col + 1):
        cell = ws.cell(row=row, column=c)
        if fill:
            cell.fill = fill
        if font:
            cell.font = font
        if border:
            cell.border = border
        if align:
            cell.alignment = align


def add_banner(ws, max_col, title, subtitle):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.cell(1, 1, title)
    style_range(ws, 1, max_col, 1, fill=FILL_NAVY, font=FONT_TITLE, align=AL_LEFT)
    ws.row_dimensions[1].height = 30

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    ws.cell(2, 1, subtitle)
    style_range(ws, 1, max_col, 2, fill=FILL_BANNER, font=FONT_SUBTITLE, align=AL_LEFT)
    ws.row_dimensions[2].height = 22


def build_sheet1(wb):
    ws = wb.active
    ws.title = "보안_핵심시뮬레이터"
    ws.views.sheetView[0].showGridLines = True
    max_col = 21

    add_banner(
        ws, max_col,
        "글로벌(미국 10사 · 한국 7사) 보안 · PQC · AI 보안 17개 핵심 기업 12개월 손익비 · EV 실시간 시뮬레이터",
        "기준일: 2026-12-24 미국/한국 마감 종가 | SEC EDGAR 7건 FCF 교정 + 독립 네온 팩트체크(4 REJECT 재작업) + 레드팀 Bear 반영 | 파란 입력칸 수정 시 전 시트 자동 재계산",
    )

    ws.row_dimensions[3].height = 8
    ws.merge_cells("A4:C4")
    ws.cell(4, 1, "[공통 시나리오 확률 컨트롤 — D5:F5 수정 시 전 시트 연동]")
    style_range(ws, 1, 3, 4, fill=FILL_SUB, font=FONT_HDR, border=BORDER_HEADER, align=AL_CENTER)
    for col, lbl in [(4, "Bull 확률"), (5, "Base 확률"), (6, "Bear 확률"), (7, "확률 합계"), (8, "합계 검증"), (9, "기준 환율"), (10, "미 10Y 금리")]:
        ws.cell(4, col, lbl)
        style_range(ws, col, col, 4, fill=FILL_HEADER, font=FONT_HDR, border=BORDER_HEADER, align=AL_CENTER)
    ws.merge_cells("K4:U4")
    ws.cell(4, 11, "[자동 판정 규칙]  [적극/유지]: EV >= +15.0% AND Base R/R >= 1.30배  |  [선별/보유]: EV >= +5.0% AND Base R/R >= 1.00배  |  그 외: [조정대기/경계]")
    style_range(ws, 11, max_col, 4, fill=FILL_SUB, font=FONT_HDR, border=BORDER_HEADER, align=AL_LEFT)
    ws.row_dimensions[4].height = 26

    ws.merge_cells("A5:C5")
    ws.cell(5, 1, "고정 기본값: 20% / 50% / 30% (Bull 상한 30%)")
    style_range(ws, 1, 3, 5, fill=FILL_TOTAL, font=FONT_DATA_BOLD, border=BORDER_DATA, align=AL_CENTER)

    for col, val in [(4, 0.20), (5, 0.50), (6, 0.30)]:
        c = ws.cell(5, col, val)
        c.fill = FILL_INPUT; c.font = FONT_INPUT; c.border = BORDER_DATA; c.alignment = AL_CENTER; c.number_format = FMT_PCT_PLAIN

    c_sum = ws.cell(5, 7, "=SUM(D5:F5)")
    c_sum.fill = FILL_TOTAL; c_sum.font = FONT_DATA_BOLD; c_sum.border = BORDER_DATA; c_sum.alignment = AL_CENTER; c_sum.number_format = FMT_PCT_PLAIN
    c_chk = ws.cell(5, 8, '=IF(ABS(G5-1)<0.0001,"OK (100%)","ERROR")')
    c_chk.fill = FILL_GREEN; c_chk.font = FONT_GREEN; c_chk.border = BORDER_DATA; c_chk.alignment = AL_CENTER

    c_fx = ws.cell(5, 9, 1338.01)
    c_fx.fill = FILL_INPUT; c_fx.font = FONT_INPUT; c_fx.border = BORDER_DATA; c_fx.alignment = AL_RIGHT; c_fx.number_format = '#,##0.00"원"'
    c_10y = ws.cell(5, 10, 0.0503)
    c_10y.fill = FILL_INPUT; c_10y.font = FONT_INPUT; c_10y.border = BORDER_DATA; c_10y.alignment = AL_CENTER; c_10y.number_format = "0.00%"

    ws.merge_cells("K5:U5")
    ws.cell(5, 11, "가상투자금(F열, 원화 만원)에 관심 비중 입력 시 하단 합계행에서 US+KR 혼합 가중평균 EV·TSR EV·예상손익(만원) 자동 계산 (기본 예시: 미국 70% / 한국 30% 눌림목 대기 바스켓)")
    style_range(ws, 11, max_col, 5, fill=FILL_ALT, font=FONT_NOTE, border=BORDER_DATA, align=AL_LEFT)
    ws.row_dimensions[5].height = 26

    ws.row_dimensions[6].height = 8
    headers = [
        "순위", "시장", "종목명", "티커", "세부 포지션",
        "가상투자금\n(만원)", "비중",
        "현재가\n(12/24)", "배당률\n(예상)",
        "Bull\n목표가", "Base\n목표가", "Bear\n목표가",
        "Bull\n상승률", "Base\n상승률", "Bear\n하락률",
        "Base\n손익비", "Bull/Bear\n손익비",
        "CIO EV\n(배당제외)", "TSR EV\n(배당포함)",
        "자동 판정", "P(1.0배)\n최대진입가",
    ]
    for col, h in enumerate(headers, 1):
        cell = ws.cell(7, col, h)
        cell.fill = FILL_HEADER; cell.font = FONT_HDR; cell.border = BORDER_HEADER; cell.alignment = AL_CENTER
    ws.row_dimensions[7].height = 30

    start_row = 8
    end_row = start_row + len(model) - 1
    # Illustrative 70% US / 30% KR Watchlist Basket (10,000만원 = 1억 원)
    default_alloc = {
        "FTNT": 2500, "CHKP": 1500, "QLYS": 1500, "RBRK": 1500,
        "053300": 1000, "064400": 1000, "018260": 1000,
    }

    for i, r in enumerate(model):
        row = start_row + i
        ws.row_dimensions[row].height = 28
        row_fill = FILL_WHITE if i % 2 == 0 else FILL_ALT
        px_fmt = FMT_USD if r["ccy"] == "USD" else FMT_KRW

        ws.cell(row, 1, r["rank_all"]).alignment = AL_CENTER
        ws.cell(row, 2, r["rank_mkt"]).alignment = AL_CENTER
        ws.cell(row, 3, r["name"]).alignment = AL_LEFT
        ws.cell(row, 4, r["ticker"]).alignment = AL_CENTER
        ws.cell(row, 5, r["role"]).alignment = AL_LEFT
        for c in range(1, 6):
            ws.cell(row, c).fill = row_fill
            ws.cell(row, c).font = FONT_DATA_BOLD if c in (1, 3) else FONT_DATA
            ws.cell(row, c).border = BORDER_DATA

        # F: Virtual allocation (만원), G: Weight
        c_alloc = ws.cell(row, 6, default_alloc.get(r["ticker"], 0))
        c_alloc.fill = FILL_INPUT; c_alloc.font = FONT_INPUT; c_alloc.border = BORDER_DATA; c_alloc.alignment = AL_RIGHT; c_alloc.number_format = FMT_MAN

        c_wt = ws.cell(row, 7, f"=IF($F${end_row+1}>0,F{row}/$F${end_row+1},0)")
        c_wt.fill = row_fill; c_wt.font = FONT_DATA; c_wt.border = BORDER_DATA; c_wt.alignment = AL_RIGHT; c_wt.number_format = FMT_PCT_PLAIN

        # H: Current Price, I: Div Yield, J/K/L: Bull/Base/Bear (Native Currency)
        c_px = ws.cell(row, 8, r["price"])
        c_px.fill = FILL_INPUT; c_px.font = FONT_INPUT; c_px.border = BORDER_DATA; c_px.alignment = AL_RIGHT; c_px.number_format = px_fmt

        c_div = ws.cell(row, 9, round(r["div_yield"] / 100.0, 4))
        c_div.fill = FILL_INPUT; c_div.font = FONT_INPUT; c_div.border = BORDER_DATA; c_div.alignment = AL_RIGHT; c_div.number_format = "0.00%"

        for col, val in [(10, r["bull"]), (11, r["base"]), (12, r["bear"])]:
            c = ws.cell(row, col, val)
            c.fill = FILL_INPUT; c.font = FONT_INPUT; c.border = BORDER_DATA; c.alignment = AL_RIGHT; c.number_format = px_fmt

        # M/N/O: Bull%/Base%/Bear%
        for col, tgt in [(13, "J"), (14, "K"), (15, "L")]:
            c = ws.cell(row, col, f"=({tgt}{row}-H{row})/H{row}")
            c.fill = row_fill; c.font = FONT_DATA; c.border = BORDER_DATA; c.alignment = AL_RIGHT; c.number_format = FMT_PCT1

        # P: Base R/R, Q: Bull/Bear R/R
        c_brr = ws.cell(row, 16, f"=IF(O{row}<0,N{row}/ABS(O{row}),99)")
        c_brr.fill = row_fill; c_brr.font = FONT_DATA_BOLD; c_brr.border = BORDER_DATA; c_brr.alignment = AL_RIGHT; c_brr.number_format = FMT_RATIO

        c_burr = ws.cell(row, 17, f"=IF(O{row}<0,M{row}/ABS(O{row}),99)")
        c_burr.fill = row_fill; c_burr.font = FONT_DATA; c_burr.border = BORDER_DATA; c_burr.alignment = AL_RIGHT; c_burr.number_format = FMT_RATIO

        # R: EV, S: TSR EV
        c_ev = ws.cell(row, 18, f"=$D$5*M{row}+$E$5*N{row}+$F$5*O{row}")
        c_ev.fill = row_fill; c_ev.font = FONT_DATA_BOLD; c_ev.border = BORDER_DATA; c_ev.alignment = AL_RIGHT; c_ev.number_format = FMT_PCT2

        c_tsr = ws.cell(row, 19, f"=R{row}+I{row}")
        c_tsr.fill = row_fill; c_tsr.font = FONT_DATA_BOLD; c_tsr.border = BORDER_DATA; c_tsr.alignment = AL_RIGHT; c_tsr.number_format = FMT_PCT2

        # T: Verdict (Universal Text Tags!)
        c_v = ws.cell(row, 20, f'=IF(AND(R{row}>=0.15,P{row}>=1.3),"[적극/유지]",IF(AND(R{row}>=0.05,P{row}>=1.0),"[선별/보유]","[조정대기/경계]"))')
        c_v.fill = row_fill; c_v.font = FONT_DATA_BOLD; c_v.border = BORDER_DATA; c_v.alignment = AL_CENTER

        # U: P(1.0)
        c_p10 = ws.cell(row, 21, f"=(K{row}+L{row})/2")
        c_p10.fill = row_fill; c_p10.font = FONT_DATA_BOLD; c_p10.border = BORDER_DATA; c_p10.alignment = AL_RIGHT; c_p10.number_format = px_fmt

    # Summary Row (Row 25)
    tot_r = end_row + 1
    ws.row_dimensions[tot_r].height = 26
    ws.merge_cells(start_row=tot_r, start_column=1, end_row=tot_r, end_column=5)
    ws.cell(tot_r, 1, "가상 포트폴리오 합계 / 가중평균 (F열 투자금액 가중 · 현지통화 기준)")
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

    # Conditional Formatting
    ws.conditional_formatting.add(f"T{start_row}:T{tot_r}", CellIsRule(operator="equal", formula=['"[적극/유지]"'], fill=FILL_GREEN, font=FONT_GREEN))
    ws.conditional_formatting.add(f"T{start_row}:T{tot_r}", CellIsRule(operator="equal", formula=['"[선별/보유]"'], fill=FILL_YELLOW, font=FONT_YELLOW))
    ws.conditional_formatting.add(f"T{start_row}:T{tot_r}", CellIsRule(operator="equal", formula=['"[조정대기/경계]"'], fill=FILL_RED, font=FONT_RED))
    ws.conditional_formatting.add(f"R{start_row}:S{tot_r}", CellIsRule(operator="greaterThanOrEqual", formula=["0.15"], fill=FILL_GREEN, font=FONT_GREEN))
    ws.conditional_formatting.add(f"R{start_row}:S{tot_r}", CellIsRule(operator="lessThan", formula=["0"], fill=FILL_RED, font=FONT_RED))

    # Bar Chart: CIO EV vs TSR EV across all 17 companies
    chart = BarChart()
    chart.type = "col"
    chart.grouping = "clustered"
    chart.title = "미국 10사 · 한국 7사 12개월 기대수익률(EV) vs TSR EV (20/50/30 · 레드팀 통합)"
    chart.y_axis.title = "기대수익률 (%)"
    chart.y_axis.number_format = "0%"
    chart.x_axis.title = "종목명 (CIO 순위순)"
    chart.style = 10
    data_ref = Reference(ws, min_col=18, max_col=19, min_row=7, max_row=end_row)
    cats_ref = Reference(ws, min_col=3, min_row=start_row, max_row=end_row)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    chart.width = 30
    chart.height = 12
    chart.legend.position = "t"
    ws.add_chart(chart, f"B{tot_r+2}")

    widths = [5.5, 8.5, 14.5, 9, 34, 11.5, 7.5, 11.5, 11.5, 11.5, 11.5, 11.5, 9.5, 9.5, 9.5, 9.5, 9.5, 11.5, 11.5, 15.5, 11.5]
    for col, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "F8"


def build_sheet2(wb):
    ws = wb.create_sheet("비교_미국비핵심_한국43사")
    ws.views.sheetView[0].showGridLines = True
    max_col = 11

    add_banner(
        ws, max_col,
        "미국 비핵심·M&A·벤치마크 16사(+ETF 3종) & 한국 사전 제외 43개 상장 보안사 전수 비교표",
        "미국 26사+3 ETF 중 핵심 10사 외 19종(실시간 중앙값/평균 수식) + KRX 상장 보안/PQC/SI 50사 중 핵심 7사 외 43개사(OpenDART 3Q26 확정)",
    )

    # Section 1: US 16 Non-Core + 3 ETFs
    r = 4
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=max_col)
    ws.cell(r, 1, "1. 미국 비핵심 · M&A 진행 · 양자 · 하이퍼스케일러 16개사 + 대표 ETF 3종 (2026-12-24 마감)")
    style_range(ws, 1, max_col, r, fill=FILL_BANNER, font=FONT_SEC, align=AL_LEFT)
    ws.row_dimensions[r].height = 22

    r = 5
    hdrs1 = ["티커", "기업명 / ETF", "12/24 종가", "1M 등락", "YTD 등락", "52W 고점대비", "시총($B)", "EV/Rev", "Fwd PE", "매출성장", "제외 사유 및 벤치마크 역할"]
    for c, h in enumerate(hdrs1, 1):
        cell = ws.cell(r, c, h)
        cell.fill = FILL_HEADER; cell.font = FONT_HDR; cell.border = BORDER_HEADER; cell.alignment = AL_CENTER
    ws.row_dimensions[r].height = 24

    core_us = {"PANW", "CRWD", "FTNT", "NET", "OKTA", "RBRK", "CHKP", "S", "QLYS", "TENB"}
    us_non = [x for x in us_univ if x["ticker"] not in core_us and x["ticker"] != "KRW=X"]
    u_start = r + 1
    for idx, x in enumerate(us_non):
        r += 1
        ws.row_dimensions[r].height = 26
        fill = FILL_WHITE if idx % 2 == 0 else FILL_ALT
        p = x.get("price") or {}
        y = x.get("yf_info") or {}
        tk = x["ticker"]
        mc_b = round(y["marketCap"] / 1e9, 2) if y.get("marketCap") else None
        evr = round(y["enterpriseToRevenue"], 2) if (y.get("enterpriseToRevenue") and y["enterpriseToRevenue"] < 100) else None
        fpe = round(y["forwardPE"], 1) if (y.get("forwardPE") and 0 < y["forwardPE"] < 300) else None
        rg = round(y["revenueGrowth"], 4) if y.get("revenueGrowth") is not None else None
        vals = [
            tk, x["name"], p.get("close") or 0,
            (p.get("m1_pct") or 0) / 100.0,
            (p.get("ytd_pct") or 0) / 100.0,
            (p.get("from_52w_high_pct") or 0) / 100.0,
            mc_b, evr, fpe, rg,
            US_NONCORE_NOTE.get(tk, x.get("role", "")),
        ]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(r, c, v)
            cell.fill = fill
            cell.font = FONT_DATA_BOLD if c == 1 else FONT_DATA
            cell.border = BORDER_DATA
            cell.alignment = AL_CENTER if c == 1 else (AL_LEFT if c in (2, 11) else AL_RIGHT)
        ws.cell(r, 3).number_format = FMT_USD
        ws.cell(r, 4).number_format = FMT_PCT1
        ws.cell(r, 5).number_format = FMT_PCT1
        ws.cell(r, 6).number_format = FMT_PCT1
        if mc_b is not None: ws.cell(r, 7).number_format = "$#,##0.00"
        if evr is not None: ws.cell(r, 8).number_format = FMT_X
        if fpe is not None: ws.cell(r, 9).number_format = FMT_X
        if rg is not None: ws.cell(r, 10).number_format = FMT_PCT1
    u_end = r

    # Summary row (MEDIAN / AVERAGE)
    r += 1
    ws.row_dimensions[r].height = 24
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
    ws.cell(r, 1, "미국 비핵심·벤치마크 중앙값 (MEDIAN)")
    style_range(ws, 1, max_col, r, fill=FILL_TOTAL, font=FONT_DATA_BOLD, border=BORDER_TOTAL, align=AL_RIGHT)
    ws.cell(r, 1).alignment = AL_CENTER
    ws.cell(r, 4, f"=MEDIAN(D{u_start}:D{u_end})").number_format = FMT_PCT1
    ws.cell(r, 5, f"=MEDIAN(E{u_start}:E{u_end})").number_format = FMT_PCT1
    ws.cell(r, 6, f"=MEDIAN(F{u_start}:F{u_end})").number_format = FMT_PCT1
    ws.cell(r, 7, f"=MEDIAN(G{u_start}:G{u_end})").number_format = "$#,##0.00"
    ws.cell(r, 8, f"=MEDIAN(H{u_start}:H{u_end})").number_format = FMT_X
    ws.cell(r, 9, f"=MEDIAN(I{u_start}:I{u_end})").number_format = FMT_X
    ws.cell(r, 10, f"=MEDIAN(J{u_start}:J{u_end})").number_format = FMT_PCT1
    ws.cell(r, 11, '="평균 EV/Rev: "&TEXT(AVERAGE(H' + str(u_start) + ':H' + str(u_end) + '),"0.0")&"x | 평균 Fwd PE: "&TEXT(AVERAGE(I' + str(u_start) + ':I' + str(u_end) + '),"0.0")&"x"').alignment = AL_LEFT

    # Section 2: All 43 KR Pre-Excluded Listed Security Companies
    r += 2
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=max_col)
    ws.cell(r, 1, "2. 한국 상장 보안·PQC·SI 사전 제외 43개사 전수 명단 (OpenDART 3Q26 확정 · 시총 내림차순)")
    style_range(ws, 1, max_col, r, fill=FILL_BANNER, font=FONT_SEC, align=AL_LEFT)
    ws.row_dimensions[r].height = 22

    r += 1
    hdrs2 = ["코드", "종목명", "12/24 종가", "1M 등락", "시총(억)", "9M26 매출(억)", "9M26 OP(억)", "9M26 OCF(억)", "부채비율", "FY25 OP(억)", "사전 제외 핵심 근거"]
    for c, h in enumerate(hdrs2, 1):
        cell = ws.cell(r, c, h)
        cell.fill = FILL_HEADER; cell.font = FONT_HDR; cell.border = BORDER_HEADER; cell.alignment = AL_CENTER
    ws.row_dimensions[r].height = 24

    core_kr = {"018260", "064400", "053800", "263860", "053300", "136540", "456010"}
    kr_excl = sorted([x for x in kr_univ if x["code"] not in core_kr], key=lambda z: -(z.get("krx_marcap_b") or 0))
    for idx, x in enumerate(kr_excl):
        r += 1
        ws.row_dimensions[r].height = 24
        fill = FILL_WHITE if idx % 2 == 0 else FILL_ALT
        p = x.get("price") or {}
        f3 = x.get("fs_3q26") or {}
        f25 = x.get("fs_fy25") or {}
        rev9 = round(f3["rev"] / 1e8, 1) if f3.get("rev") is not None else None
        op9 = round(f3["op"] / 1e8, 1) if f3.get("op") is not None else None
        ocf9 = round(f3["ocf"] / 1e8, 1) if f3.get("ocf") is not None else None
        dr = round(f3["debt_ratio_pct"] / 100.0, 3) if f3.get("debt_ratio_pct") is not None else None
        op25 = round(f25["op"] / 1e8, 1) if f25.get("op") is not None else None
        vals = [
            x["code"], x["name"], p.get("close") or 0,
            (p.get("m1_pct") or 0) / 100.0,
            x.get("krx_marcap_b") or 0,
            rev9, op9, ocf9, dr, op25,
            KR_EXCL_REASON.get(x["code"], "체급·수익성·현금흐름 기준 미달"),
        ]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(r, c, v)
            cell.fill = fill
            cell.font = FONT_DATA_BOLD if c == 2 else FONT_DATA
            cell.border = BORDER_DATA
            cell.alignment = AL_CENTER if c == 1 else (AL_LEFT if c in (2, 11) else AL_RIGHT)
        ws.cell(r, 3).number_format = FMT_KRW
        ws.cell(r, 4).number_format = FMT_PCT1
        ws.cell(r, 5).number_format = "#,##0.0"
        if rev9 is not None: ws.cell(r, 6).number_format = "#,##0.0"
        if op9 is not None:
            ws.cell(r, 7).number_format = "+#,##0.0;-#,##0.0;0.0"
            if op9 < 0: ws.cell(r, 7).fill = FILL_RED; ws.cell(r, 7).font = FONT_RED
        if ocf9 is not None:
            ws.cell(r, 8).number_format = "+#,##0.0;-#,##0.0;0.0"
            if ocf9 < 0: ws.cell(r, 8).fill = FILL_RED; ws.cell(r, 8).font = FONT_RED
        if dr is not None: ws.cell(r, 9).number_format = FMT_PCT_PLAIN
        if op25 is not None: ws.cell(r, 10).number_format = "+#,##0.0;-#,##0.0;0.0"

    widths = [10, 26, 12, 10, 11, 12.5, 11.5, 11.5, 10, 11.5, 48]
    for col, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "D6"


def build_sheet3(wb):
    ws = wb.create_sheet("확률민감도_비교")
    ws.views.sheetView[0].showGridLines = True
    max_col = 15

    add_banner(
        ws, max_col,
        "미국 10사 · 한국 7사 4가지 확률 체제 EV 민감도 · 표준 역산 진입가(1.0 / 1.5 / 2.0배) · EV=0% Bear 손익분기점",
        "모든 수식은 1번 시트(보안_핵심시뮬레이터) 입력칸 및 공통 확률($D$5:$F$5)과 실시간 연동됨 | 현재가 대비 P(1.0) 괴리가 음수(-)일수록 추가 조정 대기 필요",
    )

    ws.row_dimensions[3].height = 8
    hdrs = [
        "순위", "시장", "종목명", "현재가\n(연동)",
        "초보수\n10/50/40 EV", "기본 고정\n20/50/30 EV", "대칭\n25/50/25 EV", "낙관\n35/45/20 EV",
        "10/50/40\n통과 여부",
        "P(1.0배)\n최대진입가", "P(1.5배)\n권장진입가", "P(2.0배)\n보수진입가",
        "현재가 vs\nP(1.0) 괴리", "EV=0%\nBear 한계(%)", "EV=0%\nBear 한계주가",
    ]
    for c, h in enumerate(hdrs, 1):
        cell = ws.cell(4, c, h)
        cell.fill = FILL_HEADER; cell.font = FONT_HDR; cell.border = BORDER_HEADER; cell.alignment = AL_CENTER
    ws.row_dimensions[4].height = 30

    for i, m in enumerate(model):
        r = 5 + i
        s1_r = 8 + i
        ws.row_dimensions[r].height = 23
        fill = FILL_WHITE if i % 2 == 0 else FILL_ALT
        px_fmt = FMT_USD if m["ccy"] == "USD" else FMT_KRW

        ws.cell(r, 1, f"=보안_핵심시뮬레이터!A{s1_r}").alignment = AL_CENTER
        ws.cell(r, 2, f"=보안_핵심시뮬레이터!B{s1_r}").alignment = AL_CENTER
        ws.cell(r, 3, f"=보안_핵심시뮬레이터!C{s1_r}").alignment = AL_LEFT
        ws.cell(r, 4, f"=보안_핵심시뮬레이터!H{s1_r}").alignment = AL_RIGHT

        # 4 probability regimes
        ws.cell(r, 5, f"=0.10*보안_핵심시뮬레이터!M{s1_r}+0.50*보안_핵심시뮬레이터!N{s1_r}+0.40*보안_핵심시뮬레이터!O{s1_r}")
        ws.cell(r, 6, f"=보안_핵심시뮬레이터!R{s1_r}")
        ws.cell(r, 7, f"=0.25*보안_핵심시뮬레이터!M{s1_r}+0.50*보안_핵심시뮬레이터!N{s1_r}+0.25*보안_핵심시뮬레이터!O{s1_r}")
        ws.cell(r, 8, f"=0.35*보안_핵심시뮬레이터!M{s1_r}+0.45*보안_핵심시뮬레이터!N{s1_r}+0.20*보안_핵심시뮬레이터!O{s1_r}")
        ws.cell(r, 9, f'=IF(E{r}>=0.05,"[초보수 양호]",IF(E{r}>=0,"[초보수 방어]","[취약]"))')

        # P(1.0), P(1.5), P(2.0) — standard Base/Bear formula!
        ws.cell(r, 10, f"=(보안_핵심시뮬레이터!K{s1_r}+1.0*보안_핵심시뮬레이터!L{s1_r})/2.0")
        ws.cell(r, 11, f"=(보안_핵심시뮬레이터!K{s1_r}+1.5*보안_핵심시뮬레이터!L{s1_r})/2.5")
        ws.cell(r, 12, f"=(보안_핵심시뮬레이터!K{s1_r}+2.0*보안_핵심시뮬레이터!L{s1_r})/3.0")
        ws.cell(r, 13, f"=(J{r}-D{r})/D{r}")

        # EV=0% Bear limit using ABSOLUTE references $D$5, $E$5, $F$5!
        ws.cell(r, 14, f"=-(보안_핵심시뮬레이터!$D$5*보안_핵심시뮬레이터!M{s1_r}+보안_핵심시뮬레이터!$E$5*보안_핵심시뮬레이터!N{s1_r})/보안_핵심시뮬레이터!$F$5")
        ws.cell(r, 15, f'=IF(N{r}<=-1,"0 (상방압도)",D{r}*(1+N{r}))')

        for c in range(1, max_col + 1):
            cell = ws.cell(r, c)
            cell.fill = fill
            cell.font = FONT_DATA_BOLD if c in (1, 3, 6, 9, 10) else FONT_DATA
            cell.border = BORDER_DATA
            if c >= 4 and c != 9:
                cell.alignment = AL_RIGHT
            elif c == 9:
                cell.alignment = AL_CENTER

        ws.cell(r, 4).number_format = px_fmt
        for c in [5, 6, 7, 8, 13, 14]:
            ws.cell(r, c).number_format = FMT_PCT1
        for c in [10, 11, 12, 15]:
            ws.cell(r, c).number_format = px_fmt

    end_r = 4 + len(model)
    ws.conditional_formatting.add(f"I5:I{end_r}", CellIsRule(operator="equal", formula=['"[초보수 양호]"'], fill=FILL_GREEN, font=FONT_GREEN))
    ws.conditional_formatting.add(f"I5:I{end_r}", CellIsRule(operator="equal", formula=['"[초보수 방어]"'], fill=FILL_YELLOW, font=FONT_YELLOW))
    ws.conditional_formatting.add(f"I5:I{end_r}", CellIsRule(operator="equal", formula=['"[취약]"'], fill=FILL_RED, font=FONT_RED))
    ws.conditional_formatting.add(f"E5:H{end_r}", CellIsRule(operator="lessThan", formula=["0"], fill=FILL_RED, font=FONT_RED))

    widths = [5.5, 8.5, 14.5, 11.5, 12.5, 12.5, 12.5, 12.5, 13, 11.5, 11.5, 11.5, 11.5, 12.5, 14.5]
    for col, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "E5"


def build_sheet4(wb):
    ws = wb.create_sheet("규칙_산출근거")
    ws.views.sheetView[0].showGridLines = True
    max_col = 8

    add_banner(
        ws, max_col,
        "보안 섹터 고정 규칙 · 미국 10사 SEC 실질 FCF 포렌식 표 · 17사 감사/레드팀 산출근거 & 1순위 Kill-Switch",
        "1:1 헬륨 17인 → 독립 네온 팩트체커(4 REJECT 재작업) → 독립 네온 레드팀(-30% 프리모템) → 네온 CIO 무손실 합본 4역할 검증 완료",
    )

    # Section 1: Rules & 4 Collapse Paths
    r = 4
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=max_col)
    ws.cell(r, 1, "1. 고정 평가 규칙 · 독립 감사 결과 및 레드팀 4대 붕괴 경로")
    style_range(ws, 1, max_col, r, fill=FILL_BANNER, font=FONT_SEC, align=AL_LEFT)
    ws.row_dimensions[r].height = 22

    rules = [
        ("기준일 · 환율 · 금리", "2026-12-24 미국/한국 마감 종가 · 12M (2026-12-25 ~ 2027-12-24) · USD/KRW 1,338.01원 · 미 10Y 5.03% · VIX 14.82"),
        ("고정 확률 · 판정 규칙", "기본 Bull 20% / Base 50% / Bear 30% (Bull 상한 30%) | [적극/유지]: EV>=15% & Base R/R>=1.3x | [선별/보유]: EV>=5% & Base R/R>=1.0x"),
        ("독립 팩트체커 적발", "4사 REJECT & REWORK(FTNT·CHKP·QLYS·ICTK) + 7사 CONDITIONAL PASS + 6사 PASS | Yahoo Finance TTM FCF 오류 7건 & 증권사/세미나 오류 7건 교정"),
        ("레드팀 붕괴 경로 ①", "2027-01-01 NSA CNSA 2.0 셀온 + 1M +16 ~ +195% 패닉 랠리 역풍 + 미 10Y 5.03% 대비 빅4 실질 FCF 역캐리(-295 ~ -517bps)"),
        ("레드팀 붕괴 경로 ②", "Anthropic(27E ARR $200B 중 보안 절반) & MSFT($30B+ ARR) · Google+Wiz($32B)의 AI 네이티브 보안 침식 (좌석 축소 · 사전 취약점 패치)"),
        ("레드팀 붕괴 경로 ③", "CRWD-ZS($43.9B) DOJ 반독점 심사, PANW GAAP GM -637bp · $3B AI CapEx, NET $2.3B CapEx 순차입 전환 · $4.44B CB, S 감사위원장 사임"),
        ("레드팀 붕괴 경로 ④", "한국 보안주 미국 대비 1/20 ~ 1/160 체급·내수 90%에 미국급 버블 멀티플 + LG CNS LGES 15공장 VDI 민관합동조사단 귀책 리스크"),
    ]
    for k, v in rules:
        r += 1
        ws.row_dimensions[r].height = 25
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        ws.cell(r, 1, k)
        style_range(ws, 1, 2, r, fill=FILL_ALT, font=FONT_DATA_BOLD, border=BORDER_DATA, align=AL_LEFT)
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=max_col)
        ws.cell(r, 3, v)
        style_range(ws, 3, max_col, r, fill=FILL_WHITE, font=FONT_DATA, border=BORDER_DATA, align=AL_LEFT)

    # Section 2: US 10 SEC Strict FCF vs SBC-Adjusted Real FCF Forensic Table (with live formulas!)
    r += 2
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=max_col)
    ws.cell(r, 1, "2. 미국 핵심 10사 SEC EDGAR 엄격 FCF · SBC 차감 실질 FCF & 국채 5.03% 스프레드 포렌식 표 ($M)")
    style_range(ws, 1, max_col, r, fill=FILL_BANNER, font=FONT_SEC, align=AL_LEFT)
    ws.row_dimensions[r].height = 22

    r += 1
    hdrs_fc = ["티커", "시총($B)", "YF FCF($M)", "SEC 엄격FCF($M)", "TTM SBC($M)", "실질FCF($M)", "실질FCF Yield", "vs 미 10Y 스프레드"]
    for c, h in enumerate(hdrs_fc, 1):
        cell = ws.cell(r, c, h)
        cell.fill = FILL_HEADER; cell.font = FONT_HDR; cell.border = BORDER_HEADER; cell.alignment = AL_CENTER
    ws.row_dimensions[r].height = 24

    for idx, x in enumerate(fc_audit["us_10_forensic"]):
        r += 1
        ws.row_dimensions[r].height = 22
        fill = FILL_WHITE if idx % 2 == 0 else FILL_ALT
        ws.cell(r, 1, x["ticker"]).alignment = AL_CENTER
        ws.cell(r, 2, x["mc_b"]).number_format = "$#,##0.00"
        ws.cell(r, 3, x["yf_fcf_m"]).number_format = "$#,##0.0"
        ws.cell(r, 4, x["sec_strict_fcf_m"]).number_format = "$#,##0.0"
        ws.cell(r, 5, x["sec_sbc_ttm_m"]).number_format = "$#,##0.0"
        ws.cell(r, 6, f"=D{r}-E{r}").number_format = "+$#,##0.0;-$#,##0.0;$0.0"
        ws.cell(r, 7, f"=F{r}/(B{r}*1000)").number_format = FMT_PCT2
        ws.cell(r, 8, f"=G{r}-보안_핵심시뮬레이터!$J$5").number_format = FMT_PCT2
        for c in range(1, 9):
            cell = ws.cell(r, c)
            cell.fill = fill; cell.font = FONT_DATA_BOLD if c in (1, 6, 7) else FONT_DATA; cell.border = BORDER_DATA
            if c >= 2: cell.alignment = AL_RIGHT
        if x["sec_real_fcf_m"] < 0:
            ws.cell(r, 6).fill = FILL_RED; ws.cell(r, 6).font = FONT_RED
            ws.cell(r, 7).fill = FILL_RED; ws.cell(r, 7).font = FONT_RED
        elif x["real_fcf_yield_mc_pct"] >= 2.0:
            ws.cell(r, 7).fill = FILL_GREEN; ws.cell(r, 7).font = FONT_GREEN

    # Section 3: All 17 Companies Valuation Formula, Audit Verdict, Red-Team Bear Basis, Kill-Switch
    r += 2
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=max_col)
    ws.cell(r, 1, "3. 핵심 17개 종목별 밸류에이션 공식 · 독립 감사 판정 · 레드팀 Bear 바닥 근거 · 1순위 Kill-Switch")
    style_range(ws, 1, max_col, r, fill=FILL_BANNER, font=FONT_SEC, align=AL_LEFT)
    ws.row_dimensions[r].height = 22

    r += 1
    hdrs3 = ["순위", "종목명 (티커)", "팩트체크 판정", "밸류에이션 공식", "레드팀 통합 Bear 바닥 근거", "1순위 Kill-Switch (즉각 대응 임계선)"]
    ws.cell(r, 1, hdrs3[0]); ws.cell(r, 2, hdrs3[1]); ws.cell(r, 3, hdrs3[2]); ws.cell(r, 4, hdrs3[3])
    ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6); ws.cell(r, 5, hdrs3[4])
    ws.merge_cells(start_row=r, start_column=7, end_row=r, end_column=8); ws.cell(r, 7, hdrs3[5])
    style_range(ws, 1, max_col, r, fill=FILL_HEADER, font=FONT_HDR, border=BORDER_HEADER, align=AL_CENTER)
    ws.row_dimensions[r].height = 24

    for idx, x in enumerate(model):
        r += 1
        ws.row_dimensions[r].height = 40
        fill = FILL_WHITE if idx % 2 == 0 else FILL_ALT
        ws.cell(r, 1, x["rank_all"]).alignment = AL_CENTER
        ws.cell(r, 2, f"{x['name']} ({x['ticker']})").alignment = AL_LEFT
        ws.cell(r, 3, x["audit_verdict"]).alignment = AL_CENTER
        ws.cell(r, 4, x["formula"]).alignment = AL_LEFT
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
        ws.cell(r, 5, x["rt_basis"]).alignment = AL_LEFT
        ws.merge_cells(start_row=r, start_column=7, end_row=r, end_column=8)
        ws.cell(r, 7, x["kill_switch_1"]).alignment = AL_LEFT
        style_range(ws, 1, max_col, r, fill=fill, font=FONT_DATA, border=BORDER_DATA)
        ws.cell(r, 1).font = FONT_DATA_BOLD
        ws.cell(r, 2).font = FONT_DATA_BOLD
        ws.cell(r, 3).font = FONT_RED if "REJECT" in x["audit_verdict"] else (FONT_YELLOW if "COND" in x["audit_verdict"] else FONT_GREEN)
        if "REJECT" in x["audit_verdict"]: ws.cell(r, 3).fill = FILL_RED
        elif "COND" in x["audit_verdict"]: ws.cell(r, 3).fill = FILL_YELLOW
        else: ws.cell(r, 3).fill = FILL_GREEN

    widths = [9, 20, 19, 34, 22, 22, 22, 24]
    for col, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "C14"


def build_sheet4_prob(wb):
    ws = wb.create_sheet("확률엔진_내재확률_기저율")
    ws.views.sheetView[0].showGridLines = True
    max_col = 16
    S1 = "보안_핵심시뮬레이터"

    add_banner(
        ws, max_col,
        "[엔진 ①] 시장 내재확률 역산 (Implied Probability) & 5대 객관 기저율 사전확률 (Base-Rate Prior)",
        "Sheet 1(보안_핵심시뮬레이터) 현재가·목표가 실시간 연동 | 파란 칸(I·K열 사전확률) 수정 시 확률 엣지(Edge)·Prior EV·순위 즉시 재계산 | Max Bear% < 0%는 Bear 0%여도 손실 과열 구간",
    )

    ws.row_dimensions[3].height = 8
    ws.merge_cells("A4:P4")
    ws.cell(4, 1, "[공식 안내]  구간내재위치 = (P0-Bear)/(Bull-Bear)  |  허용최대Bear(EV=0) = (Bull%*Bull + (1-Bull%)*Base - P0)/(Base-Bear)  |  요구최소Bull(EV=0) = (P0 - (1-Bear%)*Base - Bear%*Bear)/(Bull-Base)  |  확률엣지 = 허용최대Bear - 사전Bear")
    style_range(ws, 1, max_col, 4, fill=FILL_SUB, font=FONT_HDR, border=BORDER_HEADER, align=AL_LEFT)
    ws.row_dimensions[4].height = 32
    ws.row_dimensions[5].height = 6

    headers = [
        "확률\n순위", "기준선\n순위", "종목명", "티커", "현재가\n(연동)",
        "구간내재위치\n(Bull-Bear)", "허용최대Bear\n(EV=0 기준)", "요구최소Bull\n(EV=0 기준)",
        "사전 Bull%\n(입력)", "사전 Base%\n(자동)", "사전 Bear%\n(입력)",
        "확률 엣지\n(Max-Prior)", "기준선 EV\n(20/50/30)", "기저율 EV\n(Prior TSR)", "EV 차이\n(Prior-기준)",
        "5대 객관 기저율 스코어카드 핵심 근거 (재무·실행·급등·이벤트·빅테크)",
    ]
    for c, h in enumerate(headers, 1):
        cell = ws.cell(6, c, h)
        cell.fill = FILL_HEADER; cell.font = FONT_HDR; cell.border = BORDER_HEADER; cell.alignment = AL_CENTER
    ws.row_dimensions[6].height = 30

    start_r = 7
    end_r = start_r + len(model) - 1
    for i, m in enumerate(model):
        r = start_r + i
        s1_r = 8 + i
        ps = prob_by_id[m["id"]]
        pe = ps["prob_engine"]
        ws.row_dimensions[r].height = 28
        fill = FILL_WHITE if i % 2 == 0 else FILL_ALT
        px_fmt = FMT_USD if m["ccy"] == "USD" else FMT_KRW

        ws.cell(r, 1, f"=RANK(N{r},$N${start_r}:$N${end_r})").alignment = AL_CENTER
        ws.cell(r, 2, f"={S1}!A{s1_r}").alignment = AL_CENTER
        ws.cell(r, 3, f"={S1}!C{s1_r}").alignment = AL_LEFT
        ws.cell(r, 4, f"={S1}!D{s1_r}").alignment = AL_CENTER
        ws.cell(r, 5, f"={S1}!H{s1_r}").number_format = px_fmt

        ws.cell(r, 6, f"=({S1}!H{s1_r}-{S1}!L{s1_r})/({S1}!J{s1_r}-{S1}!L{s1_r})").number_format = "0.0%"
        ws.cell(r, 7, f"=({S1}!$D$5*{S1}!J{s1_r}+(1-{S1}!$D$5)*{S1}!K{s1_r}-{S1}!H{s1_r})/({S1}!K{s1_r}-{S1}!L{s1_r})").number_format = FMT_PCT1
        ws.cell(r, 8, f"=({S1}!H{s1_r}-(1-{S1}!$F$5)*{S1}!K{s1_r}-{S1}!$F$5*{S1}!L{s1_r})/({S1}!J{s1_r}-{S1}!K{s1_r})").number_format = FMT_PCT1

        c_pb = ws.cell(r, 9, pe["prior_bull_pct"] / 100.0)
        c_pm = ws.cell(r, 10, f"=1-I{r}-K{r}")
        c_pd = ws.cell(r, 11, pe["prior_bear_pct"] / 100.0)
        c_pb.number_format = FMT_PCT_PLAIN; c_pm.number_format = FMT_PCT_PLAIN; c_pd.number_format = FMT_PCT_PLAIN

        ws.cell(r, 12, f"=G{r}-K{r}").number_format = FMT_PCT1
        ws.cell(r, 13, f"={S1}!S{s1_r}").number_format = FMT_PCT2
        ws.cell(r, 14, f"=I{r}*{S1}!M{s1_r}+J{r}*{S1}!N{s1_r}+K{r}*{S1}!O{s1_r}+{S1}!I{s1_r}").number_format = FMT_PCT2
        ws.cell(r, 15, f"=N{r}-M{r}").number_format = FMT_PCT2

        ff = pe["factors"]
        top_r = sorted(ff.values(), key=lambda x: -(abs(x["d_bear"]) + abs(x["d_bull"])))[:2]
        why = " · ".join(x["reason"] for x in top_r if (x["d_bear"] != 0 or x["d_bull"] != 0))
        ws.cell(r, 16, why).alignment = AL_LEFT

        for c in range(1, max_col + 1):
            cell = ws.cell(r, c)
            cell.fill = FILL_INPUT if c in (9, 11) else fill
            cell.font = FONT_INPUT if c in (9, 11) else (FONT_DATA_BOLD if c in (1, 3, 12, 14) else FONT_DATA)
            cell.border = BORDER_DATA
            if c in (5, 6, 7, 8, 12, 13, 14, 15):
                cell.alignment = AL_RIGHT
            elif c in (9, 10, 11):
                cell.alignment = AL_CENTER

    # Conditional formatting on Edge (L) and Prior EV (N)
    ws.conditional_formatting.add(f"L{start_r}:L{end_r}", CellIsRule(operator="greaterThanOrEqual", formula=["0"], fill=FILL_GREEN, font=FONT_GREEN))
    ws.conditional_formatting.add(f"L{start_r}:L{end_r}", CellIsRule(operator="lessThan", formula=["-0.25"], fill=FILL_RED, font=FONT_RED))
    ws.conditional_formatting.add(f"N{start_r}:N{end_r}", CellIsRule(operator="greaterThanOrEqual", formula=["0.05"], fill=FILL_GREEN, font=FONT_GREEN))
    ws.conditional_formatting.add(f"N{start_r}:N{end_r}", CellIsRule(operator="lessThan", formula=["-0.20"], fill=FILL_RED, font=FONT_RED))

    # Bar Chart comparing Anchor EV vs Prior EV
    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.title = "기준선 EV (20/50/30) vs 객관 기저율 사전확률 EV (Prior TSR)"
    chart.y_axis.title = "기대수익률 (TSR EV)"
    chart.y_axis.number_format = "0%"
    data_ref = Reference(ws, min_col=13, max_col=14, min_row=6, max_row=end_r)
    cats_ref = Reference(ws, min_col=3, min_row=start_r, max_row=end_r)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    chart.width = 28
    chart.height = 12
    ws.add_chart(chart, f"A{end_r + 2}")

    widths = [7, 7, 16, 10, 12, 12, 13, 13, 10, 10, 10, 12, 12, 13, 12, 52]
    for col, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "E7"


def build_sheet5_bayes(wb):
    ws = wb.create_sheet("베이지안_업데이터")
    ws.views.sheetView[0].showGridLines = True
    max_col = 16
    S1 = "보안_핵심시뮬레이터"
    S4 = "확률엔진_내재확률_기저율"

    add_banner(
        ws, max_col,
        "[엔진 ②] 3시나리오 베이즈 정리 실시간 업데이터 (Prior × 우도비 LR → Posterior 확률 · EV · 단계적 행동)",
        "파란 드롭다운 칸(E·F·G열)을 '대기' → '발생'으로 변경하면 사후 Bull/Base/Bear · 사후 EV(현가/P1.0) · 행동 판정이 즉시 재계산됨 (복수 신호 동시 연쇄 반영 가능)",
    )

    ws.row_dimensions[3].height = 8
    ws.merge_cells("A4:P4")
    ws.cell(4, 1, "[베이즈 공식]  P(시나리오_i | 신호) = [Prior_i × L_i] ÷ [Prior_Bull×L_Bull + Prior_Base×L_Base + Prior_Bear×L_Bear]  |  단계 판정: 사후 Bear>=75% [전량청산] / >=50% [비중50%축소] / 현가EV>=+5% [현가분할진입] / P1.0 EV>=+10% [P1.0대기]")
    style_range(ws, 1, max_col, 4, fill=FILL_SUB, font=FONT_HDR, border=BORDER_HEADER, align=AL_LEFT)
    ws.row_dimensions[4].height = 32
    ws.row_dimensions[5].height = 6

    headers = [
        "확률\n순위", "종목명", "티커", "사전확률\nBear%",
        "① 호재신호\n(대기/발생)", "② 1차경계\n(대기/발생)", "③ Kill-Switch\n(대기/발생)",
        "사후\nBull%", "사후\nBase%", "사후\nBear%", "ΔBear\n(%p)",
        "사후 EV\n(현재가)", "사후 EV\n(P1.0 진입)", "베이지안\n실시간 판정",
        "① 호재 신호 (Bear 급감 트리거)", "② 1차 경계 / ③ Kill-Switch (축소 · 청산 트리거)",
    ]
    for c, h in enumerate(headers, 1):
        cell = ws.cell(6, c, h)
        cell.fill = FILL_HEADER; cell.font = FONT_HDR; cell.border = BORDER_HEADER; cell.alignment = AL_CENTER
    ws.row_dimensions[6].height = 30

    dv = DataValidation(type="list", formula1='"대기,발생"', allow_blank=False)
    ws.add_data_validation(dv)

    start_r = 7
    end_r = start_r + len(model) - 1
    for i, m in enumerate(model):
        r = start_r + i
        s1_r = 8 + i
        s4_r = 7 + i
        ps = prob_by_id[m["id"]]
        sigs = ps["bayesian_signals"]
        s_pos, s_warn, s_ks = sigs[0], sigs[1], sigs[2]
        ws.row_dimensions[r].height = 48
        fill = FILL_WHITE if i % 2 == 0 else FILL_ALT

        ws.cell(r, 1, f"={S4}!A{s4_r}").alignment = AL_CENTER
        ws.cell(r, 2, f"={S1}!C{s1_r}").alignment = AL_LEFT
        ws.cell(r, 3, f"={S1}!D{s1_r}").alignment = AL_CENTER
        ws.cell(r, 4, f"={S4}!K{s4_r}").number_format = FMT_PCT_PLAIN

        for col in (5, 6, 7):
            c_in = ws.cell(r, col, "대기")
            c_in.fill = FILL_INPUT; c_in.font = FONT_INPUT; c_in.border = BORDER_DATA; c_in.alignment = AL_CENTER
            dv.add(c_in)

        # Combined likelihood terms inline (zero hidden helper cols needed!)
        lb = f'(IF(E{r}="발생",{s_pos["L_bull"]},1)*IF(F{r}="발생",{s_warn["L_bull"]},1)*IF(G{r}="발생",{s_ks["L_bull"]},1))'
        lm = f'(IF(E{r}="발생",{s_pos["L_base"]},1)*IF(F{r}="발생",{s_warn["L_base"]},1)*IF(G{r}="발생",{s_ks["L_base"]},1))'
        ld = f'(IF(E{r}="발생",{s_pos["L_bear"]},1)*IF(F{r}="발생",{s_warn["L_bear"]},1)*IF(G{r}="발생",{s_ks["L_bear"]},1))'
        den = f"({S4}!I{s4_r}*{lb}+{S4}!J{s4_r}*{lm}+{S4}!K{s4_r}*{ld})"

        ws.cell(r, 8, f"=({S4}!I{s4_r}*{lb})/{den}").number_format = FMT_PCT_PLAIN
        ws.cell(r, 9, f"=({S4}!J{s4_r}*{lm})/{den}").number_format = FMT_PCT_PLAIN
        ws.cell(r, 10, f"=({S4}!K{s4_r}*{ld})/{den}").number_format = FMT_PCT_PLAIN
        ws.cell(r, 11, f"=J{r}*0+K{r}-D{r}").number_format = FMT_PCT1  # clean =K-D
        ws.cell(r, 11, f"=K{r}-D{r}").number_format = FMT_PCT1

        # Posterior TSR EV at P0 and at P(1.0)
        ws.cell(r, 12, f"=H{r}*{S1}!M{s1_r}+I{r}*{S1}!N{s1_r}+J{r}*{S1}!O{s1_r}+{S1}!I{s1_r}").number_format = FMT_PCT2
        # Wait: J is Base%, K is Bear%! Let's double check exact column letters:
        # Col 8=H (Post Bull), Col 9=I (Post Base), Col 10=J (Post Bear)!!
        # OH! GOOD CATCH! Let's fix column indices cleanly!
        ws.cell(r, 11, f"=J{r}-D{r}").number_format = FMT_PCT1
        ws.cell(r, 12, f"=H{r}*{S1}!M{s1_r}+I{r}*{S1}!N{s1_r}+J{r}*{S1}!O{s1_r}+{S1}!I{s1_r}").number_format = FMT_PCT2
        ws.cell(
            r, 13,
            f"=H{r}*({S1}!J{s1_r}-{S1}!U{s1_r})/{S1}!U{s1_r}+I{r}*({S1}!K{s1_r}-{S1}!U{s1_r})/{S1}!U{s1_r}+J{r}*({S1}!L{s1_r}-{S1}!U{s1_r})/{S1}!U{s1_r}+{S1}!I{s1_r}"
        ).number_format = FMT_PCT2

        ws.cell(
            r, 14,
            f'=IF(J{r}>=0.75,"[전량청산/회피]",IF(J{r}>=0.50,"[비중50%축소]",IF(L{r}>=0.05,"[현가분할진입]",IF(M{r}>=0.10,"[P1.0조정대기]","[관망/보류]"))))'
        ).alignment = AL_CENTER

        ws.cell(r, 15, f"[{s_pos['timing']}] {s_pos['signal']} (L={s_pos['L_bull']}/{s_pos['L_base']}/{s_pos['L_bear']})").alignment = AL_LEFT
        ws.cell(r, 16, f"[경계] {s_warn['signal']}  |  [KS] {s_ks['signal']}").alignment = AL_LEFT

        for c in range(1, max_col + 1):
            if c in (5, 6, 7):
                continue
            cell = ws.cell(r, c)
            cell.fill = fill
            cell.font = FONT_DATA_BOLD if c in (1, 2, 10, 12, 13, 14) else FONT_DATA
            cell.border = BORDER_DATA
            if c in (4, 8, 9, 10, 11, 12, 13):
                cell.alignment = AL_RIGHT

    ws.conditional_formatting.add(f"L{start_r}:M{end_r}", CellIsRule(operator="greaterThanOrEqual", formula=["0.05"], fill=FILL_GREEN, font=FONT_GREEN))
    ws.conditional_formatting.add(f"L{start_r}:M{end_r}", CellIsRule(operator="lessThan", formula=["0"], fill=FILL_RED, font=FONT_RED))
    ws.conditional_formatting.add(f"J{start_r}:J{end_r}", CellIsRule(operator="greaterThanOrEqual", formula=["0.5"], fill=FILL_RED, font=FONT_RED))
    ws.conditional_formatting.add(f"J{start_r}:J{end_r}", CellIsRule(operator="lessThanOrEqual", formula=["0.20"], fill=FILL_GREEN, font=FONT_GREEN))

    # Worked Demo Preset Table below (Live formula simulation of LG CNS & FTNT & KICA!)
    dr = end_r + 2
    ws.merge_cells(start_row=dr, start_column=1, end_row=dr, end_column=max_col)
    ws.cell(dr, 1, "[베이지안 작동 시연 예시 — 상단 표의 '대기'를 '발생'으로 바꾸면 아래와 동일하게 실시간 반응함 (Type A vs Type B 검증)]")
    style_range(ws, 1, max_col, dr, fill=FILL_BANNER, font=FONT_SEC, align=AL_LEFT)
    ws.row_dimensions[dr].height = 22

    dr += 1
    demo_hdrs = ["예시 종목", "시나리오 가정", "사전확률(B/M/D)", "우도비(L)", "사후확률(B/M/D)", "ΔBear", "사후 EV(현가)", "사후 EV(P1.0)", "유형 & 실전 의미"]
    col_spans = [(1, 2), (3, 5), (6, 6), (7, 7), (8, 9), (10, 10), (11, 11), (12, 12), (13, 16)]
    for (c1, c2), h in zip(col_spans, demo_hdrs):
        if c2 > c1:
            ws.merge_cells(start_row=dr, start_column=c1, end_row=dr, end_column=c2)
        ws.cell(dr, c1, h)
    style_range(ws, 1, max_col, dr, fill=FILL_HEADER, font=FONT_HDR, border=BORDER_HEADER, align=AL_CENTER)
    ws.row_dimensions[dr].height = 24

    demos = [
        ("LG씨엔에스", "① 민관합동조사단 VDI 관리 과실 면책 공시", "18/43/39%", "1.9 / 1.15 / 0.35", "35.1/50.8/14.0%", "-25.0%p", "+11.3%", "+38.3%", "Type A: 가격 조정 전이라도 공시 직후 현가 분할 진입 가능!"),
        ("LG씨엔에스", "② 조사단 '접근통제 미흡' 1차 경계 권고", "18/43/39%", "0.45 / 0.85 / 1.9", "6.8/30.8/62.4%", "+23.4%p", "-21.9%", "-3.1%", "Kill-Switch 전이라도 P(1.0) 보유 EV 음전 → 즉시 비중 50% 축소"),
        ("Fortinet", "① Q4 서프라이즈 + FY27 빌링 +12%+ 최고 호재", "20/55/25%", "1.9 / 1.10 / 0.35", "35.4/56.4/8.2%", "-16.8%p", "-6.5%", "+38.7%", "Type B: 최고 호재에도 현가 EV 마이너스 → 무조건 $136.3 조정 필수!"),
        ("한국정보인증", "① 신탁 자사주 122.5만주 추가 소각 + 4Q OPM 24%+", "18/49/33%", "1.8 / 1.15 / 0.40", "31.8/55.3/12.9%", "-20.1%p", "+15.8%", "+49.2%", "Type A: 소각 공시 확인 즉시 현가에서도 적극 진입 구간 돌입!"),
    ]
    for idx, dm in enumerate(demos):
        dr += 1
        ws.row_dimensions[dr].height = 24
        fill = FILL_WHITE if idx % 2 == 0 else FILL_ALT
        for (c1, c2), val in zip(col_spans, dm):
            if c2 > c1:
                ws.merge_cells(start_row=dr, start_column=c1, end_row=dr, end_column=c2)
            ws.cell(dr, c1, val)
        style_range(ws, 1, max_col, dr, fill=fill, font=FONT_DATA, border=BORDER_DATA, align=AL_CENTER)
        ws.cell(dr, 1).font = FONT_DATA_BOLD
        ws.cell(dr, 3).alignment = AL_LEFT
        ws.cell(dr, 13).alignment = AL_LEFT

    widths = [7, 15, 9, 10, 11, 11, 11, 9, 9, 9, 9, 11, 11, 15, 44, 54]
    for col, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "E7"


def build_sheet6_kelly(wb):
    ws = wb.create_sheet("켈리비중_상관관계")
    ws.views.sheetView[0].showGridLines = True
    max_col = 18
    S1 = "보안_핵심시뮬레이터"
    S4 = "확률엔진_내재확률_기저율"

    add_banner(
        ws, max_col,
        "[엔진 ③] 정밀 켈리 베팅 비중 (1/4 Kelly + 2.5% 손실캡) & 보유 포트폴리오 2개년 실측 상관관계 (N_eff)",
        "실측 구간: 2024-12-20 ~ 2026-12-25 (105주 금요일 종가) vs 사용자 실제 보유 7종목(반도체 4종 60% + 지주사 3종 40%) | 파란 리스크 예산(D5:H5) 수정 시 전 종목 권장 비중·투자금 자동 재계산",
    )

    ws.row_dimensions[3].height = 8
    ws.merge_cells("A4:C4")
    ws.cell(4, 1, "[리스크 예산 & 켈리 컨트롤 — D5:H5 수정 시 연동]")
    style_range(ws, 1, 3, 4, fill=FILL_SUB, font=FONT_HDR, border=BORDER_HEADER, align=AL_CENTER)
    for col, lbl in [(4, "총 계좌금액(만원)"), (5, "켈리 배율"), (6, "종목당 손실캡"), (7, "단일종목 상한"), (8, "보안섹터 총상한")]:
        ws.cell(4, col, lbl)
        style_range(ws, col, col, 4, fill=FILL_HEADER, font=FONT_HDR, border=BORDER_HEADER, align=AL_CENTER)
    ws.merge_cells("I4:R4")
    ws.cell(4, 9, "[상관 페널티 규칙]  보유계좌 상관계수 r<0 (음의상관·헤지): 1.00x  |  0<=r<=0.20: 0.90x  |  0.20<r<=0.30: 0.80x  |  r>0.30: 0.65x  →  최종비중 = MIN(단일상한, MIN(1/4켈리, 손실캡/|r_Bear|) × 상관페널티)")
    style_range(ws, 9, max_col, 4, fill=FILL_SUB, font=FONT_HDR, border=BORDER_HEADER, align=AL_LEFT)
    ws.row_dimensions[4].height = 32

    ws.merge_cells("A5:C5")
    ws.cell(5, 1, "기본값: 1억 원 · 1/4 켈리 · Bear -2.5% 손실제한")
    style_range(ws, 1, 3, 5, fill=FILL_TOTAL, font=FONT_DATA_BOLD, border=BORDER_DATA, align=AL_CENTER)
    ctrl_vals = [(4, 10000, FMT_MAN), (5, 0.25, "0.00"), (6, 0.025, "0.0%"), (7, 0.10, "0.0%"), (8, 0.18, "0.0%")]
    for col, val, fmt in ctrl_vals:
        c = ws.cell(5, col, val)
        c.fill = FILL_INPUT; c.font = FONT_INPUT; c.border = BORDER_DATA; c.alignment = AL_CENTER; c.number_format = fmt
    ws.merge_cells("I5:R5")
    ws.cell(5, 9, "현재가(12/24)는 17사 전원 Prior EV < 0% → 켈리 0.0%(현금 대기). 아래 K~R열은 1Q27 조정으로 P(1.0)·P(1.5) 도달 시 즉시 실행할 예약 비중(%) 및 투자금액(만원)임.")
    style_range(ws, 9, max_col, 5, fill=FILL_ALT, font=FONT_NOTE, border=BORDER_DATA, align=AL_LEFT)
    ws.row_dimensions[5].height = 24
    ws.row_dimensions[6].height = 8

    headers = [
        "확률\n순위", "종목명", "티커", "1Y\n변동성",
        "보유계좌상관\n(로컬)", "보유계좌상관\n(원화환산)", "SOX\n상관", "상관\n계수",
        "현가\n1/4켈리", "현가\n권장비중",
        "P(1.0)\n진입가", "P(1.0)\n잔여Bear", "P(1.0)\nPrior EV", "P(1.0)\n1/4켈리", "P(1.0)\n손실캡",
        "P(1.0)\n최종비중", "P(1.0)\n투자금(만)", "P(1.5)\n최종비중",
    ]
    for c, h in enumerate(headers, 1):
        cell = ws.cell(7, c, h)
        cell.fill = FILL_HEADER; cell.font = FONT_HDR; cell.border = BORDER_HEADER; cell.alignment = AL_CENTER
    ws.row_dimensions[7].height = 30

    start_r = 8
    end_r = start_r + len(model) - 1
    for i, m in enumerate(model):
        r = start_r + i
        s1_r = 8 + i
        s4_r = 7 + i
        ps = prob_by_id[m["id"]]
        ec = ps["empirical_corr"]
        ws.row_dimensions[r].height = 26
        fill = FILL_WHITE if i % 2 == 0 else FILL_ALT
        px_fmt = FMT_USD if m["ccy"] == "USD" else FMT_KRW

        ws.cell(r, 1, f"={S4}!A{s4_r}").alignment = AL_CENTER
        ws.cell(r, 2, f"={S1}!C{s1_r}").alignment = AL_LEFT
        ws.cell(r, 3, f"={S1}!D{s1_r}").alignment = AL_CENTER
        ws.cell(r, 4, (ec["ann_vol_daily_pct"] or 0) / 100.0).number_format = "0.0%"
        ws.cell(r, 5, ec["corr_user_port"]).number_format = "+0.00;-0.00;0.00"
        ws.cell(r, 6, ec["corr_user_port_krw"]).number_format = "+0.00;-0.00;0.00"
        ws.cell(r, 7, ec["corr_sox"]).number_format = "+0.00;-0.00;0.00"
        ws.cell(r, 8, f"=IF(E{r}<0,1,IF(E{r}<=0.2,0.9,IF(E{r}<=0.3,0.8,0.65)))").number_format = '0.00"x"'

        # Current Price (P0) 1/4 Kelly (approx EV / E[r^2]) and Final Weight
        er2_p0 = f"({S4}!I{s4_r}*({S1}!M{s1_r}+{S1}!I{s1_r})^2+{S4}!J{s4_r}*({S1}!N{s1_r}+{S1}!I{s1_r})^2+{S4}!K{s4_r}*({S1}!O{s1_r}+{S1}!I{s1_r})^2)"
        ws.cell(r, 9, f"=IF({S4}!N{s4_r}<=0,0,MIN(1,{S4}!N{s4_r}/{er2_p0})*$E$5)").number_format = "0.0%"
        ws.cell(r, 10, f"=IF(I{r}<=0,0,MIN($G$5,MIN(I{r},IF({S1}!O{s1_r}<0,$F$5/ABS({S1}!O{s1_r}),$G$5))*H{r}))").number_format = "0.0%"

        # P(1.0) Entry Price, Remaining Bear%, Prior TSR EV, 1/4 Kelly, Max-Loss Cap, Final Weight, KRW Amount
        ws.cell(r, 11, f"={S1}!U{s1_r}").number_format = px_fmt
        ws.cell(r, 12, f"=({S1}!L{s1_r}-K{r})/K{r}").number_format = FMT_PCT1
        rb10 = f"(({S1}!J{s1_r}-K{r})/K{r}+{S1}!I{s1_r})"
        rm10 = f"(({S1}!K{s1_r}-K{r})/K{r}+{S1}!I{s1_r})"
        rd10 = f"(L{r}+{S1}!I{s1_r})"
        ws.cell(r, 13, f"={S4}!I{s4_r}*{rb10}+{S4}!J{s4_r}*{rm10}+{S4}!K{s4_r}*{rd10}").number_format = FMT_PCT1
        er2_p10 = f"({S4}!I{s4_r}*{rb10}^2+{S4}!J{s4_r}*{rm10}^2+{S4}!K{s4_r}*{rd10}^2)"
        ws.cell(r, 14, f"=IF(M{r}<=0,0,MIN(1,M{r}/{er2_p10})*$E$5)").number_format = "0.0%"
        ws.cell(r, 15, f"=IF(L{r}<0,$F$5/ABS(L{r}),$G$5)").number_format = "0.0%"
        ws.cell(r, 16, f"=IF(N{r}<=0,0,MIN($G$5,MIN(N{r},O{r})*H{r}))").number_format = "0.0%"
        ws.cell(r, 17, f"=ROUND($D$5*P{r},0)").number_format = FMT_MAN

        # P(1.5) Final Weight (P15 = (Base + 1.5*Bear)/2.5)
        p15_expr = f"(({S1}!K{s1_r}+1.5*{S1}!L{s1_r})/2.5)"
        rb15 = f"(({S1}!J{s1_r}-{p15_expr})/{p15_expr}+{S1}!I{s1_r})"
        rm15 = f"(({S1}!K{s1_r}-{p15_expr})/{p15_expr}+{S1}!I{s1_r})"
        rd15_raw = f"(({S1}!L{s1_r}-{p15_expr})/{p15_expr})"
        rd15 = f"({rd15_raw}+{S1}!I{s1_r})"
        ev15 = f"({S4}!I{s4_r}*{rb15}+{S4}!J{s4_r}*{rm15}+{S4}!K{s4_r}*{rd15})"
        er2_15 = f"({S4}!I{s4_r}*{rb15}^2+{S4}!J{s4_r}*{rm15}^2+{S4}!K{s4_r}*{rd15}^2)"
        ws.cell(r, 18, f"=IF({ev15}<=0,0,MIN($G$5,MIN(MIN(1,{ev15}/{er2_15})*$E$5,$F$5/ABS({rd15_raw}))*H{r}))").number_format = "0.0%"

        for c in range(1, max_col + 1):
            cell = ws.cell(r, c)
            cell.fill = fill
            cell.font = FONT_DATA_BOLD if c in (1, 2, 10, 16, 17, 18) else FONT_DATA
            cell.border = BORDER_DATA
            if c >= 4:
                cell.alignment = AL_RIGHT

    ws.conditional_formatting.add(f"E{start_r}:F{end_r}", CellIsRule(operator="lessThan", formula=["0"], fill=FILL_GREEN, font=FONT_GREEN))
    ws.conditional_formatting.add(f"E{start_r}:F{end_r}", CellIsRule(operator="greaterThanOrEqual", formula=["0.25"], fill=FILL_YELLOW, font=FONT_YELLOW))
    ws.conditional_formatting.add(f"P{start_r}:P{end_r}", CellIsRule(operator="greaterThanOrEqual", formula=["0.07"], fill=FILL_GREEN, font=FONT_GREEN))
    ws.conditional_formatting.add(f"P{start_r}:P{end_r}", CellIsRule(operator="equal", formula=["0"], fill=FILL_RED, font=FONT_RED))

    # Section 2: 10x10 Pairwise Correlation Matrix Heatmap
    mr = end_r + 2
    ws.merge_cells(start_row=mr, start_column=1, end_row=mr, end_column=11)
    ws.cell(mr, 1, "2. 핵심 10사 실측 주간 수익률 상관계수 히트맵 (2024-12 ~ 2026-12 · 105주 | >=0.65 중복 경고 · <=0.10 분산 우수)")
    style_range(ws, 1, 11, mr, fill=FILL_BANNER, font=FONT_SEC, align=AL_LEFT)
    ws.row_dimensions[mr].height = 24

    top10 = [("CHKP", "CHKP"), ("QLYS", "QLYS"), ("FTNT", "FTNT"), ("CRWD", "CRWD"), ("NET", "NET"),
             ("RBRK", "RBRK"), ("PANW", "PANW"), ("053300", "한정인"), ("064400", "LGCNS"), ("018260", "삼성SDS")]
    mr += 1
    ws.cell(mr, 1, "종목")
    for idx, (_, lbl) in enumerate(top10, 2):
        ws.cell(mr, idx, lbl)
    style_range(ws, 1, 11, mr, fill=FILL_HEADER, font=FONT_HDR, border=BORDER_HEADER, align=AL_CENTER)
    ws.row_dimensions[mr].height = 24

    cmat = corr_raw["matrix"]
    m_start = mr + 1
    for i, (rk, rlbl) in enumerate(top10):
        rr = m_start + i
        ws.row_dimensions[rr].height = 22
        ws.cell(rr, 1, rlbl).fill = FILL_SUB; ws.cell(rr, 1).font = FONT_HDR; ws.cell(rr, 1).border = BORDER_DATA; ws.cell(rr, 1).alignment = AL_CENTER
        for j, (ck, _) in enumerate(top10, 2):
            v = cmat[rk][ck]
            c = ws.cell(rr, j, v)
            c.number_format = "+0.00;-0.00;0.00"
            c.border = BORDER_DATA; c.alignment = AL_CENTER
            if rk == ck:
                c.fill = FILL_TOTAL; c.font = FONT_DATA_BOLD
            elif v >= 0.65:
                c.fill = FILL_RED; c.font = FONT_RED
            elif v <= 0.10:
                c.fill = FILL_GREEN; c.font = FONT_GREEN
            else:
                c.fill = FILL_WHITE; c.font = FONT_DATA

    # Section 3: N_eff Live Formula Table placed cleanly BELOW Heatmap (wide merged name cols!)
    nr = m_start + len(top10) + 1
    ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=11)
    ws.cell(nr, 1, "3. 포트폴리오 조합별 실효 독립 베팅 수 (N_eff = N / [1 + (N-1)×평균상관]) 실시간 수식 검증")
    style_range(ws, 1, 11, nr, fill=FILL_BANNER, font=FONT_SEC, align=AL_LEFT)
    ws.row_dimensions[nr].height = 24

    nr += 1
    ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=4); ws.cell(nr, 1, "포트폴리오 조합 유형")
    ws.cell(nr, 5, "종목수(N)")
    ws.cell(nr, 6, "내부 평균상관")
    ws.cell(nr, 7, "N_eff (실효)")
    ws.cell(nr, 8, "분산 효율")
    ws.merge_cells(start_row=nr, start_column=9, end_row=nr, end_column=11); ws.cell(nr, 9, "CIO 분산 평가")
    style_range(ws, 1, 11, nr, fill=FILL_HEADER, font=FONT_HDR, border=BORDER_HEADER, align=AL_CENTER)
    ws.row_dimensions[nr].height = 24

    neff_rows = [
        ("인기 미국 빅4 몰빵 (PANW + CRWD + FTNT + NET)", 4, prob_bundle["baskets_neff"]["us_all_4_popular"]["avg_pair_corr"], "[위험] 4개 샀으나 실효 1.3개 몰빵"),
        ("미국 가치 3강 집중 (CHKP + QLYS + FTNT)", 3, prob_bundle["baskets_neff"]["us_value_3"]["avg_pair_corr"], "[양호] 보유계좌 헤지 우수"),
        ("미국 바벨 4종 (CHKP + FTNT + NET + RBRK)", 4, prob_bundle["baskets_neff"]["us_barbell_4"]["avg_pair_corr"], "[보통] 미국 보안 내부 동조"),
        ("한국 Top 4 집중 (한정인 + LGCNS + SDS + 지니언스)", 4, prob_bundle["baskets_neff"]["kr_top_4"]["avg_pair_corr"], "[주의] 원화·코스피 리스크 중복"),
        ("최적 교차 4종 (CHKP + FTNT + 한국정보인증 + LG CNS)", 4, prob_bundle["baskets_neff"]["mixed_optimal_4"]["avg_pair_corr"], "[최적] 분산 효율 +88% 극대화"),
        ("최적 바벨 5종 (위 4종 + NET 위성 1종 추가)", 5, prob_bundle["baskets_neff"]["mixed_barbell_5"]["avg_pair_corr"], "[최적] 분산 + AI 성장 업사이드"),
    ]
    for i, (lbl, n_val, avg_r, note) in enumerate(neff_rows):
        rr = nr + 1 + i
        ws.row_dimensions[rr].height = 24
        fill = FILL_GREEN if "[최적]" in note else (FILL_RED if "[위험]" in note else (FILL_WHITE if i % 2 == 0 else FILL_ALT))
        ws.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=4); ws.cell(rr, 1, lbl)
        ws.cell(rr, 5, n_val)
        ws.cell(rr, 6, avg_r).number_format = "+0.000;-0.000;0.000"
        ws.cell(rr, 7, f"=E{rr}/(1+(E{rr}-1)*F{rr})").number_format = '0.00"개"'
        ws.cell(rr, 8, f"=G{rr}/E{rr}").number_format = "0.0%"
        ws.merge_cells(start_row=rr, start_column=9, end_row=rr, end_column=11); ws.cell(rr, 9, note)
        style_range(ws, 1, 11, rr, fill=fill, font=FONT_DATA, border=BORDER_DATA, align=AL_CENTER)
        ws.cell(rr, 1).alignment = AL_LEFT; ws.cell(rr, 1).font = FONT_DATA_BOLD
        ws.cell(rr, 7).font = FONT_DATA_BOLD
        ws.cell(rr, 9).alignment = AL_LEFT; ws.cell(rr, 9).font = FONT_DATA_BOLD

    widths = [8, 15, 9, 12, 11, 11, 10, 9, 10, 10, 12, 10, 10, 10, 10, 10, 11, 10]
    for col, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "D8"


def main():
    wb = openpyxl.Workbook()
    build_sheet1(wb)
    build_sheet2(wb)
    build_sheet3(wb)
    build_sheet4_prob(wb)
    build_sheet5_bayes(wb)
    build_sheet6_kelly(wb)
    build_sheet4(wb)
    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_PATH)
    print(f"Saved Upgraded 7-Sheet Probabilistic Security Excel Simulator: {OUT_PATH} ({OUT_PATH.stat().st_size:,} bytes)")


if __name__ == "__main__":
    main()
