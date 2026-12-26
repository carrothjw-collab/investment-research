#!/usr/bin/env python3
"""
메모리 섹터 13개 핵심 검토 종목(IDM 4 · 소부장/모듈 7 · 보유 ETF 2) 12개월 시나리오(Bull/Base/Bear)
손익비 · EV 실시간 수식 시뮬레이터 엑셀 생성기.
- 기준일: 2026-12-24 마감 종가(FDR/yfinance) + OpenDART 3Q26 1차 공시 검증 반영
- 파란 글씨/연노란 배경 입력칸(현재가, 목표가, 확률, 투자금액, 배당률)을 수정하면 전 시트가 즉시 재계산됨.
"""

from pathlib import Path
import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

OUT_PATH = Path("/Users/jeongwoo/Documents/GitHub/record to text/메모리/메모리_시나리오_손익비_시뮬레이터.xlsx")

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

FMT_KRW = "#,##0"
FMT_USD = "$#,##0.00"
FMT_PCT1 = "+0.0%;-0.0%;0.0%"
FMT_PCT_PLAIN = "0.0%"
FMT_RATIO = '0.00"배"'
FMT_MAN = "#,##0"

CORE_ROWS = [
    {
        "name": "브이엠",
        "code": "089970",
        "group": "전공정 식각 (1위)",
        "price": 35400,
        "amount_man": 0,
        "div": 0.0339,
        "bull": 84000,
        "base": 54500,
        "bear": 24700,
        "currency": "KRW",
        "memo": "27E EPS(3,760) x PER 14.5배 | 무차입·현금 2,232억·BNW 오버행 해소",
    },
    {
        "name": "[보유] 삼성전자",
        "code": "005930",
        "group": "IDM 코어 (2위)",
        "price": 183900,
        "amount_man": 3500,
        "div": 0.0091,
        "bull": 340000,
        "base": 260000,
        "bear": 140000,
        "currency": "KRW",
        "memo": "27E BPS(155k) x PBR 1.68배 | 순현금 197.6조·Modexus 19조 반영",
    },
    {
        "name": "삼성전자우",
        "code": "005935",
        "group": "IDM 우선주 (3위)",
        "price": 157300,
        "amount_man": 0,
        "div": 0.0106,
        "bull": 320000,
        "base": 234000,
        "bear": 112000,
        "currency": "KRW",
        "memo": "보통주 x 괴리(-20/-10/-6%) | 금산법 9.99999999%·우선주 소각 수혜",
    },
    {
        "name": "[보유] SOL AI반도체TOP2+",
        "code": "0167A0",
        "group": "보유 ETF (4위)",
        "price": 12240,
        "amount_man": 2000,
        "div": 0.0050,
        "bull": 22000,
        "base": 16700,
        "bear": 9000,
        "currency": "KRW",
        "memo": "Look-Through(하이닉스+스퀘어 41.5%·삼성 25.5%) | 개별주 중복 주의",
    },
    {
        "name": "[보유] HANARO 핵심공정",
        "code": "476260",
        "group": "보유 ETF (5위)",
        "price": 9035,
        "amount_man": 1500,
        "div": 0.0050,
        "bull": 16500,
        "base": 12200,
        "bear": 6600,
        "currency": "KRW",
        "memo": "Look-Through(국내 핵심 소부장 분산) | Base 1.30배 경계선",
    },
    {
        "name": "[보유] SK하이닉스",
        "code": "000660",
        "group": "IDM 코어 (6위)",
        "price": 1175000,
        "amount_man": 3000,
        "div": 0.0026,
        "bull": 2100000,
        "base": 1600000,
        "bear": 840000,
        "currency": "KRW",
        "memo": "27E BPS(910k) x PBR 1.76배 | HBM1위 vs 비영업 -20조·10B펀드·115만선",
    },
    {
        "name": "피에스케이",
        "code": "319660",
        "group": "전공정 스트립 (7위)",
        "price": 85100,
        "amount_man": 0,
        "div": 0.0080,
        "bull": 172000,
        "base": 114000,
        "bear": 61000,
        "currency": "KRW",
        "memo": "27E EPS(7,350) x PER 15.5배 | 9M OP 1,652억·홀딩스 대비 극심 저평가",
    },
]

WATCH_ROWS = [
    {
        "name": "한양디지텍",
        "code": "078350",
        "group": "메모리 모듈 (8위)",
        "price": 20300,
        "amount_man": 0,
        "div": 0.0000,
        "bull": 36800,
        "base": 25500,
        "bear": 13400,
        "currency": "KRW",
        "memo": "27E EPS(2,125) x PER 12.0배 | 4Q26 OPM 4%+ 복귀 확인 후 조건부",
    },
    {
        "name": "마이크론 (MU, USD)",
        "code": "MU",
        "group": "글로벌 IDM (9위)",
        "price": 760.19,
        "amount_man": 0,
        "div": 0.0006,
        "bull": 1250.00,
        "base": 940.00,
        "bear": 520.00,
        "currency": "USD",
        "memo": "27F BPS($290) x PBR 3.25배 | GM 87%·자사주 $19B vs 한국 대비 2배 고밸류",
    },
    {
        "name": "티에프이",
        "code": "425420",
        "group": "후공정 소켓 (10위)",
        "price": 62500,
        "amount_man": 0,
        "div": 0.0000,
        "bull": 115000,
        "base": 78500,
        "bear": 40300,
        "currency": "KRW",
        "memo": "27E EPS(3,564) x PER 22.0배 | 3Q OPM 27.8% vs 임원 4.75만주 매도",
    },
    {
        "name": "테스",
        "code": "095610",
        "group": "전공정 증착 (11위)",
        "price": 109800,
        "amount_man": 0,
        "div": 0.0077,
        "bull": 182000,
        "base": 132000,
        "bear": 73000,
        "currency": "KRW",
        "memo": "27E EPS(7,140) x PER 18.5배 | SKH 665억 수주+소각, 단 12월 +31% 선반영",
    },
    {
        "name": "피에스케이홀딩스",
        "code": "031980",
        "group": "후공정 리플로우 (12위)",
        "price": 157700,
        "amount_man": 0,
        "div": 0.0068,
        "bull": 255000,
        "base": 184000,
        "bear": 104000,
        "currency": "KRW",
        "memo": "27E 보수 SOTP | PSK 지분(8,076억) 차감 자체 Stub PER 42~46배 부담",
    },
    {
        "name": "드림텍 (회피)",
        "code": "192650",
        "group": "모듈 Red Flag (13위)",
        "price": 6330,
        "amount_man": 0,
        "div": 0.0357,
        "bull": 9500,
        "base": 6700,
        "bear": 4100,
        "currency": "KRW",
        "memo": "9M 지배적자 -203억·OCF -185억·순차입 1,005억 | 배당 컷 위험·회피",
    },
]


def apply_banner(ws, max_col: int, title: str, subtitle: str) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = FONT_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 34

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = FONT_SUBTITLE
    c2.fill = FILL_BANNER
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True)
    ws.row_dimensions[2].height = 24


def build_table(
    ws,
    start_row: int,
    rows_data: list[dict],
    global_prob_refs: tuple[str, str, str],
    include_total: bool = True,
) -> tuple[int, int]:
    headers = [
        ("종목명", 24),
        ("티커", 9.5),
        ("섹터 / 순위", 18.5),
        ("현재가", 11.5),
        ("투자금액\n(만 원)", 10.5),
        ("비중\n(%)", 8.0),
        ("예상\n배당률", 8.5),
        ("Bull\n목표가", 11.5),
        ("Base\n목표가", 11.5),
        ("Bear\n목표가", 11.5),
        ("Bull\n확률", 8.0),
        ("Base\n확률", 8.0),
        ("Bear\n확률", 8.0),
        ("확률\n합계", 8.0),
        ("Bull\n등락률", 9.5),
        ("Base\n등락률", 9.5),
        ("Bear\n등락률", 9.5),
        ("Base\n손익비", 9.5),
        ("Bull/Bear\n손익비", 9.5),
        ("기대주가", 11.5),
        ("EV\n(배당 제외)", 10.0),
        ("TSR EV\n(배당 포함)", 10.0),
        ("규칙 판정\n(자동)", 14.0),
        ("산출 공식 · OpenDART 검증 메모", 38),
    ]
    for col_idx, (label, width) in enumerate(headers, start=1):
        c = ws.cell(start_row, col_idx, label)
        c.font = FONT_HDR
        c.fill = FILL_HEADER
        c.alignment = AL_CENTER
        c.border = BORDER_HEADER
        cur_w = ws.column_dimensions[get_column_letter(col_idx)].width or 0
        if width > cur_w:
            ws.column_dimensions[get_column_letter(col_idx)].width = width
    ws.row_dimensions[start_row].height = 30

    first_r = start_row + 1
    last_r = first_r + len(rows_data) - 1
    g_bull, g_base, g_bear = global_prob_refs

    for idx, item in enumerate(rows_data):
        r = first_r + idx
        row_fill = FILL_WHITE if idx % 2 == 0 else FILL_ALT
        ws.row_dimensions[r].height = 30
        p_fmt = FMT_USD if item["currency"] == "USD" else FMT_KRW

        # Col 1-3: text
        c1 = ws.cell(r, 1, item["name"])
        c1.font = FONT_DATA_BOLD
        c1.fill = row_fill
        c1.alignment = AL_LEFT
        c1.border = BORDER_DATA

        c2 = ws.cell(r, 2, item["code"])
        c2.font = FONT_DATA
        c2.fill = row_fill
        c2.alignment = AL_CENTER
        c2.border = BORDER_DATA

        c3 = ws.cell(r, 3, item["group"])
        c3.font = FONT_DATA
        c3.fill = row_fill
        c3.alignment = AL_CENTER
        c3.border = BORDER_DATA

        # Col 4: Price (Input)
        c4 = ws.cell(r, 4, item["price"])
        c4.font = FONT_INPUT
        c4.fill = FILL_INPUT
        c4.alignment = AL_RIGHT
        c4.number_format = p_fmt
        c4.border = BORDER_DATA

        # Col 5: Amount (Input)
        c5 = ws.cell(r, 5, item["amount_man"])
        c5.font = FONT_INPUT
        c5.fill = FILL_INPUT
        c5.alignment = AL_RIGHT
        c5.number_format = FMT_MAN
        c5.border = BORDER_DATA

        # Col 6: Weight (Formula)
        c6 = ws.cell(r, 6, f"=IF(SUM($E${first_r}:$E${last_r})=0,0,E{r}/SUM($E${first_r}:$E${last_r}))")
        c6.font = FONT_DATA
        c6.fill = row_fill
        c6.alignment = AL_RIGHT
        c6.number_format = FMT_PCT_PLAIN
        c6.border = BORDER_DATA

        # Col 7: Dividend Yield (Input)
        c7 = ws.cell(r, 7, item["div"])
        c7.font = FONT_INPUT
        c7.fill = FILL_INPUT
        c7.alignment = AL_RIGHT
        c7.number_format = FMT_PCT_PLAIN
        c7.border = BORDER_DATA

        # Col 8-10: Bull / Base / Bear targets (Input)
        for col_i, key in ((8, "bull"), (9, "base"), (10, "bear")):
            ct = ws.cell(r, col_i, item[key])
            ct.font = FONT_INPUT
            ct.fill = FILL_INPUT
            ct.alignment = AL_RIGHT
            ct.number_format = p_fmt
            ct.border = BORDER_DATA

        # Col 11-13: Probs linked to Global Control Box
        for col_i, ref in ((11, g_bull), (12, g_base), (13, g_bear)):
            cp = ws.cell(r, col_i, f"={ref}")
            cp.font = FONT_DATA
            cp.fill = row_fill
            cp.alignment = AL_RIGHT
            cp.number_format = FMT_PCT_PLAIN
            cp.border = BORDER_DATA

        # Col 14: Prob Sum
        c14 = ws.cell(r, 14, f"=SUM(K{r}:M{r})")
        c14.font = FONT_DATA_BOLD
        c14.fill = row_fill
        c14.alignment = AL_RIGHT
        c14.number_format = FMT_PCT_PLAIN
        c14.border = BORDER_DATA

        # Col 15-17: Bull / Base / Bear returns
        for col_i, src_col in ((15, "H"), (16, "I"), (17, "J")):
            cr = ws.cell(r, col_i, f"=IF(D{r}=0,0,{src_col}{r}/D{r}-1)")
            cr.font = FONT_DATA
            cr.fill = row_fill
            cr.alignment = AL_RIGHT
            cr.number_format = FMT_PCT1
            cr.border = BORDER_DATA

        # Col 18: Base Risk-Reward
        c18 = ws.cell(r, 18, f"=IF(Q{r}>=0,99.99,P{r}/ABS(Q{r}))")
        c18.font = FONT_DATA_BOLD
        c18.fill = row_fill
        c18.alignment = AL_RIGHT
        c18.number_format = FMT_RATIO
        c18.border = BORDER_DATA

        # Col 19: Bull/Bear Risk-Reward
        c19 = ws.cell(r, 19, f"=IF(Q{r}>=0,99.99,O{r}/ABS(Q{r}))")
        c19.font = FONT_DATA
        c19.fill = row_fill
        c19.alignment = AL_RIGHT
        c19.number_format = FMT_RATIO
        c19.border = BORDER_DATA

        # Col 20: Expected Price
        c20 = ws.cell(r, 20, f"=H{r}*K{r}+I{r}*L{r}+J{r}*M{r}")
        c20.font = FONT_DATA
        c20.fill = row_fill
        c20.alignment = AL_RIGHT
        c20.number_format = p_fmt
        c20.border = BORDER_DATA

        # Col 21: EV (ex-div)
        c21 = ws.cell(r, 21, f"=O{r}*K{r}+P{r}*L{r}+Q{r}*M{r}")
        c21.font = FONT_DATA_BOLD
        c21.fill = row_fill
        c21.alignment = AL_RIGHT
        c21.number_format = FMT_PCT1
        c21.border = BORDER_DATA

        # Col 22: TSR EV
        c22 = ws.cell(r, 22, f"=U{r}+G{r}")
        c22.font = FONT_DATA_BOLD
        c22.fill = row_fill
        c22.alignment = AL_RIGHT
        c22.number_format = FMT_PCT1
        c22.border = BORDER_DATA

        # Col 23: Auto Verdict (universal ASCII/Korean text tags — zero broken emoji!)
        c23 = ws.cell(
            r,
            23,
            f'=IF(ABS(N{r}-1)>0.001,"[확률오류]",IF(AND(U{r}>=0.15,R{r}>=1.30,(O{r}*0.1+P{r}*0.5+Q{r}*0.4)>0),"[적극/유지]",IF(AND(U{r}>=0.05,R{r}>=1.00),"[선별/보유]","[조정대기/경계]")))',
        )
        c23.font = FONT_DATA_BOLD
        c23.fill = row_fill
        c23.alignment = AL_CENTER
        c23.border = BORDER_DATA

        # Col 24: Memo
        c24 = ws.cell(r, 24, item["memo"])
        c24.font = FONT_NOTE
        c24.fill = row_fill
        c24.alignment = AL_LEFT
        c24.border = BORDER_DATA

    # Conditional formatting on Verdict (W) and EV (U)
    verdict_rng = f"W{first_r}:W{last_r}"
    ws.conditional_formatting.add(
        verdict_rng,
        FormulaRule(formula=[f'W{first_r}="[적극/유지]"'], fill=FILL_GREEN, font=FONT_GREEN),
    )
    ws.conditional_formatting.add(
        verdict_rng,
        FormulaRule(formula=[f'W{first_r}="[선별/보유]"'], fill=FILL_YELLOW, font=FONT_YELLOW),
    )
    ws.conditional_formatting.add(
        verdict_rng,
        FormulaRule(formula=[f'W{first_r}="[조정대기/경계]"'], fill=FILL_RED, font=FONT_RED),
    )

    ev_rng = f"U{first_r}:U{last_r}"
    ws.conditional_formatting.add(
        ev_rng, CellIsRule(operator="greaterThanOrEqual", formula=["0.15"], fill=FILL_GREEN, font=FONT_GREEN)
    )
    ws.conditional_formatting.add(
        ev_rng, CellIsRule(operator="between", formula=["0.05", "0.1499"], fill=FILL_YELLOW, font=FONT_YELLOW)
    )
    ws.conditional_formatting.add(
        ev_rng, CellIsRule(operator="lessThan", formula=["0.05"], fill=FILL_RED, font=FONT_RED)
    )

    if include_total:
        tr = last_r + 1
        ws.row_dimensions[tr].height = 30
        for col_i in range(1, 25):
            cell = ws.cell(tr, col_i)
            cell.fill = FILL_TOTAL
            cell.border = BORDER_TOTAL
            cell.font = FONT_DATA_BOLD
            cell.alignment = AL_RIGHT

        ws.cell(tr, 1, "보유 포트폴리오 가중합계 (입력금액 기준)").alignment = AL_LEFT
        ws.cell(tr, 2, "PORT").alignment = AL_CENTER
        ws.cell(tr, 3, "가중평균").alignment = AL_CENTER
        ws.cell(tr, 4, "—").alignment = AL_CENTER

        c_sum = ws.cell(tr, 5, f"=SUM(E{first_r}:E{last_r})")
        c_sum.number_format = FMT_MAN

        c_w = ws.cell(tr, 6, f"=SUM(F{first_r}:F{last_r})")
        c_w.number_format = FMT_PCT_PLAIN

        c_div = ws.cell(tr, 7, f"=SUMPRODUCT(F{first_r}:F{last_r},G{first_r}:G{last_r})")
        c_div.number_format = FMT_PCT_PLAIN

        for col_i in (8, 9, 10, 11, 12, 13, 14, 20):
            ws.cell(tr, col_i, "—").alignment = AL_CENTER

        for col_i, col_l in ((15, "O"), (16, "P"), (17, "Q"), (21, "U"), (22, "V")):
            c_sp = ws.cell(tr, col_i, f"=SUMPRODUCT($F${first_r}:$F${last_r},{col_l}{first_r}:{col_l}{last_r})")
            c_sp.number_format = FMT_PCT1

        c_brr = ws.cell(tr, 18, f"=IF(Q{tr}>=0,99.99,P{tr}/ABS(Q{tr}))")
        c_brr.number_format = FMT_RATIO
        c_bullrr = ws.cell(tr, 19, f"=IF(Q{tr}>=0,99.99,O{tr}/ABS(Q{tr}))")
        c_bullrr.number_format = FMT_RATIO

        c_pv = ws.cell(
            tr,
            23,
            f'=IF(AND(U{tr}>=0.15,R{tr}>=1.30),"[적극/유지]",IF(AND(U{tr}>=0.05,R{tr}>=1.00),"[선별/보유]","[조정대기/경계]"))',
        )
        c_pv.alignment = AL_CENTER
        c_pm = ws.cell(tr, 24, "E열에 실제 보유·계획금액(만 원)을 입력하면 즉시 가중평균 재계산")
        c_pm.font = FONT_NOTE
        c_pm.alignment = AL_LEFT

    return first_r, last_r


def build_sheet1(wb: openpyxl.Workbook) -> tuple[int, int]:
    ws = wb.active
    ws.title = "메모리_핵심시뮬레이터"
    ws.views.sheetView[0].showGridLines = True

    apply_banner(
        ws,
        24,
        "메모리 섹터 시나리오별 손익비 · EV 실시간 시뮬레이터 (핵심 상위 7선)",
        "기준일: 2026-12-24 마감 종가(FDR) · OpenDART 3Q26 1차 공시 검증 완료 | 파란 글씨(연노란 셀)만 수정하면 전 시트가 즉시 재계산됨",
    )

    # Global probability control box (Rows 4-5)
    ws.row_dimensions[3].height = 10
    ws.merge_cells("A4:C4")
    c_lbl = ws.cell(4, 1, "공통 고정 확률 컨트롤 (수정 시 전 시트 일괄 반영)")
    c_lbl.font = FONT_HDR
    c_lbl.fill = FILL_SUB
    c_lbl.alignment = AL_CENTER
    c_lbl.border = BORDER_HEADER

    for col_i, txt in ((4, "Bull 확률"), (5, "Base 확률"), (6, "Bear 확률"), (7, "확률 합계")):
        ch = ws.cell(4, col_i, txt)
        ch.font = FONT_HDR
        ch.fill = FILL_SUB
        ch.alignment = AL_CENTER
        ch.border = BORDER_HEADER
    ws.row_dimensions[4].height = 22

    ws.merge_cells("A5:C5")
    c_desc = ws.cell(5, 1, "고정 규칙 기본값: Bull 20% / Base 50% / Bear 30% (Bull ≤ 30%)")
    c_desc.font = FONT_NOTE
    c_desc.fill = FILL_ALT
    c_desc.alignment = AL_CENTER
    c_desc.border = BORDER_DATA

    for col_i, val in ((4, 0.20), (5, 0.50), (6, 0.30)):
        ci = ws.cell(5, col_i, val)
        ci.font = FONT_INPUT
        ci.fill = FILL_INPUT
        ci.alignment = AL_RIGHT
        ci.number_format = FMT_PCT_PLAIN
        ci.border = BORDER_DATA

    c_chk = ws.cell(5, 7, "=SUM(D5:F5)")
    c_chk.font = FONT_DATA_BOLD
    c_chk.fill = FILL_GREEN
    c_chk.alignment = AL_RIGHT
    c_chk.number_format = FMT_PCT_PLAIN
    c_chk.border = BORDER_DATA

    ws.merge_cells("H4:X5")
    c_guide = ws.cell(
        4,
        8,
        "자동 판정 규칙: [적극/유지] = EV >= +15.0% AND Base 손익비 >= 1.30배 AND 초보수(10/50/40) EV > 0%  |  [선별/보유] = EV >= +5.0% AND Base >= 1.00배  |  [조정대기/경계] = 그 미만\n"
        "※ [보유] 4종목(삼성전자·SK하이닉스·SOL TOP2+·HANARO 핵심공정)의 E열 금액은 예시 비중(합계 1억)이며, 본인 실제 보유금액(만 원)으로 교체해 사용함.",
    )
    c_guide.font = FONT_NOTE
    c_guide.fill = FILL_ALT
    c_guide.alignment = AL_LEFT
    c_guide.border = BORDER_DATA
    ws.row_dimensions[5].height = 24
    ws.row_dimensions[6].height = 10

    first_r, last_r = build_table(ws, 7, CORE_ROWS, ("$D$5", "$E$5", "$F$5"), include_total=True)

    # Clustered BarChart (EV vs TSR EV) below table
    chart = BarChart()
    chart.type = "col"
    chart.grouping = "clustered"
    chart.title = "메모리 핵심 상위 7선: 기대수익률(EV%) vs 배당포함(TSR EV%)"
    chart.y_axis.title = "기대수익률 (%)"
    chart.y_axis.number_format = "0%"
    chart.style = 10
    chart.width = 24
    chart.height = 11.5

    data_ref = Reference(ws, min_col=21, max_col=22, min_row=7, max_row=last_r)
    cats_ref = Reference(ws, min_col=1, min_row=first_r, max_row=last_r)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    chart.legend.position = "b"
    ws.add_chart(chart, f"A{last_r + 3}")

    ws.freeze_panes = "D8"
    return first_r, last_r


def build_sheet2(wb: openpyxl.Workbook) -> tuple[int, int]:
    ws = wb.create_sheet("비교_관찰종목")
    ws.views.sheetView[0].showGridLines = True

    apply_banner(
        ws,
        24,
        "메모리 비교 · 관찰 · 회피 후보 (8 ~ 13위) 및 사전 제외 함정 4선",
        "공통 확률은 '메모리_핵심시뮬레이터'!D5:F5에 자동 연동됨 | 마이크론(MU)은 USD($) 기준, 국내 종목은 KRW(원) 기준",
    )
    ws.row_dimensions[3].height = 10

    s1_ref = ("'메모리_핵심시뮬레이터'!$D$5", "'메모리_핵심시뮬레이터'!$E$5", "'메모리_핵심시뮬레이터'!$F$5")
    first_r, last_r = build_table(ws, 4, WATCH_ROWS, s1_ref, include_total=False)

    # Pre-excluded 4 traps summary table
    sr = last_r + 3
    ws.merge_cells(start_row=sr, start_column=1, end_row=sr, end_column=14)
    cs = ws.cell(sr, 1, "사전 제외 함정 4선 (OpenDART 3Q26 · 1차 공시 포렌식 검증 기반 배제)")
    cs.font = FONT_SEC
    ws.row_dimensions[sr].height = 24

    trap_hdrs = [
        (1, 2, "제외 종목 (티커)"),
        (3, 4, "12/24 종가 (고점대비)"),
        (5, 7, "시장 인식 / 테마"),
        (8, 14, "OpenDART · 1차 공시 기반 사전 제외 핵심 사유"),
    ]
    hr = sr + 1
    ws.row_dimensions[hr].height = 24
    for c_start, c_end, lbl in trap_hdrs:
        ws.merge_cells(start_row=hr, start_column=c_start, end_row=hr, end_column=c_end)
        cell = ws.cell(hr, c_start, lbl)
        cell.font = FONT_HDR
        cell.fill = FILL_RED
        cell.font = FONT_RED
        cell.alignment = AL_CENTER
        for ci in range(c_start, c_end + 1):
            ws.cell(hr, ci).border = BORDER_HEADER
            ws.cell(hr, ci).fill = FILL_RED

    traps = [
        ("키옥시아 (285A.T)", "¥8,736 (-76.7%, 12/25)", "일본 NAND 전문 · ¥2.2조 자사주", "DRAM/HBM 방패 부재, 1Q~2Q27 NAND 계약가 -0~5% 하락 직격. ¥2.2조 자사주는 US ADS 중복상장 희석 상쇄용."),
        ("난야테크 (2408.TW)", "NT$270 (-52.6%)", "대만 레거시 DRAM 대표주", "HBM 매출 부재 · DDR4/모바일·PC 범용 편중으로 B2C 수요 파괴 및 중국 CXMT 증설(300K→500K) 최우선 타격권."),
        ("코미코 (183300)", "14,950원 (-73.2%)", "글로벌 팹 세정·코팅", "3Q26 기존 순차입 5,690억(부채비율 254.2%) + 12/21 1,500억 제6회 사모 CB(20261221000155, 16.81% 희석, 안성 700억·운영 500억·미코세라믹스 채무상환 300억·대주단 20% 콜옵션)."),
        ("테크윙 / 펨트론", "30,900원 / 7,990원", "HBM 큐브프로버 / 3D 검사장비", "테크윙: 순차입 2,720억(교환사채 773억)·9M FCF -316억·3Q NI 비영업 왜곡 / 펨트론: 3Q OP 5.6억·9M 순적자 -79.6억·현금 30.7억 vs 단기차입+CB 288.9억."),
    ]
    for idx, (t1, t2, t3, t4) in enumerate(traps):
        rr = hr + 1 + idx
        ws.row_dimensions[rr].height = 34
        rf = FILL_WHITE if idx % 2 == 0 else FILL_ALT
        spans = [(1, 2, t1, AL_LEFT, FONT_DATA_BOLD), (3, 4, t2, AL_CENTER, FONT_DATA), (5, 7, t3, AL_LEFT, FONT_DATA), (8, 14, t4, AL_LEFT, FONT_NOTE)]
        for c_start, c_end, val, al, fn in spans:
            ws.merge_cells(start_row=rr, start_column=c_start, end_row=rr, end_column=c_end)
            cell = ws.cell(rr, c_start, val)
            cell.font = fn
            cell.alignment = al
            for ci in range(c_start, c_end + 1):
                ws.cell(rr, ci).fill = rf
                ws.cell(rr, ci).border = BORDER_DATA

    ws.freeze_panes = "D5"
    return first_r, last_r


def build_sheet3(wb: openpyxl.Workbook, s1_bounds: tuple[int, int], s2_bounds: tuple[int, int]) -> None:
    ws = wb.create_sheet("확률민감도_비교")
    ws.views.sheetView[0].showGridLines = True

    apply_banner(
        ws,
        13,
        "전 13종목 확률 민감도(4개 체제 EV) · 목표 손익비 역산 진입가 · EV=0% Bear 손익분기점",
        "모든 값은 1~2번 시트의 현재가·목표가·공통확률('메모리_핵심시뮬레이터'!$D$5:$F$5)에 실시간 수식 연동됨",
    )
    ws.row_dimensions[3].height = 10

    headers = [
        ("종목명", 24),
        ("현재가", 11.5),
        ("초보수 EV\n(10/50/40)", 11.5),
        ("기본고정 EV\n(20/50/30)", 11.5),
        ("대칭 EV\n(25/50/25)", 11.5),
        ("공격 EV\n(35/45/20)", 11.5),
        ("Base\n손익비", 9.5),
        ("1.0배\n최대 진입가", 12),
        ("1.5배\n적극 진입가", 12),
        ("2.0배\n초우량 진입가", 12.5),
        ("현재가 vs\n1.5배 괴리", 11),
        ("EV=0%\nBear 하락한계", 12),
        ("EV=0%\nBear 주가한계", 19),
    ]
    for ci, (lbl, w) in enumerate(headers, start=1):
        c = ws.cell(4, ci, lbl)
        c.font = FONT_HDR
        c.fill = FILL_HEADER
        c.alignment = AL_CENTER
        c.border = BORDER_HEADER
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.row_dimensions[4].height = 30

    sources = []
    for r in range(s1_bounds[0], s1_bounds[1] + 1):
        sources.append(("'메모리_핵심시뮬레이터'", r, CORE_ROWS[r - s1_bounds[0]]["currency"]))
    for r in range(s2_bounds[0], s2_bounds[1] + 1):
        sources.append(("'비교_관찰종목'", r, WATCH_ROWS[r - s2_bounds[0]]["currency"]))

    g_bull = "'메모리_핵심시뮬레이터'!$D$5"
    g_base = "'메모리_핵심시뮬레이터'!$E$5"
    g_bear = "'메모리_핵심시뮬레이터'!$F$5"

    for idx, (sh, sr, cur) in enumerate(sources):
        r = 5 + idx
        ws.row_dimensions[r].height = 28
        rf = FILL_WHITE if idx % 2 == 0 else FILL_ALT
        p_fmt = FMT_USD if cur == "USD" else FMT_KRW

        # 1: Name
        c1 = ws.cell(r, 1, f"={sh}!A{sr}")
        c1.font = FONT_DATA_BOLD
        c1.fill = rf
        c1.alignment = AL_LEFT
        c1.border = BORDER_DATA

        # 2: Current Price
        c2 = ws.cell(r, 2, f"={sh}!D{sr}")
        c2.font = FONT_DATA
        c2.fill = rf
        c2.alignment = AL_RIGHT
        c2.number_format = p_fmt
        c2.border = BORDER_DATA

        # 3-6: 4 EV Regimes
        regimes = [
            (3, f"={sh}!O{sr}*0.10+{sh}!P{sr}*0.50+{sh}!Q{sr}*0.40"),
            (4, f"={sh}!O{sr}*0.20+{sh}!P{sr}*0.50+{sh}!Q{sr}*0.30"),
            (5, f"={sh}!O{sr}*0.25+{sh}!P{sr}*0.50+{sh}!Q{sr}*0.25"),
            (6, f"={sh}!O{sr}*0.35+{sh}!P{sr}*0.45+{sh}!Q{sr}*0.20"),
        ]
        for ci, fm in regimes:
            ce = ws.cell(r, ci, fm)
            ce.font = FONT_DATA_BOLD if ci == 4 else FONT_DATA
            ce.fill = rf
            ce.alignment = AL_RIGHT
            ce.number_format = FMT_PCT1
            ce.border = BORDER_DATA

        # 7: Base RR
        c7 = ws.cell(r, 7, f"={sh}!R{sr}")
        c7.font = FONT_DATA_BOLD
        c7.fill = rf
        c7.alignment = AL_RIGHT
        c7.number_format = FMT_RATIO
        c7.border = BORDER_DATA

        # 8-10: Max Entry Prices for k=1.0, 1.5, 2.0
        for ci, k in ((8, 1.0), (9, 1.5), (10, 2.0)):
            ck = ws.cell(r, ci, f"=({sh}!I{sr}+{k}*{sh}!J{sr})/{1 + k}")
            ck.font = FONT_DATA_BOLD if ci == 9 else FONT_DATA
            ck.fill = rf
            ck.alignment = AL_RIGHT
            ck.number_format = p_fmt
            ck.border = BORDER_DATA

        # 11: Gap vs 1.5x Entry Price
        c11 = ws.cell(r, 11, f"=IF(I{r}=0,0,B{r}/I{r}-1)")
        c11.font = FONT_DATA
        c11.fill = rf
        c11.alignment = AL_RIGHT
        c11.number_format = FMT_PCT1
        c11.border = BORDER_DATA

        # 12: EV=0% Bear Return Limit (FIXED $F$5 reference!)
        c12 = ws.cell(r, 12, f"=IF({g_bear}=0,0,-({sh}!O{sr}*{g_bull}+{sh}!P{sr}*{g_base})/{g_bear})")
        c12.font = FONT_DATA
        c12.fill = rf
        c12.alignment = AL_RIGHT
        c12.number_format = FMT_PCT1
        c12.border = BORDER_DATA

        # 13: EV=0% Bear Price Limit (clamp below 0 to readable non-negative floor!)
        c13 = ws.cell(r, 13, f'=IF(L{r}<=-1,"0 (상방압도 · EV>0)",B{r}*(1+L{r}))')
        c13.font = FONT_DATA
        c13.fill = rf
        c13.alignment = AL_RIGHT
        c13.number_format = p_fmt
        c13.border = BORDER_DATA

    # Conditional formatting on 10/50/40 EV (C) and 20/50/30 EV (D)
    last_s3 = 4 + len(sources)
    ws.conditional_formatting.add(
        f"C5:C{last_s3}", CellIsRule(operator="lessThan", formula=["0"], fill=FILL_RED, font=FONT_RED)
    )
    ws.conditional_formatting.add(
        f"D5:D{last_s3}", CellIsRule(operator="greaterThanOrEqual", formula=["0.15"], fill=FILL_GREEN, font=FONT_GREEN)
    )
    ws.conditional_formatting.add(
        f"K5:K{last_s3}", CellIsRule(operator="lessThanOrEqual", formula=["0"], fill=FILL_GREEN, font=FONT_GREEN)
    )

    ws.freeze_panes = "B5"


def build_sheet4(wb: openpyxl.Workbook) -> None:
    ws = wb.create_sheet("규칙_산출근거")
    ws.views.sheetView[0].showGridLines = True

    apply_banner(
        ws,
        5,
        "메모리 · 사이클 산업 맞춤형 보정 규칙 · OpenDART 1차 검증 근거 · Kill-Switch 기준",
        "sector-risk-reward-playbook + memory_sector_adaptation.md 기반 표준 산출 근거",
    )

    widths = [20, 28, 36, 36, 42]
    for ci, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(ci)].width = w

    ws.row_dimensions[3].height = 10
    ws.cell(4, 1, "1. 메모리·사이클 전용 7대 보정 규칙").font = FONT_SEC
    ws.row_dimensions[4].height = 24

    r_hdrs = ["규칙 영역", "표준 원칙", "메모리 산업 보정 공식 / 적용 기준", "본 리포트 핵심 적용 사례", "1차 원문 근거"]
    ws.row_dimensions[5].height = 26
    for ci, h in enumerate(r_hdrs, start=1):
        c = ws.cell(5, ci, h)
        c.font = FONT_HDR
        c.fill = FILL_HEADER
        c.alignment = AL_CENTER
        c.border = BORDER_HEADER

    rules = [
        ("1. 이중 앵커 밸류", "단일 Peak PER 금지", "IDM: 27E 예상 BPS x 통합 P/B(COE 10%, g 2%) + 28E 정규화 OP/EPS x PER 교차검증", "삼성 27E BPS 155k x 1.68배 / SK하이닉스 910k x 1.76배 (횡단 일관성 확보)", "OpenDART 3Q26 지배자본 + 키움/하나 추정"),
        ("2. P vs Q 사이클", "단가(P)와 물량(Q) 분리", "26년 가격(P) 폭등 이후 27년 증설·모듈(Q) 수혜주와 범용(P) 피크아웃주 분리", "브이엠(1위)·피에스케이(7위) vs 레거시 NAND/DDR4 키옥시아·난야 사전 제외", "SEMI WFE $173B / 한양 12/09"),
        ("3. 주주환원 분리", "순수 소각 vs 보상 분리", "임직원 보상(RSU)·ADS 희석 상쇄·미확정 여력(15.1%)과 공식 승인·소각 분리", "SKH 20조(소각 10조/보상 10조), 삼성전자우 금산법 9.99999999% 수학적 입증", "DART 20261218000460 / 20261221000336"),
        ("4. 지정학 3트랙", "규제 트랙 혼동 금지", "트랙A(12/31 중국 팹 라이선스) / 트랙B(27.02.17 BIS 744.24) / 트랙C(S.6088 서명+150일)", "관세 유예(27.07.10)와 12/31 중국 팹 라이선스 분리, S.6088 미발효 명기", "BIS 15 CFR §744.24 / NBC 12/24"),
        ("5. 비영업/재무 감사", "영업외·CB·임원매도 확인", "금융자산 평가손실, 유동성장기채무, CB 희석, OCF 적자, 임원 장내매도 전수 대조", "SKH 3Q 금융수익 -20.4조·10B펀드, 삼성 Modexus 19조, 코미코 안성 CB, 드림텍 OCF -185억", "OpenDART XML 20건 전수"),
        ("6. 확률 고정 규칙", "확증 편향 원천 차단", "전 종목 Bull 20% / Base 50% / Bear 30% 고정 (Bull <= 30%), 초보수 10/50/40 검증", "세미나 추정·루머로 확률 상향 금지, 드림텍 10/50/40 EV -6.2% 회피 판정", "sector-risk-reward-playbook"),
        ("7. ETF Look-Through", "보유 중복 노출 정량화", "ETF 목표가를 실제 구성종목 가중치로 역산하고 개별주와의 합산 비중 경고", "SOL AI반도체TOP2+는 삼성+하이닉스+스퀘어 약 67% 중복 노출 확인", "SOL / HANARO PDF 구성비중"),
    ]
    for idx, vals in enumerate(rules):
        r = 6 + idx
        ws.row_dimensions[r].height = 36
        rf = FILL_WHITE if idx % 2 == 0 else FILL_ALT
        for ci, v in enumerate(vals, start=1):
            c = ws.cell(r, ci, v)
            c.font = FONT_DATA_BOLD if ci == 1 else FONT_DATA
            c.fill = rf
            c.alignment = AL_LEFT
            c.border = BORDER_DATA

    # Section 2: Kill-Switch Summary
    kr = 15
    ws.cell(kr, 1, "2. 핵심 종목별 Kill-Switch & OpenDART 접수번호(rcpNo)").font = FONT_SEC
    ws.row_dimensions[kr].height = 24
    k_hdrs = ["순위 / 종목", "1순위 가격·수급 Kill-Switch", "2순위 펀더멘털·공시 Kill-Switch", "핵심 촉매 일정", "검증 OpenDART rcpNo"]
    ws.row_dimensions[kr + 1].height = 26
    for ci, h in enumerate(k_hdrs, start=1):
        c = ws.cell(kr + 1, ci, h)
        c.font = FONT_HDR
        c.fill = FILL_SUB
        c.alignment = AL_CENTER
        c.border = BORDER_HEADER

    ks_rows = [
        ("1. 브이엠 (089970)", "종가 29,000원 이탈 또는 거래대금 급감", "SK하이닉스 27년 WFE 15%+ 삭감 또는 OPM 25% 미만", "4Q 결산배당(27.02~03) · 미국 메탈식각 데모", "20261113000301 / 20261020900299 / 20261202000441"),
        ("2. [보유] 삼성전자", "종가 170,000원 3거래일 연속 이탈", "12/31 시안 팹 라이선스 불허 · 1월 말 환원 실망", "12/31 라이선스 · 27.01.08 4Q잠정 · 1월 말 환원", "20261116001482 / 20261218000460 / 20261209800008"),
        ("3. 삼성전자우", "우선주 괴리율 -18% 하향 이탈 → -20% 확대", "1월 말 우선주 소각 5조 미만 또는 특별배당 우회", "27.01 말 이사회 우선주 집중 소각 확정 여부", "20261218000460 (금산법 9.99999999% 확정)"),
        ("4. [보유] SOL TOP2+", "종가 11,200원 이탈", "삼성전자·SK하이닉스 Kill-Switch 동시 발동", "12/31 중국 팹 · 1월 말 삼성 환원", "SOL ETF PDF (SKH+스퀘어 41.5% · 삼성 25.5%)"),
        ("5. [보유] HANARO 공정", "종가 8,200원 이탈", "국내 WFE CapEx 15%+ 하향 · 바스켓 CB 종목 확대", "27년 1Q 국내 장비 수주 랠리", "HANARO ETF PDF"),
        ("6. [보유] SK하이닉스", "종가 1,150,000원 이탈 (현재 -2.1% 최인접 주의)", "12/31 우시 팹 불허 · 추가 비핵심 외부 투자 · HBM <35%", "12/31 우시 라이선스 · 4Q 실적 · 3차 소각 여부", "20261116001715 / 20261221000336 / 20261224800001"),
        ("7. 피에스케이", "종가 72,000원 이탈", "분기 OPM 25% 미만 또는 글로벌 WFE 10%+ 하향", "4Q 비트 확인 · 82,200원 이하 눌림목 진입", "20261113000392 / 20261023900529"),
        ("8. 한양디지텍", "4Q26 OPM 3.0% 미만 지속 (전가 실패 확증)", "베트남 319.5억 증설 이후 추가 CB/유상증자 공시", "4Q26 OPM 4%+ 복귀 · 27.06 베트남 신공장", "20261112000320 / 20261119900746"),
        ("13. 드림텍 (회피)", "4Q26 연속 지배순적자 · OCF 적자", "DPS 226원 배당 삭감 또는 단기차입(2,330억) 차환 악화", "OCF·지배순익 흑자 전환 확인 시까지 보류", "20261116001099 (9M 지배 -203억 · OCF -185억)"),
    ]
    for idx, vals in enumerate(ks_rows):
        r = kr + 2 + idx
        ws.row_dimensions[r].height = 32
        rf = FILL_WHITE if idx % 2 == 0 else FILL_ALT
        for ci, v in enumerate(vals, start=1):
            c = ws.cell(r, ci, v)
            c.font = FONT_DATA_BOLD if ci == 1 else FONT_DATA
            c.fill = rf
            c.alignment = AL_LEFT
            c.border = BORDER_DATA

    ws.freeze_panes = "B6"


def main() -> None:
    wb = openpyxl.Workbook()
    s1_b = build_sheet1(wb)
    s2_b = build_sheet2(wb)
    build_sheet3(wb, s1_b, s2_b)
    build_sheet4(wb)

    for ws in wb.worksheets:
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_PATH)
    print(f"Saved Excel simulator cleanly to: {OUT_PATH}")


if __name__ == "__main__":
    main()
