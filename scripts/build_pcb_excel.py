#!/usr/bin/env python3
"""
국내 PCB · 반도체 기판 섹터 13개 핵심 종목 (+ 사전 제외 13개사 · 생태계 10사 · 글로벌 7사)
12개월 시나리오(Bull/Base/Bear) 손익비 · EV 실시간 수식 시뮬레이터 엑셀 생성기.
- 단일 정본: scratch/cio_pcb_final_model.json + scratch/pcb_universe_full.json
- 기준일: 2026-12-24 마감 종가(KRX) + OpenDART 3Q26 원문 7대 포렌식 교정 + 레드팀 Bear 반영
- 파란 글씨 / 연노란 배경 입력칸(현재가, 목표가, 공통 확률 D5:F5, 투자금액, 배당률)을 수정하면 4개 시트 전체가 즉시 재계산됨.
"""

import json
from pathlib import Path
import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

SCRATCH = Path("/Users/jeongwoo/.gemini/antigravity-cli/brain/73f31969-272b-436b-a4d7-7bd764ad3827/scratch")
OUT_PATH = Path("/Users/jeongwoo/Documents/GitHub/record to text/PCB/PCB_시나리오_손익비_시뮬레이터.xlsx")

model = json.loads((SCRATCH / "cio_pcb_final_model.json").read_text(encoding="utf-8"))
univ = json.loads((SCRATCH / "pcb_universe_full.json").read_text(encoding="utf-8"))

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
FMT_PCT1 = "+0.0%;-0.0%;0.0%"
FMT_PCT_PLAIN = "0.0%"
FMT_RATIO = '0.00"배"'
FMT_X = '0.0"x"'
FMT_MAN = "#,##0"

EXCL_REASON = {
    "051370": "9M26 영업적자(-32억) · 모회사 코리아써키트 연결 잠식 (단 PBR 0.43x)",
    "085670": "9M26 OP +2억(OPM 0.2%) · 3Q 적자전환(-15억)",
    "025320": "FPCB 마진 미미(OPM 1.6%) · 멤브레인/의료 테마 편중",
    "066900": "코스닥 관리종목 지정 · 9M26 OP -176억 · 부채 159%",
    "015260": "시총 81억 동전주 · 부채비율 388% · 적자 지속",
    "127980": "시총 271억 가전 Rigid · 2년 연속 적자 · 부채 141%",
    "131400": "시총 449억 · 9M OCF -37억 · 2차전지/LED 혼재",
    "368600": "시총 191억 · 2년 연속 적자 · 부채 241%",
    "082850": "건기식/의료 혼재 · 9M26 OP -119억 · 부채 232%",
    "054040": "PBA 단순 실장 · 9M OCF -63억 · 순차입 865억 > 시총",
    "198080": "시총 352억 와이퍼+FPCA 혼재 (단 OP 149억·PBR 0.25x 특이관찰)",
    "199820": "스마트 배선기구/AFCI 본업 · PCB Assay 비중 제한",
    "051780": "시총 319억 지주/복합 · 9M OP -15억 · 부채 275%",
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
    ws.title = "PCB_핵심시뮬레이터"
    ws.views.sheetView[0].showGridLines = True
    max_col = 20

    add_banner(
        ws, max_col,
        "국내 PCB · 반도체 기판 핵심 13개사 12개월 손익비 · EV 실시간 시뮬레이터 (네온 CIO 최종 정본)",
        "기준일: 2026-12-24 KRX 마감 종가 | OpenDART 3Q26 7대 포렌식 교정 + 독립 네온 팩트체크(반려 2건 재작업) + 레드팀 Bear 반영 | 파란 글씨·연노란 칸 수정 시 자동 재계산",
    )

    # Row 4-5: Shared Probability Control Box (D5:F5)
    ws.row_dimensions[3].height = 8
    ws.merge_cells("A4:C4")
    ws.cell(4, 1, "[공통 시나리오 확률 컨트롤 — 아래 D5:F5 수정 시 전 시트 연동]")
    style_range(ws, 1, 3, 4, fill=FILL_SUB, font=FONT_HDR, border=BORDER_HEADER, align=AL_CENTER)
    for col, lbl in [(4, "Bull 확률"), (5, "Base 확률"), (6, "Bear 확률"), (7, "확률 합계"), (8, "합계 검증")]:
        ws.cell(4, col, lbl)
        style_range(ws, col, col, 4, fill=FILL_HEADER, font=FONT_HDR, border=BORDER_HEADER, align=AL_CENTER)
    ws.merge_cells("I4:T4")
    ws.cell(4, 9, "[자동 판정 규칙]  [적극/유지]: EV >= +15.0% AND Base 손익비 >= 1.30배  |  [선별/보유]: EV >= +5.0% AND Base 손익비 >= 1.00배  |  그 외: [조정대기/경계]")
    style_range(ws, 9, 20, 4, fill=FILL_SUB, font=FONT_HDR, border=BORDER_HEADER, align=AL_LEFT)
    ws.row_dimensions[4].height = 22

    ws.merge_cells("A5:C5")
    ws.cell(5, 1, "고정 기본값: 20% / 50% / 30% (Bull 상한 30%)")
    style_range(ws, 1, 3, 5, fill=FILL_TOTAL, font=FONT_DATA_BOLD, border=BORDER_DATA, align=AL_CENTER)

    for col, val in [(4, 0.20), (5, 0.50), (6, 0.30)]:
        c = ws.cell(5, col, val)
        c.fill = FILL_INPUT
        c.font = FONT_INPUT
        c.border = BORDER_DATA
        c.alignment = AL_CENTER
        c.number_format = FMT_PCT_PLAIN

    c_sum = ws.cell(5, 7, "=SUM(D5:F5)")
    c_sum.fill = FILL_TOTAL; c_sum.font = FONT_DATA_BOLD; c_sum.border = BORDER_DATA; c_sum.alignment = AL_CENTER; c_sum.number_format = FMT_PCT_PLAIN
    c_chk = ws.cell(5, 8, '=IF(ABS(G5-1)<0.0001,"OK (100%)","ERROR: 합계!=100%")')
    c_chk.fill = FILL_GREEN; c_chk.font = FONT_GREEN; c_chk.border = BORDER_DATA; c_chk.alignment = AL_CENTER

    ws.merge_cells("I5:T5")
    ws.cell(5, 9, "가상 투자금액(E열, 만원)에 관심 비중을 입력하면 하단 합계행에서 포트폴리오 가중평균 EV · TSR EV · 예상 손익(만원)이 즉시 산출됨 (현재 기본값: Top 4 눌림목 예시)")
    style_range(ws, 9, 20, 5, fill=FILL_ALT, font=FONT_NOTE, border=BORDER_DATA, align=AL_LEFT)
    ws.row_dimensions[5].height = 22

    # Row 7: Table Headers
    ws.row_dimensions[6].height = 8
    headers = [
        "순위", "종목명", "코드", "세부 포지션", "가상투자금\n(만원)", "비중",
        "현재가\n(12/24)", "배당률\n(FY25)",
        "Bull\n목표가", "Base\n목표가", "Bear\n목표가",
        "Bull\n상승률", "Base\n상승률", "Bear\n하락률",
        "Base\n손익비", "Bull/Bear\n손익비",
        "기대수익률\nEV(배당제외)", "TSR EV\n(배당포함)",
        "자동 판정", "P(1.0배)\n최대진입가",
    ]
    for col, h in enumerate(headers, 1):
        cell = ws.cell(7, col, h)
        cell.fill = FILL_HEADER
        cell.font = FONT_HDR
        cell.border = BORDER_HEADER
        cell.alignment = AL_CENTER
    ws.row_dimensions[7].height = 30

    # Rows 8..20: 13 Core Candidates
    start_row = 8
    end_row = start_row + len(model) - 1
    default_alloc = {"195870": 3000, "036010": 1000, "353200": 3000, "007660": 1500, "090460": 1500}

    for i, r in enumerate(model):
        row = start_row + i
        ws.row_dimensions[row].height = 29
        row_fill = FILL_WHITE if i % 2 == 0 else FILL_ALT

        ws.cell(row, 1, r["rank"]).alignment = AL_CENTER
        ws.cell(row, 2, r["name"]).alignment = AL_LEFT
        ws.cell(row, 3, r["code"]).alignment = AL_CENTER
        ws.cell(row, 4, r["subsector"]).alignment = AL_LEFT
        for c in range(1, 5):
            ws.cell(row, c).fill = row_fill
            ws.cell(row, c).font = FONT_DATA_BOLD if c in (1, 2) else FONT_DATA
            ws.cell(row, c).border = BORDER_DATA

        # Input: E (allocation), G (price), H (div), I (bull), J (base), K (bear)
        c_alloc = ws.cell(row, 5, default_alloc.get(r["code"], 0))
        c_alloc.fill = FILL_INPUT; c_alloc.font = FONT_INPUT; c_alloc.border = BORDER_DATA; c_alloc.alignment = AL_RIGHT; c_alloc.number_format = FMT_MAN

        c_wt = ws.cell(row, 6, f"=IF($E${end_row+1}>0,E{row}/$E${end_row+1},0)")
        c_wt.fill = row_fill; c_wt.font = FONT_DATA; c_wt.border = BORDER_DATA; c_wt.alignment = AL_RIGHT; c_wt.number_format = FMT_PCT_PLAIN

        c_px = ws.cell(row, 7, r["price"])
        c_px.fill = FILL_INPUT; c_px.font = FONT_INPUT; c_px.border = BORDER_DATA; c_px.alignment = AL_RIGHT; c_px.number_format = FMT_KRW

        c_div = ws.cell(row, 8, round(r["div_yield"] / 100.0, 4))
        c_div.fill = FILL_INPUT; c_div.font = FONT_INPUT; c_div.border = BORDER_DATA; c_div.alignment = AL_RIGHT; c_div.number_format = "0.00%"

        for col, val in [(9, r["bull"]), (10, r["base"]), (11, r["bear"])]:
            c = ws.cell(row, col, val)
            c.fill = FILL_INPUT; c.font = FONT_INPUT; c.border = BORDER_DATA; c.alignment = AL_RIGHT; c.number_format = FMT_KRW

        # Formulas: L(Bull%), M(Base%), N(Bear%)
        for col, tgt_col in [(12, "I"), (13, "J"), (14, "K")]:
            c = ws.cell(row, col, f"=({tgt_col}{row}-G{row})/G{row}")
            c.fill = row_fill; c.font = FONT_DATA; c.border = BORDER_DATA; c.alignment = AL_RIGHT; c.number_format = FMT_PCT1

        # O: Base R/R, P: Bull/Bear R/R
        c_brr = ws.cell(row, 15, f"=IF(N{row}<0,M{row}/ABS(N{row}),99)")
        c_brr.fill = row_fill; c_brr.font = FONT_DATA_BOLD; c_brr.border = BORDER_DATA; c_brr.alignment = AL_RIGHT; c_brr.number_format = FMT_RATIO

        c_burr = ws.cell(row, 16, f"=IF(N{row}<0,L{row}/ABS(N{row}),99)")
        c_burr.fill = row_fill; c_burr.font = FONT_DATA; c_burr.border = BORDER_DATA; c_burr.alignment = AL_RIGHT; c_burr.number_format = FMT_RATIO

        # Q: EV, R: TSR EV
        c_ev = ws.cell(row, 17, f"=$D$5*L{row}+$E$5*M{row}+$F$5*N{row}")
        c_ev.fill = row_fill; c_ev.font = FONT_DATA_BOLD; c_ev.border = BORDER_DATA; c_ev.alignment = AL_RIGHT; c_ev.number_format = FMT_PCT1

        c_tsr = ws.cell(row, 18, f"=Q{row}+H{row}")
        c_tsr.fill = row_fill; c_tsr.font = FONT_DATA_BOLD; c_tsr.border = BORDER_DATA; c_tsr.alignment = AL_RIGHT; c_tsr.number_format = FMT_PCT1

        # S: Verdict (universal text tags!)
        c_v = ws.cell(row, 19, f'=IF(AND(Q{row}>=0.15,O{row}>=1.3),"[적극/유지]",IF(AND(Q{row}>=0.05,O{row}>=1.0),"[선별/보유]","[조정대기/경계]"))')
        c_v.fill = row_fill; c_v.font = FONT_DATA_BOLD; c_v.border = BORDER_DATA; c_v.alignment = AL_CENTER

        # T: P(1.0)
        c_p10 = ws.cell(row, 20, f"=(J{row}+K{row})/2")
        c_p10.fill = row_fill; c_p10.font = FONT_DATA_BOLD; c_p10.border = BORDER_DATA; c_p10.alignment = AL_RIGHT; c_p10.number_format = FMT_KRW

    # Row 21: Portfolio Weighted Summary Row
    tot_r = end_row + 1
    ws.row_dimensions[tot_r].height = 26
    ws.merge_cells(start_row=tot_r, start_column=1, end_row=tot_r, end_column=4)
    ws.cell(tot_r, 1, "가상 포트폴리오 합계 / 가중평균 (E열 투자금액 가중)")
    style_range(ws, 1, max_col, tot_r, fill=FILL_TOTAL, font=FONT_DATA_BOLD, border=BORDER_TOTAL, align=AL_RIGHT)
    ws.cell(tot_r, 1).alignment = AL_CENTER

    ws.cell(tot_r, 5, f"=SUM(E{start_row}:E{end_row})").number_format = FMT_MAN
    ws.cell(tot_r, 6, f"=SUM(F{start_row}:F{end_row})").number_format = FMT_PCT_PLAIN
    ws.cell(tot_r, 7, "—").alignment = AL_CENTER
    ws.cell(tot_r, 8, f"=IF(E{tot_r}>0,SUMPRODUCT(F{start_row}:F{end_row},H{start_row}:H{end_row}),0)").number_format = "0.00%"
    for col in [9, 10, 11]:
        ws.cell(tot_r, col, "—").alignment = AL_CENTER
    for col, col_let in [(12, "L"), (13, "M"), (14, "N"), (17, "Q"), (18, "R")]:
        c = ws.cell(tot_r, col, f"=IF(E{tot_r}>0,SUMPRODUCT(F{start_row}:F{end_row},{col_let}{start_row}:{col_let}{end_row}),0)")
        c.number_format = FMT_PCT1
    ws.cell(tot_r, 15, f"=IF(N{tot_r}<0,M{tot_r}/ABS(N{tot_r}),0)").number_format = FMT_RATIO
    ws.cell(tot_r, 16, f"=IF(N{tot_r}<0,L{tot_r}/ABS(N{tot_r}),0)").number_format = FMT_RATIO
    ws.cell(tot_r, 19, f'=IF(AND(Q{tot_r}>=0.15,O{tot_r}>=1.3),"[적극/유지]",IF(AND(Q{tot_r}>=0.05,O{tot_r}>=1.0),"[선별/보유]","[조정대기/경계]"))').alignment = AL_CENTER
    ws.cell(tot_r, 20, f"=ROUND(E{tot_r}*R{tot_r},0)").number_format = '+#,##0"만";-#,##0"만";0"만"'

    # Conditional Formatting on Verdict (S8:S21) and EV (Q8:R21)
    ws.conditional_formatting.add(f"S{start_row}:S{tot_r}", CellIsRule(operator="equal", formula=['"[적극/유지]"'], fill=FILL_GREEN, font=FONT_GREEN))
    ws.conditional_formatting.add(f"S{start_row}:S{tot_r}", CellIsRule(operator="equal", formula=['"[선별/보유]"'], fill=FILL_YELLOW, font=FONT_YELLOW))
    ws.conditional_formatting.add(f"S{start_row}:S{tot_r}", CellIsRule(operator="equal", formula=['"[조정대기/경계]"'], fill=FILL_RED, font=FONT_RED))
    ws.conditional_formatting.add(f"Q{start_row}:R{tot_r}", CellIsRule(operator="greaterThanOrEqual", formula=["0.15"], fill=FILL_GREEN, font=FONT_GREEN))
    ws.conditional_formatting.add(f"Q{start_row}:R{tot_r}", CellIsRule(operator="lessThan", formula=["0"], fill=FILL_RED, font=FONT_RED))

    # Add Bar Chart comparing EV vs TSR EV across all 13 stocks
    chart = BarChart()
    chart.type = "col"
    chart.grouping = "clustered"
    chart.title = "국내 PCB 13개 핵심 종목 기대수익률(EV) vs TSR EV (20/50/30 기준)"
    chart.y_axis.title = "기대수익률 (%)"
    chart.y_axis.number_format = "0%"
    chart.x_axis.title = "종목명 (CIO 순위순)"
    chart.style = 10
    data_ref = Reference(ws, min_col=17, max_col=18, min_row=7, max_row=end_row)
    cats_ref = Reference(ws, min_col=2, min_row=start_row, max_row=end_row)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    chart.width = 28
    chart.height = 11.5
    chart.legend.position = "t"
    ws.add_chart(chart, f"B{tot_r+2}")

    # Column widths
    widths = [5.5, 13.5, 8.5, 32, 11.5, 7.5, 11, 8.5, 11, 11, 11, 9.5, 9.5, 9.5, 9.5, 9.5, 12, 11.5, 15.5, 11.5]
    for col, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "E8"


def build_sheet2(wb):
    ws = wb.create_sheet("비교_전수제외_글로벌")
    ws.views.sheetView[0].showGridLines = True
    max_col = 11

    add_banner(
        ws, max_col,
        "국내 PCB 전수 조사 사전 제외 13개사 · 비제조 생태계 10사 · 글로벌 7대 벤치마크 비교",
        "KRX-DESC 전수 스캔 26개 제조사 중 핵심 13사 외 사전 제외 13개사 + 생태계/지주 10사 + 글로벌 7사(Fwd PER 중앙값 11.94배 실시간 수식 검증)",
    )

    # Section A: Pre-excluded 13 Korean PCB manufacturers
    r = 4
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=max_col)
    ws.cell(r, 1, "1. 사전 제외 · 함정 · 초소형 국내 PCB/FPCB/PBA 제조사 13개사 (2026-12-24 종가 · OpenDART 3Q26 확정)")
    style_range(ws, 1, max_col, r, fill=FILL_BANNER, font=FONT_SEC, align=AL_LEFT)
    ws.row_dimensions[r].height = 22

    r = 5
    hdrs1 = ["종목명", "코드", "세부 분류", "12/24 종가", "52W 고점대비", "시총(억)", "9M26 매출(억)", "9M26 OP(억)", "OPM(%)", "부채비율(%)", "사전 제외 핵심 근거"]
    for c, h in enumerate(hdrs1, 1):
        cell = ws.cell(r, c, h)
        cell.fill = FILL_HEADER; cell.font = FONT_HDR; cell.border = BORDER_HEADER; cell.alignment = AL_CENTER
    ws.row_dimensions[r].height = 24

    CORE_CODES = {x["code"] for x in model}
    excl = [x for x in univ["korean_pcb_manufacturers"] if x["code"] not in CORE_CODES]
    for idx, x in enumerate(excl):
        r += 1
        ws.row_dimensions[r].height = 27
        fill = FILL_WHITE if idx % 2 == 0 else FILL_ALT
        p = x.get("price") or {}
        f3 = x.get("fs_3q26") or {}
        vals = [
            x["name"], x["code"], x["group"],
            p.get("close") or 0,
            (p.get("from_52w_high_pct") or 0) / 100.0,
            x.get("krx_marcap_b") or 0,
            round((f3.get("rev") or 0) / 1e8, 1),
            round((f3.get("op") or 0) / 1e8, 1),
            (f3.get("opm_pct") or 0) / 100.0,
            (f3.get("debt_ratio_pct") or 0) / 100.0,
            EXCL_REASON.get(x["code"], ""),
        ]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(r, c, v)
            cell.fill = fill
            cell.font = FONT_DATA_BOLD if c == 1 else FONT_DATA
            cell.border = BORDER_DATA
            if c in (1, 3, 11): cell.alignment = AL_LEFT
            elif c == 2: cell.alignment = AL_CENTER
            else: cell.alignment = AL_RIGHT
        ws.cell(r, 4).number_format = FMT_KRW
        ws.cell(r, 5).number_format = FMT_PCT1
        ws.cell(r, 6).number_format = "#,##0.0"
        ws.cell(r, 7).number_format = "#,##0.0"
        ws.cell(r, 8).number_format = "+#,##0.0;-#,##0.0;0.0"
        ws.cell(r, 9).number_format = FMT_PCT1
        ws.cell(r, 10).number_format = FMT_PCT_PLAIN
        if vals[7] < 0:
            ws.cell(r, 8).fill = FILL_RED; ws.cell(r, 8).font = FONT_RED

    # Section B: Global 7 Benchmarks (with live MEDIAN / AVERAGE formulas!)
    r += 2
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=max_col)
    ws.cell(r, 1, "2. 글로벌 7대 PCB · 패키지기판 벤치마크 (횡단 멀티플 앵커 · 실시간 중앙값/평균 수식)")
    style_range(ws, 1, max_col, r, fill=FILL_BANNER, font=FONT_SEC, align=AL_LEFT)
    ws.row_dimensions[r].height = 22

    r += 1
    hdrs2 = ["티커", "기업명 / 주력", "통화", "최근 종가", "52W 고점대비", "YTD", "Fwd PER", "Trail PER", "PBR", "기준일", "국내 횡단 앵커 포지션"]
    for c, h in enumerate(hdrs2, 1):
        cell = ws.cell(r, c, h)
        cell.fill = FILL_HEADER; cell.font = FONT_HDR; cell.border = BORDER_HEADER; cell.alignment = AL_CENTER
    ws.row_dimensions[r].height = 24

    g_roles = {
        "4062.T": "글로벌 1위 FC-BGA 상단 (삼성전기 비교)",
        "3037.TW": "대형 ABF/AI MLB 기준 (대덕전자 비교)",
        "002916.SZ": "중국 대형 MLB/기판",
        "002463.SZ": "글로벌 7사 중앙값 앵커 (OPM 33.6%)",
        "3189.TW": "중위권 BT/ABF 기판 기준 (심텍·티엘비)",
        "8046.TW": "수익성 열위 ABF/BT 하단 기준",
        "TTMI": "미국 방산·AI MLB / Bear 하단 앵커",
    }
    g_start = r + 1
    for idx, g in enumerate(sorted(univ["global_benchmarks"], key=lambda z: -(z.get("forward_pe") or 0))):
        r += 1
        ws.row_dimensions[r].height = 27
        fill = FILL_WHITE if idx % 2 == 0 else FILL_ALT
        vals = [
            g["ticker"], g["label"], g.get("currency", ""),
            g.get("close") or 0,
            (g.get("from_52w_high_pct") or 0) / 100.0,
            (g.get("ytd_pct") or 0) / 100.0,
            round(g.get("forward_pe") or 0, 2),
            round(g.get("trailing_pe") or 0, 2),
            round(g.get("price_to_book") or 0, 2),
            g.get("last_date", ""),
            g_roles.get(g["ticker"], ""),
        ]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(r, c, v)
            cell.fill = fill; cell.font = FONT_DATA_BOLD if c in (1, 7) else FONT_DATA; cell.border = BORDER_DATA
            cell.alignment = AL_LEFT if c in (2, 11) else (AL_CENTER if c in (1, 3, 10) else AL_RIGHT)
        ws.cell(r, 4).number_format = "#,##0.00"
        ws.cell(r, 5).number_format = FMT_PCT1
        ws.cell(r, 6).number_format = FMT_PCT1
        ws.cell(r, 7).number_format = FMT_X
        ws.cell(r, 8).number_format = FMT_X
        ws.cell(r, 9).number_format = FMT_X
    g_end = r

    # Summary row: Median & Average
    r += 1
    ws.row_dimensions[r].height = 24
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    ws.cell(r, 1, "글로벌 7대 피어 중앙값 (MEDIAN) / 평균 (참고)")
    style_range(ws, 1, max_col, r, fill=FILL_TOTAL, font=FONT_DATA_BOLD, border=BORDER_TOTAL, align=AL_RIGHT)
    ws.cell(r, 1).alignment = AL_CENTER
    ws.cell(r, 5, f"=MEDIAN(E{g_start}:E{g_end})").number_format = FMT_PCT1
    ws.cell(r, 6, f"=MEDIAN(F{g_start}:F{g_end})").number_format = FMT_PCT1
    ws.cell(r, 7, f"=MEDIAN(G{g_start}:G{g_end})").number_format = FMT_X
    ws.cell(r, 8, f"=MEDIAN(H{g_start}:H{g_end})").number_format = FMT_X
    ws.cell(r, 9, f"=MEDIAN(I{g_start}:I{g_end})").number_format = FMT_X
    ws.cell(r, 10, f'=TEXT(AVERAGE(G{g_start}:G{g_end}),"0.00")&"x"').alignment = AL_CENTER
    ws.cell(r, 11, "← Fwd PER 평균 (중앙값 11.9x가 국내 횡단 정렬 기준선)").alignment = AL_LEFT

    # Section C: 10 Non-Manufacturing Ecosystem / Holding Peers
    r += 2
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=max_col)
    ws.cell(r, 1, "3. 비제조 생태계 · 지주사 · 장비 · 소재 비교 10개사 (2026-12-24 종가 · 9M26 OpenDART)")
    style_range(ws, 1, max_col, r, fill=FILL_BANNER, font=FONT_SEC, align=AL_LEFT)
    ws.row_dimensions[r].height = 22

    r += 1
    hdrs3 = ["종목명", "코드", "밸류체인 역할", "12/24 종가", "YTD", "시총(억)", "9M26 매출(억)", "9M26 OP(억)", "OPM(%)", "시장", "참고 메모"]
    for c, h in enumerate(hdrs3, 1):
        cell = ws.cell(r, c, h)
        cell.fill = FILL_HEADER; cell.font = FONT_HDR; cell.border = BORDER_HEADER; cell.alignment = AL_CENTER
    ws.row_dimensions[r].height = 24

    for idx, e in enumerate(univ["ecosystem_peers"]):
        r += 1
        ws.row_dimensions[r].height = 27
        fill = FILL_WHITE if idx % 2 == 0 else FILL_ALT
        vals = [
            e["name"], e["code"], e["role"],
            e.get("close") or 0, (e.get("ytd_pct") or 0) / 100.0,
            e.get("krx_marcap_b") or 0, e.get("rev_9m26_b") or 0, e.get("op_9m26_b") or 0,
            (e.get("opm_9m26") or 0) / 100.0, e.get("market", ""), "비제조(지주/소재/장비) — 제조사 본선 분리",
        ]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(r, c, v)
            cell.fill = fill; cell.font = FONT_DATA_BOLD if c == 1 else FONT_DATA; cell.border = BORDER_DATA
            cell.alignment = AL_LEFT if c in (1, 3, 11) else (AL_CENTER if c in (2, 10) else AL_RIGHT)
        ws.cell(r, 4).number_format = FMT_KRW
        ws.cell(r, 5).number_format = FMT_PCT1
        ws.cell(r, 6).number_format = "#,##0.0"
        ws.cell(r, 7).number_format = "#,##0.0"
        ws.cell(r, 8).number_format = "+#,##0.0;-#,##0.0;0.0"
        ws.cell(r, 9).number_format = FMT_PCT1

    widths = [14, 24, 28, 11, 11, 11, 12, 11, 10, 12, 46]
    for col, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "D6"


def build_sheet3(wb):
    ws = wb.create_sheet("확률민감도_비교")
    ws.views.sheetView[0].showGridLines = True
    max_col = 14

    add_banner(
        ws, max_col,
        "13개 핵심 PCB 종목 4가지 확률 체제 EV 민감도 · 역산 진입가(1.0 / 1.5 / 2.0배) · EV=0% Bear 손익분기점",
        "모든 수식은 1번 시트(PCB_핵심시뮬레이터) 입력값과 실시간 연동됨 | Bear 손익분기 주가는 -100% 이하 시 음수 방지(0원 하한) 클램프 적용",
    )

    ws.row_dimensions[3].height = 8
    hdrs = [
        "순위", "종목명", "현재가\n(연동)",
        "초보수\n10/50/40 EV", "기본 고정\n20/50/30 EV", "대칭\n25/50/25 EV", "낙관\n35/45/20 EV",
        "10/50/40\n통과 여부",
        "P(1.0배)\n최대진입가", "P(1.5배)\n권장진입가", "P(2.0배)\n보수진입가",
        "현재가 vs\nP(1.0) 괴리", "EV=0%\nBear 한계(%)", "EV=0%\nBear 한계주가",
    ]
    for c, h in enumerate(hdrs, 1):
        cell = ws.cell(4, c, h)
        cell.fill = FILL_HEADER; cell.font = FONT_HDR; cell.border = BORDER_HEADER; cell.alignment = AL_CENTER
    ws.row_dimensions[4].height = 30

    for i in range(len(model)):
        r = 5 + i
        s1_r = 8 + i
        ws.row_dimensions[r].height = 22
        fill = FILL_WHITE if i % 2 == 0 else FILL_ALT

        ws.cell(r, 1, f"=PCB_핵심시뮬레이터!A{s1_r}").alignment = AL_CENTER
        ws.cell(r, 2, f"=PCB_핵심시뮬레이터!B{s1_r}").alignment = AL_LEFT
        ws.cell(r, 3, f"=PCB_핵심시뮬레이터!G{s1_r}").alignment = AL_RIGHT

        # 4 probability regimes
        ws.cell(r, 4, f"=0.10*PCB_핵심시뮬레이터!L{s1_r}+0.50*PCB_핵심시뮬레이터!M{s1_r}+0.40*PCB_핵심시뮬레이터!N{s1_r}")
        ws.cell(r, 5, f"=PCB_핵심시뮬레이터!Q{s1_r}")
        ws.cell(r, 6, f"=0.25*PCB_핵심시뮬레이터!L{s1_r}+0.50*PCB_핵심시뮬레이터!M{s1_r}+0.25*PCB_핵심시뮬레이터!N{s1_r}")
        ws.cell(r, 7, f"=0.35*PCB_핵심시뮬레이터!L{s1_r}+0.45*PCB_핵심시뮬레이터!M{s1_r}+0.20*PCB_핵심시뮬레이터!N{s1_r}")
        ws.cell(r, 8, f'=IF(D{r}>=0.05,"[초보수 양호]",IF(D{r}>=0,"[초보수 방어]","[취약]"))')

        # P(1.0), P(1.5), P(2.0)
        ws.cell(r, 9, f"=(PCB_핵심시뮬레이터!J{s1_r}+1.0*PCB_핵심시뮬레이터!K{s1_r})/2.0")
        ws.cell(r, 10, f"=(PCB_핵심시뮬레이터!J{s1_r}+1.5*PCB_핵심시뮬레이터!K{s1_r})/2.5")
        ws.cell(r, 11, f"=(PCB_핵심시뮬레이터!J{s1_r}+2.0*PCB_핵심시뮬레이터!K{s1_r})/3.0")
        ws.cell(r, 12, f"=(I{r}-C{r})/C{r}")

        # EV=0% Bear limit using Sheet1 $D$5, $E$5, $F$5 absolute references!
        ws.cell(r, 13, f"=-(PCB_핵심시뮬레이터!$D$5*PCB_핵심시뮬레이터!L{s1_r}+PCB_핵심시뮬레이터!$E$5*PCB_핵심시뮬레이터!M{s1_r})/PCB_핵심시뮬레이터!$F$5")
        ws.cell(r, 14, f'=IF(M{r}<=-1,"0 (상방압도 · EV>0)",C{r}*(1+M{r}))')

        for c in range(1, max_col + 1):
            cell = ws.cell(r, c)
            cell.fill = fill
            cell.font = FONT_DATA_BOLD if c in (1, 2, 5, 8, 9) else FONT_DATA
            cell.border = BORDER_DATA
            if c >= 3 and c not in (8,):
                cell.alignment = AL_RIGHT
            elif c == 8:
                cell.alignment = AL_CENTER

        ws.cell(r, 3).number_format = FMT_KRW
        for c in [4, 5, 6, 7, 12, 13]:
            ws.cell(r, c).number_format = FMT_PCT1
        for c in [9, 10, 11, 14]:
            ws.cell(r, c).number_format = FMT_KRW

    end_r = 4 + len(model)
    ws.conditional_formatting.add(f"H5:H{end_r}", CellIsRule(operator="equal", formula=['"[초보수 양호]"'], fill=FILL_GREEN, font=FONT_GREEN))
    ws.conditional_formatting.add(f"H5:H{end_r}", CellIsRule(operator="equal", formula=['"[초보수 방어]"'], fill=FILL_YELLOW, font=FONT_YELLOW))
    ws.conditional_formatting.add(f"H5:H{end_r}", CellIsRule(operator="equal", formula=['"[취약]"'], fill=FILL_RED, font=FONT_RED))
    ws.conditional_formatting.add(f"D5:G{end_r}", CellIsRule(operator="lessThan", formula=["0"], fill=FILL_RED, font=FONT_RED))

    widths = [5.5, 13.5, 11, 12.5, 12.5, 12.5, 12.5, 13.5, 11.5, 11.5, 11.5, 11, 12.5, 16]
    for col, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "D5"


def build_sheet4(wb):
    ws = wb.create_sheet("규칙_산출근거")
    ws.views.sheetView[0].showGridLines = True
    max_col = 6

    add_banner(
        ws, max_col,
        "PCB 섹터 고정 규칙 · 독립 네온 포렌식 교정 내역 · 13개사 산출근거 및 1순위 Kill-Switch",
        "작성(13인 헬륨) · 포렌식 팩트체크(네온, 반려권) · 레드팀(네온, -30% 프리모템) · 최종 합본(네온 CIO) 4역할 분리 검증 완료",
    )

    r = 4
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=max_col)
    ws.cell(r, 1, "1. 고정 평가 규칙 및 독립 감사 핵심 반영 요약")
    style_range(ws, 1, max_col, r, fill=FILL_BANNER, font=FONT_SEC, align=AL_LEFT)
    ws.row_dimensions[r].height = 22

    rules = [
        ("기준일 · 투자기간", "2026-12-24 KRX 마감 종가 · 향후 12개월 (2026-12-25 ~ 2027-12-24) 통일"),
        ("확률 고정 규칙", "기본 Bull 20% / Base 50% / Bear 30% (Bull 상한 30%, Base+Bear >= 70%). 1차 공시·계약 확정 없이 임의 상향 금지"),
        ("글로벌 횡단 앵커", "글로벌 7대 PCB 피어 12/24~25 Fwd PER 중앙값 11.94x (이비덴 17.7x · 유니마이크론 12.9x · 호사전자 11.9x · 킨서스 10.8x · 난야 8.6x · TTMI 8.2x)"),
        ("독립 팩트체커 반려 재작업", "LG이노텍(광학 83% Base 13.0x → 10.5x 강등), 코리아써키트(자회사 적자·우선주 375만주 분모 Base 13.5x → 11.0x 강등) + OpenDART 1원 단위 7대 BS/CB 교정"),
        ("독립 레드팀 프리모템 통합", "국내 9사 2026 신규 증설 약 14.2~15.3조 동시 완공(27.12~28.09) → 2Q27~3Q27 Forward Peak-Out 선반영, 파생부채·OCF 적자·계열사 지원 리스크 Bear 반영"),
        ("자동 판정 기준", "[적극/유지]: EV >= +15.0% AND Base R/R >= 1.30x | [선별/보유]: EV >= +5.0% AND Base R/R >= 1.00x | 그 미만: [조정대기/경계]"),
    ]
    for idx, (k, v) in enumerate(rules):
        r += 1
        ws.row_dimensions[r].height = 28
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        ws.cell(r, 1, k)
        style_range(ws, 1, 2, r, fill=FILL_ALT, font=FONT_DATA_BOLD, border=BORDER_DATA, align=AL_LEFT)
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=max_col)
        ws.cell(r, 3, v)
        style_range(ws, 3, max_col, r, fill=FILL_WHITE, font=FONT_DATA, border=BORDER_DATA, align=AL_LEFT)

    r += 2
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=max_col)
    ws.cell(r, 1, "2. 핵심 13개 종목별 밸류에이션 공식 · 독립 감사 판정 · 레드팀 Bear 근거 · 1순위 Kill-Switch")
    style_range(ws, 1, max_col, r, fill=FILL_BANNER, font=FONT_SEC, align=AL_LEFT)
    ws.row_dimensions[r].height = 22

    r += 1
    hdrs = ["순위", "종목명", "독립 팩트체크 판정", "Base 목표가 산출 공식", "레드팀 통합 Bear 하단 근거", "1순위 Kill-Switch (즉각 대응 임계선)"]
    for c, h in enumerate(hdrs, 1):
        cell = ws.cell(r, c, h)
        cell.fill = FILL_HEADER; cell.font = FONT_HDR; cell.border = BORDER_HEADER; cell.alignment = AL_CENTER
    ws.row_dimensions[r].height = 24

    for idx, x in enumerate(model):
        r += 1
        ws.row_dimensions[r].height = 44
        fill = FILL_WHITE if idx % 2 == 0 else FILL_ALT
        vals = [x["rank"], f"{x['name']} ({x['code']})", x["audit"], x["formula_note"], x["rt_bear_note"], x["ks"]]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(r, c, v)
            cell.fill = fill; cell.font = FONT_DATA_BOLD if c in (1, 2) else FONT_DATA; cell.border = BORDER_DATA
            cell.alignment = AL_CENTER if c == 1 else AL_LEFT

    widths = [6.5, 17, 30, 38, 42, 42]
    for col, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "C13"


def main():
    wb = openpyxl.Workbook()
    build_sheet1(wb)
    build_sheet2(wb)
    build_sheet3(wb)
    build_sheet4(wb)
    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_PATH)
    print(f"Saved Excel Simulator: {OUT_PATH} ({OUT_PATH.stat().st_size:,} bytes)")


if __name__ == "__main__":
    main()
