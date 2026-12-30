#!/usr/bin/env python3
"""
전력기기 · 미국 전력망 45개사 전수 스크리닝 · 핵심 20개사
12개월 시나리오(Bull/Base/Bear) 손익비 · EV · 베이지안 · 1/4 켈리 · 20x20 상관관계
실시간 수식 연동 7시트 엑셀 시뮬레이터 생성기 (v2).

- 출력: 리서치/섹터분석/전력기기/전력기기_시나리오_손익비_시뮬레이터.xlsx
- 기준: KR/JP 2026-12-29 · US/EU/CH 2026-12-28 확정 종가 · 통일 20/50/30
- 파란 글씨 / 연노란 배경 입력칸 수정 시 7개 시트 전체 즉시 재계산
"""

import argparse
import json
from pathlib import Path

import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parents[2]
DEFAULT_SCRATCH = Path("/Users/jeongwoo/.gemini/antigravity-cli/brain/25c4b1f4-31ff-49e2-9430-fb8a31b46cfa/scratch")
OUT_PATH = ROOT / "리서치/섹터분석/전력기기/전력기기_시나리오_손익비_시뮬레이터.xlsx"

FONT_NAME = "Apple SD Gothic Neo"
NAVY = "1E293B"
BLUE_HEADER = "1E3A8A"
SUB_HEADER = "334155"
ACCENT_BLUE = "DBEAFE"
INPUT_BG = "FFFBEB"
INPUT_FONT = "1D4ED8"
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
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")
FILL_TOTAL = PatternFill("solid", fgColor=TOTAL_BG)
FILL_BANNER = PatternFill("solid", fgColor=ACCENT_BLUE)
FILL_GREEN = PatternFill("solid", fgColor=GREEN_BG)
FILL_YELLOW = PatternFill("solid", fgColor=YELLOW_BG)
FILL_RED = PatternFill("solid", fgColor=RED_BG)

FONT_TITLE = Font(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
FONT_SUBTITLE = Font(name=FONT_NAME, size=9.5, color=NAVY)
FONT_SEC = Font(name=FONT_NAME, size=11, bold=True, color=BLUE_HEADER)
FONT_HDR = Font(name=FONT_NAME, size=9, bold=True, color="FFFFFF")
FONT_DATA = Font(name=FONT_NAME, size=9, color="0F172A")
FONT_DATA_BOLD = Font(name=FONT_NAME, size=9, bold=True, color="0F172A")
FONT_INPUT = Font(name=FONT_NAME, size=9, bold=True, color=INPUT_FONT)
FONT_GREEN = Font(name=FONT_NAME, size=9, bold=True, color=GREEN_FG)
FONT_YELLOW = Font(name=FONT_NAME, size=9, bold=True, color=YELLOW_FG)
FONT_RED = Font(name=FONT_NAME, size=9, bold=True, color=RED_FG)

AL_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
AL_RIGHT = Alignment(horizontal="right", vertical="center", wrap_text=True)


def style_banner(ws, max_col, title, subtitle):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = FONT_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = FONT_SUBTITLE
    c2.fill = FILL_BANNER
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20


def set_hdr_row(ws, row, headers, widths=None, height=28):
    for i, h in enumerate(headers, 1):
        c = ws.cell(row, i, h)
        c.font = FONT_HDR
        c.fill = FILL_HEADER
        c.alignment = AL_CENTER
        c.border = BORDER_HEADER
        if widths and i - 1 < len(widths):
            ws.column_dimensions[get_column_letter(i)].width = widths[i - 1]
    ws.row_dimensions[row].height = height


def fmt_num(ccy):
    if ccy in ("KRW", "JPY"):
        return "#,##0"
    return "#,##0.00"


def main():
    parser = argparse.ArgumentParser(description="Build 7-sheet Power sector Excel simulator (v2)")
    parser.add_argument("--data-dir", type=Path, default=DEFAULT_SCRATCH, help="Directory with power_quant_20.json and power_market_snapshot_v2.json")
    parser.add_argument("--out", type=Path, default=OUT_PATH, help="Output .xlsx path")
    args = parser.parse_args()

    quant = json.loads((args.data_dir / "power_quant_20.json").read_text(encoding="utf-8"))
    mkt = json.loads((args.data_dir / "power_market_snapshot_v2.json").read_text(encoding="utf-8"))
    items = quant["items"]
    pair_corr = quant["pairwise_corr"]
    macro = mkt["macro"]
    fx = macro["fx_krw"]
    n_core = len(items)

    wb = openpyxl.Workbook()

    # ============================================================
    # SHEET 1: 전력기기_시뮬레이터 (핵심 20개사)
    # ============================================================
    ws1 = wb.active
    ws1.title = "전력기기_시뮬레이터"
    ws1.views.sheetView[0].showGridLines = False
    style_banner(
        ws1, 18,
        "전력기기 · 미국 전력망 핵심 20개사 시나리오 손익비 시뮬레이터 (2026-12-30 정본 v2)",
        "기준: KR/JP 2026-12-29 · US/EU/CH 2026-12-28 확정 종가 | 통일 확률 Bull 20% / Base 50% / Bear 30% | 노란 입력칸 수정 시 전 시트 자동 재계산",
    )

    ctrl = [
        ("A4:C4", "공통 시나리오 확률 (합계=100%)"),
        ("D4:D4", "Bull 확률"), ("E4:E4", "Base 확률"), ("F4:F4", "Bear 확률"), ("G4:G4", "합계 검증"),
        ("H4:H4", "미 10Y(%)"), ("I4:I4", "USD/KRW"), ("J4:J4", "EUR/KRW"), ("K4:K4", "기준일"),
    ]
    for rng, lbl in ctrl:
        ws1.merge_cells(rng)
        sc = ws1[rng.split(":")[0]]
        sc.value = lbl
        sc.font = FONT_HDR
        sc.fill = FILL_SUB
        sc.alignment = AL_CENTER
        sc.border = BORDER_HEADER
    ws1.merge_cells("A5:C5")
    ws1["A5"] = "※ D5:F5 수정 시 전 20종목 자동 반영"
    ws1["A5"].font = FONT_DATA
    ws1["A5"].fill = FILL_ALT
    ws1["A5"].alignment = AL_CENTER
    ws1["A5"].border = BORDER_DATA
    for col, val, nf in [(4, 0.20, "0%"), (5, 0.50, "0%"), (6, 0.30, "0%")]:
        c = ws1.cell(5, col, val)
        c.font = FONT_INPUT
        c.fill = FILL_INPUT
        c.number_format = nf
        c.alignment = AL_CENTER
        c.border = BORDER_DATA
    cg = ws1.cell(5, 7, "=SUM(D5:F5)")
    cg.font = FONT_DATA_BOLD
    cg.fill = FILL_GREEN
    cg.number_format = "0%"
    cg.alignment = AL_CENTER
    cg.border = BORDER_DATA
    for col, val, nf in [(8, macro.get("us10y_pct", 5.064), "0.000"), (9, fx.get("USD", 1337.14), "#,##0.0"), (10, fx.get("EUR", 1426.75), "#,##0.0")]:
        c = ws1.cell(5, col, val)
        c.font = FONT_INPUT
        c.fill = FILL_INPUT
        c.number_format = nf
        c.alignment = AL_CENTER
        c.border = BORDER_DATA
    ck = ws1.cell(5, 11, "2026-12-29")
    ck.font = FONT_DATA_BOLD
    ck.fill = FILL_ALT
    ck.alignment = AL_CENTER
    ck.border = BORDER_DATA
    ws1.row_dimensions[4].height = 20
    ws1.row_dimensions[5].height = 22
    ws1.row_dimensions[6].height = 8

    hdr1 = [
        "종목명", "코드", "통화", "현재가\n(입력)", "세부분야", "4군·해자",
        "배당률\n(입력)", "Bear\n(30%)", "Base\n(50%)", "Bull\n(20%)",
        "Bear %", "Base %", "Bull %", "Base\n손익비", "기대수익률\n(EV)", "TSR EV\n(배당포함)", "1.0배 진입가\nP(1.0)", "자동 판정",
    ]
    w1 = [19, 11, 6, 12, 15, 18, 8, 11, 11, 11, 12, 9, 9, 9, 10, 10, 12, 15]
    set_hdr_row(ws1, 8, hdr1, w1, height=30)

    r_start = 9
    for idx, it in enumerate(items):
        r = r_start + idx
        fill_bg = FILL_WHITE if idx % 2 == 0 else FILL_ALT
        nf_p = fmt_num(it["currency"])
        name_lbl = f"{it['name']}*" if it.get("is_new") else it["name"]
        ws1.cell(r, 1, name_lbl).font = FONT_DATA_BOLD
        ws1.cell(r, 2, it["code"]).font = FONT_DATA
        ws1.cell(r, 3, it["currency"]).font = FONT_DATA
        c_px = ws1.cell(r, 4, it["price"])
        c_px.font = FONT_INPUT
        c_px.fill = FILL_INPUT
        c_px.number_format = nf_p
        ws1.cell(r, 5, it["sub_sector"]).font = FONT_DATA
        ws1.cell(r, 6, f"{it['group4'].split('·')[0].strip()} · {it['moat']}").font = FONT_DATA
        c_div = ws1.cell(r, 7, it["div_yield"])
        c_div.font = FONT_INPUT
        c_div.fill = FILL_INPUT
        c_div.number_format = "0.00%"
        c_br = ws1.cell(r, 8, it["bear"])
        c_br.font = FONT_INPUT
        c_br.fill = FILL_INPUT
        c_br.number_format = nf_p
        c_bs = ws1.cell(r, 9, it["base"])
        c_bs.font = FONT_INPUT
        c_bs.fill = FILL_INPUT
        c_bs.number_format = nf_p
        c_bl = ws1.cell(r, 10, it["bull"])
        c_bl.font = FONT_INPUT
        c_bl.fill = FILL_INPUT
        c_bl.number_format = nf_p

        ws1.cell(r, 11, f"=IF(D{r}>0,H{r}/D{r}-1,0)").number_format = "+0.0%;-0.0%;0.0%"
        ws1.cell(r, 12, f"=IF(D{r}>0,I{r}/D{r}-1,0)").number_format = "+0.0%;-0.0%;0.0%"
        ws1.cell(r, 13, f"=IF(D{r}>0,J{r}/D{r}-1,0)").number_format = "+0.0%;-0.0%;0.0%"
        ws1.cell(r, 14, f'=IF(K{r}<0,L{r}/ABS(K{r}),99)').number_format = '0.00"x"'
        ws1.cell(r, 15, f"=$D$5*M{r}+$E$5*L{r}+$F$5*K{r}").number_format = "+0.0%;-0.0%;0.0%"
        ws1.cell(r, 16, f"=O{r}+G{r}").number_format = "+0.0%;-0.0%;0.0%"
        ws1.cell(r, 17, f"=(I{r}+H{r})/2").number_format = nf_p
        ws1.cell(r, 18, f'=IF(ABS($G$5-1)>0.001,"[확률확인]",IF(AND(O{r}>=0.15,N{r}>=1.3),"[적극/유지]",IF(AND(O{r}>=0.05,N{r}>=1.0),"[선별/보유]","[조정대기/경계]")))')

        for col in range(1, 19):
            cc = ws1.cell(r, col)
            cc.border = BORDER_DATA
            if col not in (4, 7, 8, 9, 10):
                cc.fill = fill_bg
                if col != 1:
                    cc.font = FONT_DATA
            if col in (1, 5, 6):
                cc.alignment = AL_LEFT
            elif col in (2, 3, 18):
                cc.alignment = AL_CENTER
            else:
                cc.alignment = AL_RIGHT
        ws1.row_dimensions[r].height = 20

    r_end = r_start + n_core - 1
    ws1.conditional_formatting.add(f"R{r_start}:R{r_end}", CellIsRule(operator="equal", formula=['"[적극/유지]"'], fill=FILL_GREEN, font=FONT_GREEN))
    ws1.conditional_formatting.add(f"R{r_start}:R{r_end}", CellIsRule(operator="equal", formula=['"[선별/보유]"'], fill=FILL_YELLOW, font=FONT_YELLOW))
    ws1.conditional_formatting.add(f"R{r_start}:R{r_end}", CellIsRule(operator="equal", formula=['"[조정대기/경계]"'], fill=FILL_RED, font=FONT_RED))
    ws1.conditional_formatting.add(f"O{r_start}:O{r_end}", CellIsRule(operator="greaterThanOrEqual", formula=["0.10"], fill=FILL_GREEN, font=FONT_GREEN))
    ws1.conditional_formatting.add(f"O{r_start}:O{r_end}", CellIsRule(operator="lessThan", formula=["0"], fill=FILL_RED, font=FONT_RED))

    rs = r_end + 1
    ws1.cell(rs, 1, "핵심 20개사 평균 (*신규 4사)").font = FONT_DATA_BOLD
    for col in range(1, 19):
        ws1.cell(rs, col).fill = FILL_TOTAL
        ws1.cell(rs, col).border = BORDER_TOTAL
    ws1.cell(rs, 14, f"=AVERAGE(N{r_start}:N{r_end})").number_format = '0.00"x"'
    ws1.cell(rs, 15, f"=AVERAGE(O{r_start}:O{r_end})").number_format = "+0.0%;-0.0%;0.0%"
    ws1.cell(rs, 16, f"=AVERAGE(P{r_start}:P{r_end})").number_format = "+0.0%;-0.0%;0.0%"
    ws1.cell(rs, 18, f'=COUNTIF(N{r_start}:N{r_end},">=1")&"개 통과"').alignment = AL_CENTER
    for c_idx in (14, 15, 16, 18):
        ws1.cell(rs, c_idx).font = FONT_DATA_BOLD

    ch = BarChart()
    ch.type = "col"
    ch.title = "핵심 20개사 기대수익률(EV) vs TSR EV (20/50/30)"
    ch.y_axis.title = "수익률"
    ch.y_axis.number_format = "0%"
    ch.style = 10
    ch.width = 28
    ch.height = 10.5
    data_ref = Reference(ws1, min_col=15, max_col=16, min_row=8, max_row=r_end)
    cats = Reference(ws1, min_col=1, min_row=r_start, max_row=r_end)
    ch.add_data(data_ref, titles_from_data=True)
    ch.set_categories(cats)
    ws1.add_chart(ch, f"A{rs + 2}")

    # ============================================================
    # SHEET 2: 비교_관찰종목 (관찰 10 + 사전제외/벤치 15 = 25개사)
    # ============================================================
    ws2 = wb.create_sheet("비교_관찰종목")
    ws2.views.sheetView[0].showGridLines = False
    style_banner(
        ws2, 10,
        "전력기기 관찰 10개사 · 사전제외/벤치마크 15개사 전수 원장 (총 25개사)",
        "핵심 20개사 + 본 시트 25개사 = 국내 23사 + 해외 22사 = 전수 45개사 (중복 0건 · 전력기기_기업_풀.md v1.2 일치)",
    )
    set_hdr_row(
        ws2, 4,
        ["구분", "종목명", "코드", "지역", "세부분야", "통화", "기준가", "1M %", "52W 낙폭", "시총(조 원)"],
        [14, 24, 11, 7, 17, 7, 12, 9, 10, 11],
    )
    others = [r for r in mkt["rows"] if r["tier"] != "core"]
    for i, r_data in enumerate(others):
        rr = 5 + i
        grp = "경계/관찰" if r_data["tier"] == "watch" else "사전제외/벤치"
        vals = [
            grp, r_data["name"], r_data["code"], r_data["region"], r_data["sub_sector"], r_data["currency"],
            r_data["close"], (r_data["ret_1m_pct"] or 0.0) / 100.0, (r_data["dd_52w_pct"] or 0.0) / 100.0,
            r_data["mcap_krw_jo"],
        ]
        for ci, v in enumerate(vals, 1):
            c = ws2.cell(rr, ci, v)
            c.border = BORDER_DATA
            c.font = FONT_DATA_BOLD if ci == 2 else FONT_DATA
            c.fill = FILL_YELLOW if (grp == "경계/관찰" and ci == 1) else (FILL_WHITE if i % 2 == 0 else FILL_ALT)
            c.alignment = AL_CENTER if ci in (1, 3, 4, 6) else (AL_LEFT if ci in (2, 5) else AL_RIGHT)
            if ci == 7:
                c.number_format = fmt_num(r_data["currency"])
            elif ci in (8, 9):
                c.number_format = "+0.0%;-0.0%;0.0%"
            elif ci == 10:
                c.number_format = "#,##0.00"
        ws2.row_dimensions[rr].height = 19

    # ============================================================
    # SHEET 3: 확률민감도_비교 (4대 체제 EV + P1.0/1.5/2.0 + EV=0 Bear)
    # ============================================================
    ws3 = wb.create_sheet("확률민감도_비교")
    ws3.views.sheetView[0].showGridLines = False
    style_banner(
        ws3, 12,
        "4대 확률 체제 EV 민감도 & 역산 진입가 (P1.0 / P1.5 / P2.0) · 손익분기 Bear",
        "모든 셀은 '전력기기_시뮬레이터' 시트 참조 실시간 수식임",
    )
    set_hdr_row(
        ws3, 4,
        ["종목명", "통화", "보수체제\n(10/50/40)", "중립기준\n(20/50/30)", "우호체제\n(25/50/25)", "강세체제\n(35/45/20)",
         "1.0배\n진입가", "1.0배\n괴리%", "1.5배\n진입가", "2.0배\n진입가", "EV=0% 최대허용\nBear%(Bull20%)", "현재가 위치\n(Bear~Bull%)"],
        [19, 6, 11, 11, 11, 11, 12, 9, 12, 12, 14, 13],
    )
    s = "전력기기_시뮬레이터"
    for idx, it in enumerate(items):
        sr = 9 + idx
        r = 5 + idx
        nf_p = fmt_num(it["currency"])
        ws3.cell(r, 1, f"='{s}'!A{sr}").font = FONT_DATA_BOLD
        ws3.cell(r, 2, f"='{s}'!C{sr}").font = FONT_DATA
        ws3.cell(r, 3, f"=0.10*'{s}'!M{sr}+0.50*'{s}'!L{sr}+0.40*'{s}'!K{sr}").number_format = "+0.0%;-0.0%;0.0%"
        ws3.cell(r, 4, f"=0.20*'{s}'!M{sr}+0.50*'{s}'!L{sr}+0.30*'{s}'!K{sr}").number_format = "+0.0%;-0.0%;0.0%"
        ws3.cell(r, 5, f"=0.25*'{s}'!M{sr}+0.50*'{s}'!L{sr}+0.25*'{s}'!K{sr}").number_format = "+0.0%;-0.0%;0.0%"
        ws3.cell(r, 6, f"=0.35*'{s}'!M{sr}+0.45*'{s}'!L{sr}+0.20*'{s}'!K{sr}").number_format = "+0.0%;-0.0%;0.0%"
        ws3.cell(r, 7, f"=('{s}'!I{sr}+1.0*'{s}'!H{sr})/2.0").number_format = nf_p
        ws3.cell(r, 8, f"=IF(G{r}>0,'{s}'!D{sr}/G{r}-1,0)").number_format = "+0.0%;-0.0%;0.0%"
        ws3.cell(r, 9, f"=('{s}'!I{sr}+1.5*'{s}'!H{sr})/2.5").number_format = nf_p
        ws3.cell(r, 10, f"=('{s}'!I{sr}+2.0*'{s}'!H{sr})/3.0").number_format = nf_p
        ws3.cell(r, 11, f"=IF('{s}'!I{sr}<>'{s}'!H{sr},('{s}'!$D$5*'{s}'!J{sr}+(1-'{s}'!$D$5)*'{s}'!I{sr}-'{s}'!D{sr})/('{s}'!I{sr}-'{s}'!H{sr}),0)").number_format = "0.0%"
        ws3.cell(r, 12, f"=IF('{s}'!J{sr}<>'{s}'!H{sr},('{s}'!D{sr}-'{s}'!H{sr})/('{s}'!J{sr}-'{s}'!H{sr}),0)").number_format = "0.0%"
        for col in range(1, 13):
            cc = ws3.cell(r, col)
            cc.border = BORDER_DATA
            cc.fill = FILL_WHITE if idx % 2 == 0 else FILL_ALT
            if col != 1:
                cc.font = FONT_DATA
            cc.alignment = AL_LEFT if col == 1 else (AL_CENTER if col == 2 else AL_RIGHT)
        ws3.row_dimensions[r].height = 19

    # ============================================================
    # SHEET 4: 확률엔진_내재확률_기저율
    # ============================================================
    ws4 = wb.create_sheet("확률엔진_내재확률_기저율")
    ws4.views.sheetView[0].showGridLines = False
    style_banner(
        ws4, 15,
        "확률 엔진 ①: 시장 내재확률 역산 & 5대 객관 기저율 스코어카드 (-1 ~ +1)",
        "노란 5팩터 점수 수정 시 점수당 2%p가 Bear↔Bull로 이전되며 Prior EV · 확률 엣지(Edge) 즉시 재계산",
    )
    set_hdr_row(
        ws4, 4,
        ["종목명", "F1\n재무체력", "F2\n수주/SD", "F3\n주가과열", "F4\n거버/규제", "F5\n경쟁우위",
         "합계", "Prior\nBull", "Prior\nBase", "Prior\nBear", "Anchor\nEV", "Prior\nEV",
         "Max\nBear%", "Edge\n(%p)", "Type\n분류"],
        [19, 8, 8, 8, 8, 8, 7, 8, 8, 8, 10, 10, 9, 9, 13],
    )
    for idx, it in enumerate(items):
        sr = 9 + idx
        r = 5 + idx
        sc = it["prior_scores"]
        ws4.cell(r, 1, f"='{s}'!A{sr}").font = FONT_DATA_BOLD
        for fi in range(5):
            cf = ws4.cell(r, 2 + fi, sc[fi])
            cf.font = FONT_INPUT
            cf.fill = FILL_INPUT
            cf.number_format = "+0;-0;0"
            cf.alignment = AL_CENTER
        ws4.cell(r, 7, f"=SUM(B{r}:F{r})").number_format = "+0;-0;0"
        ws4.cell(r, 8, f"=MAX(0.1,MIN(0.3,'{s}'!$D$5+MAX(-0.1,MIN(0.1,G{r}*0.02))))").number_format = "0%"
        ws4.cell(r, 10, f"=MAX(0.1,MIN(0.4,'{s}'!$F$5-MAX(-0.1,MIN(0.1,G{r}*0.02))))").number_format = "0%"
        ws4.cell(r, 9, f"=1-H{r}-J{r}").number_format = "0%"
        ws4.cell(r, 11, f"='{s}'!O{sr}").number_format = "+0.0%;-0.0%;0.0%"
        ws4.cell(r, 12, f"=H{r}*'{s}'!M{sr}+I{r}*'{s}'!L{sr}+J{r}*'{s}'!K{sr}").number_format = "+0.0%;-0.0%;0.0%"
        ws4.cell(r, 13, f"='확률민감도_비교'!K{r}").number_format = "0.0%"
        ws4.cell(r, 14, f"=(M{r}-J{r})*100").number_format = "+0.0;-0.0;0.0"
        ws4.cell(r, 15, f'=IF(L{r}>=0.05,"Type A 후보",IF(K{r}>=-0.05,"Type B 대기","Type C 회피"))')
        for col in range(1, 16):
            cc = ws4.cell(r, col)
            cc.border = BORDER_DATA
            if col not in (2, 3, 4, 5, 6):
                cc.fill = FILL_WHITE if idx % 2 == 0 else FILL_ALT
                if col != 1:
                    cc.font = FONT_DATA
            if col == 1:
                cc.alignment = AL_LEFT
            elif col in (7, 15):
                cc.alignment = AL_CENTER
            elif col not in (2, 3, 4, 5, 6):
                cc.alignment = AL_RIGHT
        ws4.row_dimensions[r].height = 19

    # ============================================================
    # SHEET 5: 베이지안_업데이터
    # ============================================================
    ws5 = wb.create_sheet("베이지안_업데이터")
    ws5.views.sheetView[0].showGridLines = False
    style_banner(
        ws5, 13,
        "확률 엔진 ②: 3시나리오 베이지안 실시간 업데이터 (드롭다운: 대기 / 발생)",
        "신호 우도비 가정: 호재(1.9/1.15/0.35) · 1차경계(0.45/0.85/2.0) · Kill-Switch(0.1/0.25/4.5) | 중첩 시 철회 우선",
    )
    set_hdr_row(
        ws5, 4,
        ["종목명", "호재신호\n(선택)", "1차경계\n(선택)", "Kill-Switch\n(선택)",
         "Prior\nBull", "Prior\nBase", "Prior\nBear",
         "Post\nBull", "Post\nBase", "Post\nBear", "ΔBear\n(%p)", "Post EV\n(현가)", "행동 판정"],
        [19, 11, 11, 12, 8, 8, 8, 8, 8, 8, 9, 10, 15],
    )
    dv = DataValidation(type="list", formula1='"대기,발생"', allow_blank=False)
    ws5.add_data_validation(dv)
    for idx, it in enumerate(items):
        sr = 9 + idx
        r = 5 + idx
        ws5.cell(r, 1, f"='{s}'!A{sr}").font = FONT_DATA_BOLD
        for ci in (2, 3, 4):
            cd = ws5.cell(r, ci, "대기")
            cd.font = FONT_INPUT
            cd.fill = FILL_INPUT
            cd.alignment = AL_CENTER
            dv.add(cd)
        ws5.cell(r, 5, f"='확률엔진_내재확률_기저율'!H{r}").number_format = "0%"
        ws5.cell(r, 6, f"='확률엔진_내재확률_기저율'!I{r}").number_format = "0%"
        ws5.cell(r, 7, f"='확률엔진_내재확률_기저율'!J{r}").number_format = "0%"
        lb = f'(IF(B{r}="발생",1.9,1)*IF(C{r}="발생",0.45,1)*IF(D{r}="발생",0.1,1))'
        lm = f'(IF(B{r}="발생",1.15,1)*IF(C{r}="발생",0.85,1)*IF(D{r}="발생",0.25,1))'
        ld = f'(IF(B{r}="발생",0.35,1)*IF(C{r}="발생",2.0,1)*IF(D{r}="발생",4.5,1))'
        denom = f"(E{r}*{lb}+F{r}*{lm}+G{r}*{ld})"
        ws5.cell(r, 8, f"=(E{r}*{lb})/{denom}").number_format = "0.0%"
        ws5.cell(r, 9, f"=(F{r}*{lm})/{denom}").number_format = "0.0%"
        ws5.cell(r, 10, f"=(G{r}*{ld})/{denom}").number_format = "0.0%"
        ws5.cell(r, 11, f"=(J{r}-G{r})*100").number_format = "+0.0;-0.0;0.0"
        ws5.cell(r, 12, f"=H{r}*'{s}'!M{sr}+I{r}*'{s}'!L{sr}+J{r}*'{s}'!K{sr}").number_format = "+0.0%;-0.0%;0.0%"
        ws5.cell(r, 13, f'=IF(D{r}="발생","[전량철회/금지]",IF(C{r}="발생","[절반축소/경계]",IF(AND(B{r}="발생",L{r}>=0.05),"[분할진입검토]","[대기/관망]")))')
        for col in range(1, 14):
            cc = ws5.cell(r, col)
            cc.border = BORDER_DATA
            if col not in (2, 3, 4):
                cc.fill = FILL_WHITE if idx % 2 == 0 else FILL_ALT
                if col != 1:
                    cc.font = FONT_DATA
            cc.alignment = AL_LEFT if col == 1 else (AL_CENTER if col in (2, 3, 4, 13) else AL_RIGHT)
        ws5.row_dimensions[r].height = 19
    last_r5 = 4 + n_core
    ws5.conditional_formatting.add(f"M5:M{last_r5}", CellIsRule(operator="equal", formula=['"[전량철회/금지]"'], fill=FILL_RED, font=FONT_RED))
    ws5.conditional_formatting.add(f"M5:M{last_r5}", CellIsRule(operator="equal", formula=['"[분할진입검토]"'], fill=FILL_GREEN, font=FONT_GREEN))

    # ============================================================
    # SHEET 6: 켈리비중_상관관계 (20x20 히트맵 + N_eff=2.11)
    # ============================================================
    ws6 = wb.create_sheet("켈리비중_상관관계")
    ws6.views.sheetView[0].showGridLines = False
    style_banner(
        ws6, 21,
        "확률 엔진 ③: 1/4 켈리 · 2.5% 손실캡 · 보유6종 실측 상관 페널티 & 20×20 히트맵",
        "보유 포트(SSOT 12/28): 삼성전자40% · SK하이닉스29% · HANARO8% · CJ3% · 삼성물산3% · HDC3% + 현금14% (2Y 주간 원화 환산)",
    )
    lbls6 = [(1, "총계좌금(원)"), (3, "켈리배율"), (5, "최대손실캡"), (7, "단일상한"), (9, "섹터상한"), (11, "핵심20 N_eff"), (13, "기존16 N_eff")]
    vals6 = [
        (2, 100000000, "#,##0"), (4, 0.25, "0.00"), (6, 0.025, "0.0%"), (8, 0.10, "0.0%"),
        (10, 0.18, "0.0%"), (12, quant["n_eff_all20"], "0.00"), (14, quant["n_eff_all16"], "0.00"),
    ]
    for c, t in lbls6:
        cc = ws6.cell(4, c, t)
        cc.font = FONT_HDR
        cc.fill = FILL_SUB
        cc.alignment = AL_CENTER
        cc.border = BORDER_HEADER
    for c, v, nf in vals6:
        cc = ws6.cell(4, c, v)
        cc.number_format = nf
        cc.alignment = AL_CENTER
        cc.border = BORDER_DATA
        cc.font = FONT_DATA_BOLD if c in (12, 14) else FONT_INPUT
        cc.fill = FILL_TOTAL if c in (12, 14) else FILL_INPUT
    ws6.row_dimensions[4].height = 22

    set_hdr_row(
        ws6, 6,
        ["종목명", "보유포트\nr_port", "동일가중\nr_eq", "연변동성", "상관계수\n패널티",
         "현가\n1/4켈리", "손실캡\n2.5%", "현가 권장\n비중(%)", "권장 금액\n(원)",
         "P(1.0)시\n권장(%)", "P(1.5)시\n권장(%)", "삼전 상관", "SKH 상관", "CJ 상관", "물산 상관", "HDC 상관", "분산 판정"],
        [18, 14, 9, 9, 9, 9, 9, 10, 13, 9, 9, 8, 8, 8, 8, 8, 14],
    )
    for idx, it in enumerate(items):
        sr = 9 + idx
        pr = 5 + idx
        r = 7 + idx
        ws6.cell(r, 1, f"='{s}'!A{sr}").font = FONT_DATA_BOLD
        ws6.cell(r, 2, it["corr_port_act"]).number_format = "+0.000;-0.000;0.000"
        ws6.cell(r, 3, it["corr_port_eq"]).number_format = "+0.000;-0.000;0.000"
        ws6.cell(r, 4, it["ann_vol_pct"] / 100.0).number_format = "0.0%"
        ws6.cell(r, 5, f"=IF(B{r}<0,1,IF(B{r}<=0.2,0.9,IF(B{r}<=0.3,0.8,0.65)))").number_format = '0.00"x"'
        er2 = f"('확률엔진_내재확률_기저율'!H{pr}*'{s}'!M{sr}^2+'확률엔진_내재확률_기저율'!I{pr}*'{s}'!L{sr}^2+'확률엔진_내재확률_기저율'!J{pr}*'{s}'!K{sr}^2)"
        ws6.cell(r, 6, f"=IF({er2}>0,$D$4*MAX(0,'확률엔진_내재확률_기저율'!L{pr}/{er2}),0)").number_format = "0.0%"
        ws6.cell(r, 7, f"=IF('{s}'!K{sr}<0,$F$4/ABS('{s}'!K{sr}),$H$4)").number_format = "0.0%"
        ws6.cell(r, 8, f"=IF('{s}'!N{sr}>=1,MIN($H$4,MIN(F{r},G{r})*E{r}),0)").number_format = "0.0%"
        ws6.cell(r, 9, f"=H{r}*$B$4").number_format = "#,##0"
        ws6.cell(r, 10, it["w_final_p10_pct"] / 100.0).number_format = "0.0%"
        ws6.cell(r, 11, it["w_final_p15_pct"] / 100.0).number_format = "0.0%"
        ws6.cell(r, 12, it["corr_ss"]).number_format = "+0.00;-0.00;0.00"
        ws6.cell(r, 13, it["corr_skh"]).number_format = "+0.00;-0.00;0.00"
        ws6.cell(r, 14, it["corr_cj"]).number_format = "+0.00;-0.00;0.00"
        ws6.cell(r, 15, it["corr_sm"]).number_format = "+0.00;-0.00;0.00"
        ws6.cell(r, 16, it["corr_hdc"]).number_format = "+0.00;-0.00;0.00"
        ws6.cell(r, 17, f'=IF(B{r}<=0.2,"진성 분산*",IF(B{r}<=0.3,"제한 분산","착시/동조 주의"))')
        for col in range(1, 18):
            cc = ws6.cell(r, col)
            cc.border = BORDER_DATA
            cc.fill = FILL_WHITE if idx % 2 == 0 else FILL_ALT
            if col != 1:
                cc.font = FONT_DATA
            cc.alignment = AL_LEFT if col == 1 else (AL_CENTER if col == 17 else AL_RIGHT)
        ws6.row_dimensions[r].height = 19

    # 20x20 Pairwise Heatmap
    hr = 7 + n_core + 2
    ws6.cell(hr - 1, 1, "■ 핵심 20개사 2개년 주간(W-FRI) 원화 환산 페어와이즈 상관계수 히트맵 (*HUBB는 US 피어 ETN 0.73 초고동조 주의)").font = FONT_SEC
    codes = [it["code"] for it in items]
    names_short = [it["name"][:7] for it in items]
    ws6.cell(hr, 1, "종목").font = FONT_HDR
    ws6.cell(hr, 1).fill = FILL_HEADER
    ws6.cell(hr, 1).alignment = AL_CENTER
    for j, nm in enumerate(names_short, 2):
        c = ws6.cell(hr, j, nm)
        c.font = Font(name=FONT_NAME, size=7.5, bold=True, color="FFFFFF")
        c.fill = FILL_HEADER
        c.alignment = AL_CENTER
        c.border = BORDER_HEADER
        if j > 17:
            ws6.column_dimensions[get_column_letter(j)].width = 7.5
    for i, c1 in enumerate(codes):
        rr = hr + 1 + i
        cn = ws6.cell(rr, 1, names_short[i])
        cn.font = Font(name=FONT_NAME, size=8, bold=True, color="0F172A")
        cn.fill = FILL_ALT
        cn.alignment = AL_LEFT
        cn.border = BORDER_DATA
        for j, c2 in enumerate(codes, 2):
            v = pair_corr.get(c1, {}).get(c2, 0.0)
            cv = ws6.cell(rr, j, v)
            cv.number_format = "0.00"
            cv.font = Font(name=FONT_NAME, size=7.5)
            cv.alignment = AL_CENTER
            cv.border = BORDER_DATA
    ws6.conditional_formatting.add(
        f"B{hr+1}:{get_column_letter(1 + n_core)}{hr+n_core}",
        ColorScaleRule(
            start_type="num", start_value=0.0, start_color="DCFCE7",
            mid_type="num", mid_value=0.5, mid_color="FEF9C3",
            end_type="num", end_value=1.0, end_color="FCA5A5",
        ),
    )

    # ============================================================
    # SHEET 7: 규칙_산출근거
    # ============================================================
    ws7 = wb.create_sheet("규칙_산출근거")
    ws7.views.sheetView[0].showGridLines = False
    style_banner(
        ws7, 9,
        "핵심 20개사 목표가 산출 공식 · 7대 아이디어 유형 · 레드팀 Bear / 팩트체크 감사 원장",
        "기존 16사 No-Change Lock(universe_registry.json) 무변경 승계 · 신규 해외 4사 1차 공시 편입 · 12/30 팩트체크/레드팀 반영",
    )
    set_hdr_row(
        ws7, 4,
        ["종목명", "코드", "세부분야\n(formula_id)", "산출 공식", "4군 분류", "해자\n(방향)",
         "부합/조건부 유형", "미부합/오인 경계", "레드팀 Bear / 감사 메모"],
        [19, 11, 22, 34, 18, 12, 26, 26, 40], height=28,
    )
    for idx, it in enumerate(items):
        r = 5 + idx
        vals = [
            it["name"], it["code"], f"{it['sub_sector']}\n({it['formula_id']})", it["formula"],
            it["group4"], f"{it['moat']}\n({it['moat_trend']})", it["archetype_fit"], it["archetype_reject"],
            it.get("rt_bear_note", "Locked Anchor 유지"),
        ]
        for ci, v in enumerate(vals, 1):
            c = ws7.cell(r, ci, v)
            c.border = BORDER_DATA
            c.font = FONT_DATA_BOLD if ci == 1 else FONT_DATA
            c.fill = FILL_WHITE if idx % 2 == 0 else FILL_ALT
            c.alignment = AL_CENTER if ci in (2, 5, 6) else AL_LEFT
        ws7.row_dimensions[r].height = 28

    for ws in wb.worksheets:
        ws.freeze_panes = "B9" if ws == ws1 else ("B7" if ws == ws6 else "B5")

    args.out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(args.out)
    print(f"Saved 7-sheet Excel simulator v2 -> {args.out} ({len(wb.sheetnames)} sheets, core={n_core}, others={len(others)})")


if __name__ == "__main__":
    main()
