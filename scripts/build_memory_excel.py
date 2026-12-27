#!/usr/bin/env python3
"""
메모리 반도체 & 소부장 섹터 핵심 19개 대상 (+ 사전제외/관찰 18사 + 글로벌 피어 10사)
업그레이드 7시트 실시간 수식 손익비 · 확률엔진 · 베이지안 · 1/4 켈리 & 실측 상관관계 시뮬레이터 생성기.

- 단일 정본(SSOT):
    scratch/memory/cio_memory_final_model.json
    scratch/memory/dart_factpack.json
    scratch/memory/prices_20261224.json
    scratch/memory/empirical_correlations.json
- 기준일: 2026-12-24 마감 종가 · USD/KRW = 1,336.25원 · 미 10Y = 5.03%
- 독립 네온 포렌식 팩트체크(R1~R5 · M1~M7) 및 독립 네온 레드팀 Bear 바닥 100% 반영.
- M5 개선: Sheet 5·6의 P(1.0)·P(1.5) TSR 산식에 진입가 조정 배당률(div * P0 / P_entry) 반영.
"""

import json
from pathlib import Path
import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

MEM_DIR = Path("/Users/jeongwoo/.gemini/antigravity-cli/brain/1d86486f-0151-49f8-9c07-5be8414bb6ba/scratch/memory")
OUT_PATH = Path("/Users/jeongwoo/Documents/GitHub/record to text/메모리/메모리_시나리오_손익비_시뮬레이터.xlsx")

final_model = json.loads((MEM_DIR / "cio_memory_final_model.json").read_text(encoding="utf-8"))
dart_fp = json.loads((MEM_DIR / "dart_factpack.json").read_text(encoding="utf-8"))
prices = json.loads((MEM_DIR / "prices_20261224.json").read_text(encoding="utf-8"))
corr_raw = json.loads((MEM_DIR / "empirical_correlations.json").read_text(encoding="utf-8"))

STOCKS = final_model["stocks"]  # Already sorted by rank_rr (1..19)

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

FONT_TITLE = Font(name=FONT_NAME, size=13.5, bold=True, color="FFFFFF")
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
FMT_MAN = "#,##0"

EXCL_KR_META = {
    "183300": ("함정 제외", "12/21 CB 발행 · 부채비율 254.2% · 순차입 -5,845억 · 최대주주 미코 담보 77.1%(27.02.23 만기)"),
    "192650": ("함정 제외", "9M26 지배적자 -203억 · OCF -185억 · 순차입 -1,005억(단기 89%) 속 차입성 배당 211억 유출"),
    "254490": ("함정 제외", "메모리 유통 구조상 9M26 OCF -1,258억 대규모 현금 유출 · 순차입 -1,615억 · 부채비율 176.4%"),
    "036930": ("함정 제외", "9M26 OP 121억(OPM 6.3%) · OCF -203억 대비 PER 239x · PBR 10.5x + 12/23 스톡옵션 부여"),
    "089030": ("함정 제외", "큐브프로버 기대 대비 순차입 -2,722억 · 부채비율 149.4% 고레버리지"),
    "168360": ("함정 제외", "9M26 OP 9.1억(OPM 1.4%) · 순적자 -79.6억 · 부채비율 164.4% · 순차입 -263억"),
    "424980": ("함정 제외", "시총 401억 초소형 · 9M26 OCF -38.5억 · FY25 영업적자 -34억 · 부채비율 94.0%"),
    "058470": ("피어 앵커", "포고핀 글로벌 초고마진(9M OPM 49.2% · 광의 순현금 4,865억) — ISC/티에프이 비교 앵커"),
    "240810": ("피어 앵커", "대형 종합 증착·식각(9M OCF 1,714억 · OPM 13.3%) — 전공정 장비 비교 앵커"),
    "064760": ("피어 앵커", "Solid-SiC 링(27E PER 13.8배 · 부채비율 9.5%) — 하나머티리얼즈(8.2배) 비교 앵커"),
    "357780": ("피어 앵커", "식각액·전해액 대형 소재(9M 매출 9,207억 · OPM 15.4%) — 전공정 소재 앵커"),
    "403870": ("피어 앵커", "고압수소어닐링 독점(9M OPM 55.8%), 11/27 최대주주 담보공시 체크"),
    "003160": ("관찰 후보", "HBM 번인+패키지 테스터(9M OPM 23.9% · HANARO 10.5% 편입 · 1M +19.8% 급등)"),
    "232140": ("관찰 후보", "엑시콘 형제사 · 메모리 웨이퍼 테스터(9M OPM 13.6% · 순차입 -215억)"),
    "253590": ("관찰 후보", "Gen6 SSD 테스터(9M OPM 30.9% · HANARO 14.4% 1위 · OCF 전환 6.8억 검증 필요)"),
    "417840": ("관찰 후보", "습도제어 장비(HANARO 0% 미편입 확인 · 9M OCF 9.3억 현금전환 확인 필요)"),
    "080580": ("세미나 신규", "선진짱 언급(번인 전수조사·커넥터 8→16%), 9M OP 192억 양호하나 소형·순차입 -194억"),
    "098120": ("세미나 신규", "선진짱 언급(번인 소켓), 9M OP 311억 · 순현금 +225억 우량하나 1M +14.4% 반등 후 눌림 관찰"),
}

GLOBAL_PEERS = [
    ("285A.T", "Kioxia", "JPY", "함정 제외", "순수 NAND · SK하이닉스 간접 14.1% · 소비자 낸드 현물 -27% 직격 · 희석 방어용 자사주"),
    ("2408.TW", "Nanya Technology", "TWD", "함정 제외", "레거시 DRAM · HBM 부재 · 중국 CXMT 증설 및 P 사이클 둔화 취약"),
    ("SNDK", "SanDisk", "USD", "함정 제외", "소비자/클라이언트 NAND 비중 과다 · HBM 부재 · K자형 양극화 하단 노출"),
    ("WDC", "Western Digital", "USD", "벤치마크", "AI 데이터센터 니어라인 HDD 수혜 (1M +31.3% 강세)"),
    ("LRCX", "Lam Research", "USD", "장비 앵커", "글로벌 식각 1위 · 브이엠(27E 17.8배 앵커) · 피에스케이 특허 승소 상대 · 하나머티/원익QnC 고객"),
    ("AMAT", "Applied Materials", "USD", "장비 앵커", "글로벌 종합 전공정 1위 · BESI 지분 약 20% 보유"),
    ("8035.T", "Tokyo Electron", "JPY", "장비 앵커", "하나머티리얼즈 2대주주(13.78%)·최대고객(64%), FY27 식각 +25%+ 가이던스"),
    ("6857.T", "Advantest", "JPY", "장비 앵커", "글로벌 SoC/메모리 ATE 독점 1위 · 엑시콘 CLT 국산화 대체 타겟"),
    ("NVDA", "NVIDIA", "USD", "수요 앵커", "Vera Rubin / Rubin Ultra HBM4·HBM4E 최대 수요처"),
    ("TSM", "TSMC", "USD", "수요 앵커", "SKH HBM4(N12)/4E(N3P) 베이스다이 파트너 · CoWoS 증설 · 씨엠티엑스 2nm 1차 벤더"),
]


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
    ws.title = "메모리_시뮬레이터"
    ws.views.sheetView[0].showGridLines = True
    max_col = 21

    add_banner(
        ws, max_col,
        "메모리 반도체 · 소부장 · 보유 ETF 핵심 19개 대상 12개월 손익비 · EV 실시간 수식 시뮬레이터",
        "기준일: 2026-12-24 마감 종가 | OpenDART 3Q26 + SEC 10-Q + 독립 네온 팩트체크(R1~R5 · M1~M7) + 레드팀 Bear 반영 | 파란 입력칸 수정 시 전 7시트 실시간 연동",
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

    c_fx = ws.cell(5, 9, final_model["fx_usdkrw"])
    c_fx.fill = FILL_INPUT; c_fx.font = FONT_INPUT; c_fx.border = BORDER_DATA; c_fx.alignment = AL_RIGHT; c_fx.number_format = '#,##0.00"원"'
    c_10y = ws.cell(5, 10, final_model["us10y"] / 100.0)
    c_10y.fill = FILL_INPUT; c_10y.font = FONT_INPUT; c_10y.border = BORDER_DATA; c_10y.alignment = AL_CENTER; c_10y.number_format = "0.00%"

    ws.merge_cells("K5:U5")
    ws.cell(5, 11, "보유/가상금액(F열, 만원)에 실제 보유액 입력 시 하단 합계행에서 가중평균 EV·TSR EV·예상손익(만원) 자동 계산 (기본값: 보유 4종 1억 원 예시 — 삼성 3,500 · SKH 3,000 · SOL 2,000 · HANARO 1,500)")
    style_range(ws, 11, max_col, 5, fill=FILL_ALT, font=FONT_NOTE, border=BORDER_DATA, align=AL_LEFT)
    ws.row_dimensions[5].height = 26

    ws.row_dimensions[6].height = 8
    headers = [
        "순위", "분류", "종목명", "코드", "사이클 포지션",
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
    ws.row_dimensions[7].height = 30

    start_row = 8
    end_row = start_row + len(STOCKS) - 1

    for i, s in enumerate(STOCKS):
        row = start_row + i
        ws.row_dimensions[row].height = 26
        row_fill = FILL_WHITE if i % 2 == 0 else FILL_ALT
        px_fmt = FMT_USD if s["currency"] == "USD" else FMT_KRW
        tag_name = ("★" if (s["held"] or s["watchlist"]) else "") + s["name"]

        ws.cell(row, 1, s["rank_rr"]).alignment = AL_CENTER
        ws.cell(row, 2, s["group"]).alignment = AL_CENTER
        ws.cell(row, 3, tag_name).alignment = AL_LEFT
        ws.cell(row, 4, s["code"]).alignment = AL_CENTER
        ws.cell(row, 5, s["cycle"]).alignment = AL_LEFT
        for c in range(1, 6):
            ws.cell(row, c).fill = row_fill
            ws.cell(row, c).font = FONT_DATA_BOLD if c in (1, 3) else FONT_DATA
            ws.cell(row, c).border = BORDER_DATA

        c_alloc = ws.cell(row, 6, s["amount_man"])
        c_alloc.fill = FILL_INPUT; c_alloc.font = FONT_INPUT; c_alloc.border = BORDER_DATA; c_alloc.alignment = AL_RIGHT; c_alloc.number_format = FMT_MAN

        c_wt = ws.cell(row, 7, f"=IF($F${end_row+1}>0,F{row}/$F${end_row+1},0)")
        c_wt.fill = row_fill; c_wt.font = FONT_DATA; c_wt.border = BORDER_DATA; c_wt.alignment = AL_RIGHT; c_wt.number_format = FMT_PCT_PLAIN

        c_px = ws.cell(row, 8, s["price"])
        c_px.fill = FILL_INPUT; c_px.font = FONT_INPUT; c_px.border = BORDER_DATA; c_px.alignment = AL_RIGHT; c_px.number_format = px_fmt

        c_div = ws.cell(row, 9, round(s["div"], 4))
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
    chart.type = "col"
    chart.grouping = "clustered"
    chart.title = "메모리 핵심 19개 대상 12개월 고정 EV vs TSR EV (20/50/30 · 레드팀 Bear 반영)"
    chart.y_axis.title = "기대수익률 (%)"
    chart.y_axis.number_format = "0%"
    chart.x_axis.title = "종목명 (손익비 순위순)"
    chart.style = 10
    data_ref = Reference(ws, min_col=18, max_col=19, min_row=7, max_row=end_row)
    cats_ref = Reference(ws, min_col=3, min_row=start_row, max_row=end_row)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    chart.width = 32
    chart.height = 12
    chart.legend.position = "t"
    ws.add_chart(chart, f"B{tot_r+2}")

    widths = [5.5, 13.5, 17, 9, 17, 11.5, 7.5, 12.5, 12.0, 12.5, 12.5, 12.5, 9.5, 9.5, 9.5, 9.5, 9.5, 11.5, 11.5, 15.5, 12.5]
    for col, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "F8"


def build_sheet2(wb):
    ws = wb.create_sheet("비교_관찰종목")
    ws.views.sheetView[0].showGridLines = True
    max_col = 12

    add_banner(
        ws, max_col,
        "사전 제외 함정 7사 · 국내 피어/관찰 11사 (총 18사, OpenDART 3Q26) & 글로벌 피어 10사 전수 비교",
        "기준일: 2026-12-24 마감 종가 | 핵심 19개 대상 외 전체 스크리닝 18개 국내 상장사(함정·벤치마크·관찰) 및 글로벌 메모리/장비 피어 10사 정량 원장",
    )

    r = 4
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=max_col)
    ws.cell(r, 1, "1. 국내 사전 제외 함정 7사 · 우량 피어 앵커 5사 · 관찰/세미나 신규 6사 (총 18사 · OpenDART 3Q26 확정치, 단위: 억 원)")
    style_range(ws, 1, max_col, r, fill=FILL_BANNER, font=FONT_SEC, align=AL_LEFT)
    ws.row_dimensions[r].height = 22

    r = 5
    hdrs1 = ["분류", "코드", "종목명", "12/24 종가", "1M 등락", "52W 낙폭", "9M26 매출", "9M26 OP", "9M26 NI", "9M26 OCF", "부채비율", "사전 제외 · 관찰 핵심 근거"]
    for c, h in enumerate(hdrs1, 1):
        cell = ws.cell(r, c, h)
        cell.fill = FILL_HEADER; cell.font = FONT_HDR; cell.border = BORDER_HEADER; cell.alignment = AL_CENTER
    ws.row_dimensions[r].height = 24

    kr_order = list(EXCL_KR_META.keys())
    k_start = r + 1
    for idx, code in enumerate(kr_order):
        r += 1
        ws.row_dimensions[r].height = 25
        fill = FILL_WHITE if idx % 2 == 0 else FILL_ALT
        cat, reason = EXCL_KR_META[code]
        v = dart_fp.get(code, {})
        pr = prices["kr"].get(code, {})
        q = v.get("q3_26", {})
        eq = q.get("equity") or 0
        liab = q.get("liab") or 0
        dr = (liab / eq) if eq > 0 else None

        vals = [
            cat, code, v.get("name", pr.get("name", code)),
            pr.get("close", 0),
            (pr.get("chg1m_pct") or 0) / 100.0,
            (pr.get("dd52_pct") or 0) / 100.0,
            q.get("rev_cum"), q.get("op_cum"), q.get("ni_cum"), q.get("ocf"), dr, reason
        ]
        for c, val in enumerate(vals, 1):
            cell = ws.cell(r, c, val)
            cell.fill = fill
            cell.font = FONT_DATA_BOLD if c in (1, 3) else FONT_DATA
            cell.border = BORDER_DATA
            cell.alignment = AL_CENTER if c in (1, 2) else (AL_LEFT if c in (3, 12) else AL_RIGHT)
        if cat == "함정 제외":
            ws.cell(r, 1).fill = FILL_RED; ws.cell(r, 1).font = FONT_RED
        elif cat == "피어 앵커":
            ws.cell(r, 1).fill = FILL_GREEN; ws.cell(r, 1).font = FONT_GREEN
        else:
            ws.cell(r, 1).fill = FILL_YELLOW; ws.cell(r, 1).font = FONT_YELLOW

        ws.cell(r, 4).number_format = FMT_KRW
        ws.cell(r, 5).number_format = FMT_PCT1
        ws.cell(r, 6).number_format = FMT_PCT1
        for c_num in (7, 8, 9, 10):
            if vals[c_num - 1] is not None:
                ws.cell(r, c_num).number_format = "+#,##0.0;-#,##0.0;0.0" if c_num >= 8 else "#,##0.0"
                if c_num in (8, 9, 10) and vals[c_num - 1] < 0:
                    ws.cell(r, c_num).fill = FILL_RED; ws.cell(r, c_num).font = FONT_RED
        if dr is not None:
            ws.cell(r, 11).number_format = FMT_PCT_PLAIN
            if dr >= 1.40:
                ws.cell(r, 11).fill = FILL_RED; ws.cell(r, 11).font = FONT_RED
    k_end = r

    # Median summary row
    r += 1
    ws.row_dimensions[r].height = 24
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    ws.cell(r, 1, "국내 비교·제외 18개사 중앙값 (MEDIAN)")
    style_range(ws, 1, max_col, r, fill=FILL_TOTAL, font=FONT_DATA_BOLD, border=BORDER_TOTAL, align=AL_RIGHT)
    ws.cell(r, 1).alignment = AL_CENTER
    ws.cell(r, 5, f"=MEDIAN(E{k_start}:E{k_end})").number_format = FMT_PCT1
    ws.cell(r, 6, f"=MEDIAN(F{k_start}:F{k_end})").number_format = FMT_PCT1
    ws.cell(r, 7, f"=MEDIAN(G{k_start}:G{k_end})").number_format = "#,##0.0"
    ws.cell(r, 8, f"=MEDIAN(H{k_start}:H{k_end})").number_format = "+#,##0.0;-#,##0.0;0.0"
    ws.cell(r, 9, f"=MEDIAN(I{k_start}:I{k_end})").number_format = "+#,##0.0;-#,##0.0;0.0"
    ws.cell(r, 10, f"=MEDIAN(J{k_start}:J{k_end})").number_format = "+#,##0.0;-#,##0.0;0.0"
    ws.cell(r, 11, f"=MEDIAN(K{k_start}:K{k_end})").number_format = FMT_PCT_PLAIN
    ws.cell(r, 12, '="함정 제외 7사 평균 부채비율: "&TEXT(AVERAGE(K6:K12),"0.0%")').alignment = AL_LEFT

    # Section 2: Global 10 Peers
    r += 2
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=max_col)
    ws.cell(r, 1, "2. 글로벌 메모리 · 장비 · 수요처 벤치마크 10개사 (2026-12-24 마감 종가)")
    style_range(ws, 1, max_col, r, fill=FILL_BANNER, font=FONT_SEC, align=AL_LEFT)
    ws.row_dimensions[r].height = 22

    r += 1
    hdrs2 = ["분류", "티커", "기업명", "통화", "12/24 종가", "1D 등락", "1M 등락", "52W 낙폭", "시총(현지B/T)", "시총(조 원)", "핵심 역할 및 비교 시사점"]
    for c, h in enumerate(hdrs2[:10], 1):
        cell = ws.cell(r, c, h)
        cell.fill = FILL_HEADER; cell.font = FONT_HDR; cell.border = BORDER_HEADER; cell.alignment = AL_CENTER
    ws.merge_cells(start_row=r, start_column=11, end_row=r, end_column=12)
    ws.cell(r, 11, hdrs2[10])
    style_range(ws, 11, 12, r, fill=FILL_HEADER, font=FONT_HDR, border=BORDER_HEADER, align=AL_CENTER)
    ws.row_dimensions[r].height = 24

    fx_map = {"USD": final_model["fx_usdkrw"], "JPY": 8.75, "TWD": 41.2}
    for idx, (tk, nm, ccy, cat, note) in enumerate(GLOBAL_PEERS):
        r += 1
        ws.row_dimensions[r].height = 25
        fill = FILL_WHITE if idx % 2 == 0 else FILL_ALT
        gp = prices["global"].get(tk, {})
        mc = gp.get("market_cap") or 0
        mc_disp = round(mc / 1e12, 2) if ccy in ("JPY", "TWD") else round(mc / 1e9, 1)
        mc_krw_t = round(mc * fx_map[ccy] / 1e12, 1) if mc else None
        px_fmt = FMT_USD if ccy == "USD" else ('¥#,##0' if ccy == "JPY" else '"NT$"#,##0')
        vals = [cat, tk, nm, ccy, gp.get("close", 0), (gp.get("chg1d_pct") or 0)/100.0, (gp.get("chg1m_pct") or 0)/100.0, (gp.get("dd52_pct") or 0)/100.0, mc_disp, mc_krw_t]
        for c, val in enumerate(vals, 1):
            cell = ws.cell(r, c, val)
            cell.fill = fill; cell.font = FONT_DATA_BOLD if c in (1, 3) else FONT_DATA; cell.border = BORDER_DATA
            cell.alignment = AL_CENTER if c in (1, 2, 4) else (AL_LEFT if c == 3 else AL_RIGHT)
        ws.merge_cells(start_row=r, start_column=11, end_row=r, end_column=12)
        ws.cell(r, 11, note)
        style_range(ws, 11, 12, r, fill=fill, font=FONT_DATA, border=BORDER_DATA, align=AL_LEFT)
        ws.cell(r, 5).number_format = px_fmt
        ws.cell(r, 6).number_format = FMT_PCT1
        ws.cell(r, 7).number_format = FMT_PCT1
        ws.cell(r, 8).number_format = FMT_PCT1
        ws.cell(r, 9).number_format = '#,##0.0"T"' if ccy in ("JPY", "TWD") else '$#,##0.0"B"'
        if mc_krw_t is not None:
            ws.cell(r, 10).number_format = '#,##0.0"조"'
        if cat == "함정 제외":
            ws.cell(r, 1).fill = FILL_RED; ws.cell(r, 1).font = FONT_RED

    widths = [11.5, 10, 17, 11.5, 10, 10, 11.5, 11, 11, 11, 10.5, 52]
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
        "핵심 19개 대상 4가지 확률 체제 EV 민감도 · 표준 역산 진입가(1.0 / 1.5 / 2.0배) · EV=0% Bear 손익분기점",
        "모든 수식은 1번 시트(메모리_시뮬레이터) 입력칸 및 공통 확률($D$5:$F$5)과 실시간 연동됨 | 현재가 대비 P(1.0) 괴리가 음수(-)이면 추가 눌림 대기 필요",
    )

    ws.row_dimensions[3].height = 8
    hdrs = [
        "순위", "분류", "종목명", "현재가\n(연동)",
        "초보수\n10/50/40 EV", "기본 고정\n20/50/30 EV", "대칭\n25/50/25 EV", "낙관\n35/45/20 EV",
        "10/50/40\n통과 여부",
        "P(1.0배)\n최대진입가", "P(1.5배)\n권장진입가", "P(2.0배)\n보수진입가",
        "현재가 vs\nP(1.0) 괴리", "EV=0%\nBear 한계(%)", "EV=0%\nBear 한계주가",
    ]
    for c, h in enumerate(hdrs, 1):
        cell = ws.cell(4, c, h)
        cell.fill = FILL_HEADER; cell.font = FONT_HDR; cell.border = BORDER_HEADER; cell.alignment = AL_CENTER
    ws.row_dimensions[4].height = 30

    for i, s in enumerate(STOCKS):
        r = 5 + i
        s1_r = 8 + i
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

        # ABSOLUTE references $D$5:$F$5 verified!
        ws.cell(r, 14, f"=-({S1}!$D$5*{S1}!M{s1_r}+{S1}!$E$5*{S1}!N{s1_r})/{S1}!$F$5")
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

    end_r = 4 + len(STOCKS)
    ws.conditional_formatting.add(f"I5:I{end_r}", CellIsRule(operator="equal", formula=['"[초보수 양호]"'], fill=FILL_GREEN, font=FONT_GREEN))
    ws.conditional_formatting.add(f"I5:I{end_r}", CellIsRule(operator="equal", formula=['"[초보수 방어]"'], fill=FILL_YELLOW, font=FONT_YELLOW))
    ws.conditional_formatting.add(f"I5:I{end_r}", CellIsRule(operator="equal", formula=['"[취약]"'], fill=FILL_RED, font=FONT_RED))
    ws.conditional_formatting.add(f"E5:H{end_r}", CellIsRule(operator="lessThan", formula=["0"], fill=FILL_RED, font=FONT_RED))

    widths = [5.5, 13, 17, 12.5, 12, 12, 12, 12, 13, 12.5, 12.5, 12.5, 11.5, 12.5, 14.5]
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
        "[엔진 ①] 시장 내재확률 역산 (Implied Probability) & 5대 객관 기저율 사전확률 (Base-Rate Prior)",
        "Sheet 1(메모리_시뮬레이터) 현재가·목표가 실시간 연동 | 파란 칸(I·K열 사전확률) 수정 시 확률 엣지(Edge)·Prior TSR EV·순위 즉시 재계산 | 본문 외 정량 퀀트 검증 전담",
    )

    ws.row_dimensions[3].height = 8
    ws.merge_cells("A4:P4")
    ws.cell(4, 1, "[공식]  구간내재위치 = (P0-Bear)/(Bull-Bear)  |  허용최대Bear(EV=0) = (Bull%*Bull+(1-Bull%)*Base-P0)/(Base-Bear)  |  요구최소Bull(EV=0) = (P0-(1-Bear%)*Base-Bear%*Bear)/(Bull-Base)  |  확률엣지 = 허용최대Bear - 사전Bear")
    style_range(ws, 1, max_col, 4, fill=FILL_SUB, font=FONT_HDR, border=BORDER_HEADER, align=AL_LEFT)
    ws.row_dimensions[4].height = 30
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
    ws.row_dimensions[6].height = 30

    start_r = 7
    end_r = start_r + len(STOCKS) - 1
    for i, s in enumerate(STOCKS):
        r = start_r + i
        s1_r = 8 + i
        ws.row_dimensions[r].height = 38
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
            if c in (5, 6, 7, 8, 12, 13, 14, 15):
                cell.alignment = AL_RIGHT
            elif c in (9, 10, 11):
                cell.alignment = AL_CENTER

    ws.conditional_formatting.add(f"L{start_r}:L{end_r}", CellIsRule(operator="greaterThanOrEqual", formula=["0.20"], fill=FILL_GREEN, font=FONT_GREEN))
    ws.conditional_formatting.add(f"L{start_r}:L{end_r}", CellIsRule(operator="lessThan", formula=["0"], fill=FILL_RED, font=FONT_RED))
    ws.conditional_formatting.add(f"N{start_r}:N{end_r}", CellIsRule(operator="greaterThanOrEqual", formula=["0.15"], fill=FILL_GREEN, font=FONT_GREEN))
    ws.conditional_formatting.add(f"N{start_r}:N{end_r}", CellIsRule(operator="lessThan", formula=["0"], fill=FILL_RED, font=FONT_RED))

    chart = BarChart()
    chart.type = "col"
    chart.grouping = "clustered"
    chart.style = 10
    chart.title = "기준선 TSR EV (20/50/30) vs 5팩터 객관 기저율 사전확률 TSR EV"
    chart.y_axis.title = "기대수익률 (TSR EV)"
    chart.y_axis.number_format = "0%"
    data_ref = Reference(ws, min_col=13, max_col=14, min_row=6, max_row=end_r)
    cats_ref = Reference(ws, min_col=3, min_row=start_r, max_row=end_r)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    chart.width = 30
    chart.height = 12
    chart.legend.position = "t"
    ws.add_chart(chart, f"A{end_r + 2}")

    widths = [7, 7, 17, 9, 12.5, 11.5, 12.5, 12.5, 10, 10, 10, 12, 12, 12.5, 11.5, 66]
    for col, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "E7"


def build_sheet5_bayes(wb):
    ws = wb.create_sheet("베이지안_업데이터")
    ws.views.sheetView[0].showGridLines = True
    max_col = 16
    S1 = "메모리_시뮬레이터"
    S4 = "내재확률_5팩터기저율"

    add_banner(
        ws, max_col,
        "[엔진 ②] 3시나리오 베이즈 정리 실시간 업데이터 (Prior × 우도비 LR → Posterior 확률 · EV · 단계적 행동)",
        "파란 드롭다운 칸(E·F·G열)을 '대기' → '발생'으로 변경하면 사후 Bull/Base/Bear · 사후 EV(현가 / P1.0 진입가 배당조정 M5 반영) · 행동 판정이 즉시 재계산됨",
    )

    ws.row_dimensions[3].height = 8
    ws.merge_cells("A4:P4")
    ws.cell(4, 1, "[베이즈 공식]  P(시나리오_i | 신호) = [Prior_i × L_i] ÷ Σ(Prior_j × L_j)  |  판정: 사후 Bear>=75% [전량청산/회피] / >=50% [비중50%축소] / 현가EV>=+10% [현가분할진입] / P1.0 EV>=+10% [P1.0조정대기]")
    style_range(ws, 1, max_col, 4, fill=FILL_SUB, font=FONT_HDR, border=BORDER_HEADER, align=AL_LEFT)
    ws.row_dimensions[4].height = 30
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
    ws.row_dimensions[6].height = 30

    dv = DataValidation(type="list", formula1='"대기,발생"', allow_blank=False)
    ws.add_data_validation(dv)

    start_r = 7
    end_r = start_r + len(STOCKS) - 1
    for i, s in enumerate(STOCKS):
        r = start_r + i
        s1_r = 8 + i
        s4_r = 7 + i
        sigs = s["bayes"]
        s_pos, s_warn, s_ks = sigs[0], sigs[1], sigs[2]
        ws.row_dimensions[r].height = 46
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

        # Posterior TSR EV at P0 and at P(1.0) with M5 dividend yield adjustment (div * P0 / P10)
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
            if c in (5, 6, 7):
                continue
            cell = ws.cell(r, c)
            cell.fill = fill
            cell.font = FONT_DATA_BOLD if c in (1, 2, 10, 12, 13, 14) else FONT_DATA
            cell.border = BORDER_DATA
            if c in (4, 8, 9, 10, 11, 12, 13):
                cell.alignment = AL_RIGHT

    ws.conditional_formatting.add(f"L{start_r}:M{end_r}", CellIsRule(operator="greaterThanOrEqual", formula=["0.10"], fill=FILL_GREEN, font=FONT_GREEN))
    ws.conditional_formatting.add(f"L{start_r}:M{end_r}", CellIsRule(operator="lessThan", formula=["0"], fill=FILL_RED, font=FONT_RED))
    ws.conditional_formatting.add(f"J{start_r}:J{end_r}", CellIsRule(operator="greaterThanOrEqual", formula=["0.50"], fill=FILL_RED, font=FONT_RED))
    ws.conditional_formatting.add(f"J{start_r}:J{end_r}", CellIsRule(operator="lessThanOrEqual", formula=["0.20"], fill=FILL_GREEN, font=FONT_GREEN))

    # Worked Demo Examples below
    dr = end_r + 2
    ws.merge_cells(start_row=dr, start_column=1, end_row=dr, end_column=max_col)
    ws.cell(dr, 1, "[베이지안 작동 시연 예시 — 상단 드롭다운 '대기' → '발생' 변경 시 아래와 동일하게 즉시 사후 확률·EV가 반응함]")
    style_range(ws, 1, max_col, dr, fill=FILL_BANNER, font=FONT_SEC, align=AL_LEFT)
    ws.row_dimensions[dr].height = 22

    dr += 1
    demo_hdrs = ["예시 종목", "시나리오 가정", "사전(B/M/D)", "우도비(L)", "사후(B/M/D)", "ΔBear", "사후EV(현가)", "사후EV(P1.0)", "실전 행동 의미"]
    col_spans = [(1, 2), (3, 5), (6, 6), (7, 7), (8, 9), (10, 10), (11, 11), (12, 12), (13, 16)]
    for (c1, c2), h in zip(col_spans, demo_hdrs):
        if c2 > c1:
            ws.merge_cells(start_row=dr, start_column=c1, end_row=dr, end_column=c2)
        ws.cell(dr, c1, h)
    style_range(ws, 1, max_col, dr, fill=FILL_HEADER, font=FONT_HDR, border=BORDER_HEADER, align=AL_CENTER)
    ws.row_dimensions[dr].height = 24

    demos = [
        ("★SK하이닉스", "① 12/31 우시 연장 확정 + 4Q 계약가 인상·소각 정례화", "23/45/32%", "1.9 / 1.15 / 0.35", "41.0/48.5/10.5%", "-21.5%p", "+64.8%", "+63.8%", "Type A: 악재 해소 확인 즉시 핵심 보유 유지 및 눌림 추가"),
        ("★SK하이닉스", "② 종가 115만 이탈 + 우시 업그레이드 제한(1차 경계)", "23/45/32%", "0.45 / 0.85 / 2.0", "9.2/34.0/56.8%", "+24.8%p", "+3.2%", "+2.5%", "Bear 50% 돌파 → Kill-Switch 전이라도 비중 30 ~ 50% 선제 축소"),
        ("★씨엠티엑스", "① 4Q26 매출 500억+ & OPM 25%+ 복귀 확인", "17/40/43%", "1.95 / 1.15 / 0.35", "35.2/48.8/16.0%", "-27.0%p", "+55.9%", "+64.5%", "Proof-Me 통과 → 확인 직후 추격 분할 진입 가능 구간 전환"),
        ("★엑시콘", "① 최고 호재(4Q OCF 흑전 + 2차 대형 수주) 발생해도", "14/37/49%", "1.8 / 1.15 / 0.35", "29.7/50.1/20.2%", "-28.8%p", "-8.4%", "+49.0%", "Type B: 최고 호재에도 현가 EV 마이너스 → 무조건 39,000원대 조정 필수!"),
    ]
    for idx, dm in enumerate(demos):
        dr += 1
        ws.row_dimensions[dr].height = 30
        fill = FILL_WHITE if idx % 2 == 0 else FILL_ALT
        for (c1, c2), val in zip(col_spans, dm):
            if c2 > c1:
                ws.merge_cells(start_row=dr, start_column=c1, end_row=dr, end_column=c2)
            ws.cell(dr, c1, val)
        style_range(ws, 1, max_col, dr, fill=fill, font=FONT_DATA, border=BORDER_DATA, align=AL_CENTER)
        ws.cell(dr, 1).font = FONT_DATA_BOLD
        ws.cell(dr, 3).alignment = AL_LEFT
        ws.cell(dr, 13).alignment = AL_LEFT

    widths = [7, 16, 9, 10, 11, 11, 11, 9, 9, 9, 9, 11.5, 11.5, 15, 44, 54]
    for col, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "E7"


def build_sheet6_kelly(wb):
    ws = wb.create_sheet("켈리비중_상관관계")
    ws.views.sheetView[0].showGridLines = True
    max_col = 18
    S1 = "메모리_시뮬레이터"
    S4 = "내재확률_5팩터기저율"

    add_banner(
        ws, max_col,
        "[엔진 ③] 1/4 켈리 + 2.5% 최대손실캡 & 보유 7종목 2개년 실측 주간 상관관계 히트맵 · N_eff",
        "실측 구간: 2024-12-20 ~ 2026-12-25 (105주 금요일 종가) vs 실제 보유 7종목(반도체 4종 60% + 지주 3종 40%) | M5(진입가 배당조정) · M7(2.5% 리스크캡 바인딩) 반영",
    )

    ws.row_dimensions[3].height = 8
    ws.merge_cells("A4:C4")
    ws.cell(4, 1, "[리스크 예산 & 켈리 컨트롤 — D5:H5 수정 시 연동]")
    style_range(ws, 1, 3, 4, fill=FILL_SUB, font=FONT_HDR, border=BORDER_HEADER, align=AL_CENTER)
    for col, lbl in [(4, "총 계좌금액(만원)"), (5, "켈리 배율"), (6, "종목당 손실캡"), (7, "단일종목 상한"), (8, "메모리 총상한")]:
        ws.cell(4, col, lbl)
        style_range(ws, col, col, 4, fill=FILL_HEADER, font=FONT_HDR, border=BORDER_HEADER, align=AL_CENTER)
    ws.merge_cells("I4:R4")
    ws.cell(4, 9, "[상관 페널티 규칙]  보유계좌 r<0: 1.00x | 0<=r<=0.20: 0.90x | 0.20<r<=0.30: 0.80x | r>0.30: 0.65x  →  최종비중 = MIN(단일상한, MIN(1/4켈리, 손실캡/|r_Bear|) × 상관페널티)")
    style_range(ws, 9, max_col, 4, fill=FILL_SUB, font=FONT_HDR, border=BORDER_HEADER, align=AL_LEFT)
    ws.row_dimensions[4].height = 30

    ws.merge_cells("A5:C5")
    ws.cell(5, 1, "기본값: 1억 원 · 1/4 켈리 · Bear -2.5% 손실제한")
    style_range(ws, 1, 3, 5, fill=FILL_TOTAL, font=FONT_DATA_BOLD, border=BORDER_DATA, align=AL_CENTER)
    ctrl_vals = [(4, 10000, FMT_MAN), (5, 0.25, "0.00"), (6, 0.025, "0.0%"), (7, 0.10, "0.0%"), (8, 0.35, "0.0%")]
    for col, val, fmt in ctrl_vals:
        c = ws.cell(5, col, val)
        c.fill = FILL_INPUT; c.font = FONT_INPUT; c.border = BORDER_DATA; c.alignment = AL_CENTER; c.number_format = fmt
    ws.merge_cells("I5:R5")
    ws.cell(5, 9, "[M7 해석] 상위 종목은 1/4 켈리가 높게 나오나, 실제 권장비중은 '2.5% 최대손실 룰 × 보유주 상관 헤어컷(0.65)'이 제약(약 3.5 ~ 5.5%)함. 하위 5종목은 현가 켈리 0.0% → P(1.0) 조정 시 예약 비중 참고.")
    style_range(ws, 9, max_col, 5, fill=FILL_ALT, font=FONT_NOTE, border=BORDER_DATA, align=AL_LEFT)
    ws.row_dimensions[5].height = 24
    ws.row_dimensions[6].height = 8

    headers = [
        "기저율\n순위", "종목명", "코드", "1Y\n변동성",
        "전체보유상관\n(7종목)", "반도체상관\n(4종목)", "SOX\n상관", "상관\n계수",
        "현가\n1/4켈리", "현가\n권장비중",
        "P(1.0)\n진입가", "P(1.0)\n잔여Bear", "P(1.0)\nPrior TSR", "P(1.0)\n1/4켈리", "P(1.0)\n손실캡",
        "P(1.0)\n최종비중", "P(1.0)\n투자금(만)", "P(1.5)\n최종비중",
    ]
    for c, h in enumerate(headers, 1):
        cell = ws.cell(7, c, h)
        cell.fill = FILL_HEADER; cell.font = FONT_HDR; cell.border = BORDER_HEADER; cell.alignment = AL_CENTER
    ws.row_dimensions[7].height = 30

    start_r = 8
    end_r = start_r + len(STOCKS) - 1
    for i, s in enumerate(STOCKS):
        r = start_r + i
        s1_r = 8 + i
        s4_r = 7 + i
        ws.row_dimensions[r].height = 25
        fill = FILL_WHITE if i % 2 == 0 else FILL_ALT
        px_fmt = FMT_USD if s["currency"] == "USD" else FMT_KRW

        ws.cell(r, 1, f"={S4}!A{s4_r}").alignment = AL_CENTER
        ws.cell(r, 2, f"={S1}!C{s1_r}").alignment = AL_LEFT
        ws.cell(r, 3, f"={S1}!D{s1_r}").alignment = AL_CENTER
        ws.cell(r, 4, round(s["vol1y"], 4)).number_format = "0.0%"
        ws.cell(r, 5, round(s["r_port"], 4)).number_format = "+0.00;-0.00;0.00"
        ws.cell(r, 6, round(s["r_semi"], 4)).number_format = "+0.00;-0.00;0.00"
        ws.cell(r, 7, round(s["r_sox"], 4)).number_format = "+0.00;-0.00;0.00"
        ws.cell(r, 8, f"=IF(E{r}<0,1,IF(E{r}<=0.2,0.9,IF(E{r}<=0.3,0.8,0.65)))").number_format = '0.00"x"'

        # P0 1/4 Kelly & Final Weight
        er2_p0 = f"({S4}!I{s4_r}*({S1}!M{s1_r}+{S1}!I{s1_r})^2+{S4}!J{s4_r}*({S1}!N{s1_r}+{S1}!I{s1_r})^2+{S4}!K{s4_r}*({S1}!O{s1_r}+{S1}!I{s1_r})^2)"
        ws.cell(r, 9, f"=IF({S4}!N{s4_r}<=0,0,MIN(1,{S4}!N{s4_r}/{er2_p0})*$E$5)").number_format = "0.0%"
        ws.cell(r, 10, f"=IF(I{r}<=0,0,MIN($G$5,MIN(I{r},IF({S1}!O{s1_r}<0,$F$5/ABS({S1}!O{s1_r}),$G$5))*H{r}))").number_format = "0.0%"

        # P(1.0) with M5 dividend yield adjustment: div_adj = div * P0 / P10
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

        # P(1.5) with M5 dividend yield adjustment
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
            if c >= 4:
                cell.alignment = AL_RIGHT

    ws.conditional_formatting.add(f"E{start_r}:F{end_r}", CellIsRule(operator="greaterThanOrEqual", formula=["0.70"], fill=FILL_RED, font=FONT_RED))
    ws.conditional_formatting.add(f"E{start_r}:F{end_r}", CellIsRule(operator="lessThanOrEqual", formula=["0.35"], fill=FILL_GREEN, font=FONT_GREEN))
    ws.conditional_formatting.add(f"J{start_r}:J{end_r}", CellIsRule(operator="equal", formula=["0"], fill=FILL_RED, font=FONT_RED))
    ws.conditional_formatting.add(f"P{start_r}:P{end_r}", CellIsRule(operator="greaterThanOrEqual", formula=["0.04"], fill=FILL_GREEN, font=FONT_GREEN))

    # Section 2: 12x12 Pairwise Correlation Matrix Heatmap
    mr = end_r + 2
    ws.merge_cells(start_row=mr, start_column=1, end_row=mr, end_column=13)
    ws.cell(mr, 1, "2. 보유주 · 핵심 후보 12종 2개년 주간 수익률 상관계수 히트맵 (2024-12 ~ 2026-12 · 105주 | >=0.65 중복 경고 · <=0.25 분산 우수)")
    style_range(ws, 1, 13, mr, fill=FILL_BANNER, font=FONT_SEC, align=AL_LEFT)
    ws.row_dimensions[mr].height = 24

    top12 = [
        ("005930", "삼성전자"), ("005935", "삼성우"), ("000660", "SK하이닉스"),
        ("0167A0", "SOL ETF"), ("476260", "HANARO"), ("166090", "하나머티"),
        ("089970", "브이엠"), ("388210", "씨엠티엑스"), ("319660", "피에스케이"),
        ("MU", "Micron"), ("001040", "CJ(보유)"), ("028260", "삼성물산(보유)"),
    ]
    mr += 1
    ws.cell(mr, 1, "종목")
    for idx, (_, lbl) in enumerate(top12, 2):
        ws.cell(mr, idx, lbl)
    style_range(ws, 1, 13, mr, fill=FILL_HEADER, font=FONT_HDR, border=BORDER_HEADER, align=AL_CENTER)
    ws.row_dimensions[mr].height = 24

    cmat = corr_raw["matrix"]
    m_start = mr + 1
    for i, (rk, rlbl) in enumerate(top12):
        rr = m_start + i
        ws.row_dimensions[rr].height = 26
        ws.cell(rr, 1, rlbl).fill = FILL_SUB; ws.cell(rr, 1).font = FONT_HDR; ws.cell(rr, 1).border = BORDER_DATA; ws.cell(rr, 1).alignment = AL_CENTER
        for j, (ck, _) in enumerate(top12, 2):
            v = cmat.get(rk, {}).get(ck, 0.0)
            c = ws.cell(rr, j, v)
            c.number_format = "+0.00;-0.00;0.00"
            c.border = BORDER_DATA; c.alignment = AL_CENTER
            if rk == ck:
                c.fill = FILL_TOTAL; c.font = FONT_DATA_BOLD
            elif v >= 0.65:
                c.fill = FILL_RED; c.font = FONT_RED
            elif v <= 0.25:
                c.fill = FILL_GREEN; c.font = FONT_GREEN
            else:
                c.fill = FILL_WHITE; c.font = FONT_DATA

    # Section 3: N_eff Live Formula Table
    nr = m_start + len(top12) + 1
    ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=13)
    ws.cell(nr, 1, "3. 포트폴리오 조합별 실효 독립 베팅 수 (N_eff = N / [1 + (N-1)×평균상관]) 실시간 수식 검증")
    style_range(ws, 1, 13, nr, fill=FILL_BANNER, font=FONT_SEC, align=AL_LEFT)
    ws.row_dimensions[nr].height = 24

    nr += 1
    ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=4); ws.cell(nr, 1, "포트폴리오 조합 유형")
    ws.cell(nr, 5, "종목수(N)")
    ws.cell(nr, 6, "내부 평균상관")
    ws.cell(nr, 7, "N_eff (실효)")
    ws.cell(nr, 8, "분산 효율")
    ws.merge_cells(start_row=nr, start_column=9, end_row=nr, end_column=13); ws.cell(nr, 9, "CIO & 레드팀 분산 평가")
    style_range(ws, 1, 13, nr, fill=FILL_HEADER, font=FONT_HDR, border=BORDER_HEADER, align=AL_CENTER)
    ws.row_dimensions[nr].height = 24

    nt = final_model["neff_tests"]
    neff_rows = [
        ("현재 보유 메모리 4종 (삼성 + SKH + SOL + HANARO)", nt["current_held_4_memory"]["n"], nt["current_held_4_memory"]["avg_r"], "[위험] 4종 보유 중이나 실효 1.34개 투톱 몰빵 (SOL 중복 r=0.95)"),
        ("메모리 IDM 3사 집중 (삼성 + SKH + Micron)", nt["idm_3_concentrated"]["n"], nt["idm_3_concentrated"]["avg_r"], "[위험] 미국 MU 추가해도 실효 1.30개에 불과 (동일 P 팩터)"),
        ("핵심 바벨 4종 (SKH + 삼성우 + 브이엠 + 피에스케이)", nt["core_barbell_4"]["n"], nt["core_barbell_4"]["avg_r"], "[개선] 투톱+전공정 Q 바벨로 분산 효율 소폭 개선"),
        ("Q-사이클 분산 5종 (브이엠 + 피에스케이 + 하나머티 + 티에프이 + 한양)", nt["q_diversified_5"]["n"], nt["q_diversified_5"]["avg_r"], "[양호] 소부장 내부 분산 시 실효 1.85개 (단 본체 메모리와 연동)"),
        ("현재 보유 전체 7종 (반도체 4종 + 지주사 CJ·삼성물산·HDC)", nt["all_held_7_total"]["n"], nt["all_held_7_total"]["avg_r"], "[보통] 지주사 3종이 메모리와 낮은 상관으로 실효 2.29개 방어"),
        ("권고 리밸런싱 8종 (SOL 축소 + 지주 3종 + 브이엠·피에스케이 편입)", nt["held_7_trimmed_sol_plus_vm_psk"]["n"], nt["held_7_trimmed_sol_plus_vm_psk"]["avg_r"], "[최적] 중복 SOL 축소 후 Q-사이클 편입 시 N_eff 2.44개 개선 + 현금 방파제"),
    ]
    for i, (lbl, n_val, avg_r, note) in enumerate(neff_rows):
        rr = nr + 1 + i
        ws.row_dimensions[rr].height = 30
        fill = FILL_GREEN if "[최적]" in note else (FILL_RED if "[위험]" in note else (FILL_WHITE if i % 2 == 0 else FILL_ALT))
        ws.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=4); ws.cell(rr, 1, lbl)
        ws.cell(rr, 5, n_val)
        ws.cell(rr, 6, avg_r).number_format = "+0.000;-0.000;0.000"
        ws.cell(rr, 7, f"=E{rr}/(1+(E{rr}-1)*F{rr})").number_format = '0.00"개"'
        ws.cell(rr, 8, f"=G{rr}/E{rr}").number_format = "0.0%"
        ws.merge_cells(start_row=rr, start_column=9, end_row=rr, end_column=13); ws.cell(rr, 9, note)
        style_range(ws, 1, 13, rr, fill=fill, font=FONT_DATA, border=BORDER_DATA, align=AL_CENTER)
        ws.cell(rr, 1).alignment = AL_LEFT; ws.cell(rr, 1).font = FONT_DATA_BOLD
        ws.cell(rr, 7).font = FONT_DATA_BOLD
        ws.cell(rr, 9).alignment = AL_LEFT; ws.cell(rr, 9).font = FONT_DATA_BOLD

    widths = [11.5, 16, 10, 10, 11.5, 11.5, 10, 9.5, 10, 10, 12, 10.5, 10.5, 10, 10, 10, 11, 10]
    for col, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "D8"


def build_sheet7_rules(wb):
    ws = wb.create_sheet("규칙_산출근거")
    ws.views.sheetView[0].showGridLines = True
    max_col = 8

    add_banner(
        ws, max_col,
        "메모리 섹터 이중 앵커 규칙 · 독립 감사(R1~R5 · M1~M7) 정정 로그 · 19종 산출근거 & 1순위 Kill-Switch",
        "1:1 전담 헬륨 17인 → 독립 네온 포렌식 팩트체커(5 REJECT 재작업 완료) → 독립 네온 레드팀(-30%+ 프리모템) → 네온 CIO 최종 정본",
    )

    r = 4
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=max_col)
    ws.cell(r, 1, "1. 메모리 전용 보정 규칙 · 독립 네온 감사 정정(R1 ~ R5 · M1 ~ M7) & 연말 포트폴리오 스트레스 요약")
    style_range(ws, 1, max_col, r, fill=FILL_BANNER, font=FONT_SEC, align=AL_LEFT)
    ws.row_dimensions[r].height = 22

    rules = [
        ("기준일 · 매크로", "2026-12-24 마감 종가 · 12M (2026-12-25 ~ 2027-12-24) · USD/KRW 1,336.25원 · 미 10Y 5.03% · VIX 14.82 · SOX 9,743.25 · KOSPI 5,246.43"),
        ("이중 앵커 & 확률 규칙", "IDM: 27E 지배주주 BPS × P/B (주 앵커) + 28E 정규화 EPS × PER (보조 앵커, 괴리 ±10% 이내) | 소부장: 27E EPS × 할인 PER | 고정 확률 20/50/30"),
        ("치명 정정 R1 ~ R3", "R1: 삼성 3Q 지배순익 75.21조(44조 CIS 오기 제거) | R2: SKH 발행 706.80M주(830.5조)·자사주 17.93M주·유통 688.87M주·SK스퀘어 20.67% | R3: 삼성/우 PBR 유통 1.98x/1.69x 통일 & 12/28 배당 마감 명시"),
        ("치명 정정 R4 ~ R5", "R4: 하나머티리얼즈 베트남 USD 200M(2,608억) 연대보증 근거 rcpNo를 20261112000566(3Q 주석)으로 정정 | R5: 전 19종 20/50/30 통일 & CIO/레드팀 Override 로그 공개"),
        ("보완 반영 M1 ~ M7", "M1: SKH div 1% 전제·4Q 유출 ~45.3조 병기 | M2: fig01 상단 4패널 재크롭·fig03/11 각주 | M3: PSK 용인 1,800억 중 80% 차입 병기 | M5: 진입가 배당조정 & 원익QnC 드래그알롱 용어 정정"),
        ("레드팀 핵심 결론", "초안의 일괄 -30% Bear 앵커링 및 52W 저점 상회 오류를 전면 수정(-37 ~ -66% 현실화) → 현가 [선별/보유]는 SK하이닉스 1곳뿐. 보유 4종 N_eff=1.34 → 12/30 전 SOL 50% 현금화 권고"),
    ]
    for k, v in rules:
        r += 1
        ws.row_dimensions[r].height = 38
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        ws.cell(r, 1, k)
        style_range(ws, 1, 2, r, fill=FILL_ALT, font=FONT_DATA_BOLD, border=BORDER_DATA, align=AL_LEFT)
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=max_col)
        ws.cell(r, 3, v)
        style_range(ws, 3, max_col, r, fill=FILL_WHITE, font=FONT_DATA, border=BORDER_DATA, align=AL_LEFT)

    r += 2
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=max_col)
    ws.cell(r, 1, "2. 핵심 19개 대상 밸류에이션 공식 · Say-Do/감사 판정 · 레드팀 Bear 바닥 근거 · 1순위 Kill-Switch")
    style_range(ws, 1, max_col, r, fill=FILL_BANNER, font=FONT_SEC, align=AL_LEFT)
    ws.row_dimensions[r].height = 22

    r += 1
    ws.cell(r, 1, "순위"); ws.cell(r, 2, "종목명 (코드)"); ws.cell(r, 3, "감사 판정 / Say-Do"); ws.cell(r, 4, "밸류에이션 공식 & 순현금")
    ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6); ws.cell(r, 5, "레드팀 통합 Bear 바닥 근거 & Override 내역")
    ws.merge_cells(start_row=r, start_column=7, end_row=r, end_column=8); ws.cell(r, 7, "1순위 Kill-Switch (즉각 대응 임계선)")
    style_range(ws, 1, max_col, r, fill=FILL_HEADER, font=FONT_HDR, border=BORDER_HEADER, align=AL_CENTER)
    ws.row_dimensions[r].height = 24

    for idx, s in enumerate(STOCKS):
        r += 1
        ws.row_dimensions[r].height = 56
        fill = FILL_WHITE if idx % 2 == 0 else FILL_ALT
        ws.cell(r, 1, s["rank_rr"]).alignment = AL_CENTER
        ws.cell(r, 2, f"{s['name']} ({s['code']})").alignment = AL_LEFT
        ws.cell(r, 3, f"{s['audit_verdict']} | Say-Do: {s['say_do']}").alignment = AL_LEFT
        formula_txt = s["formula"].replace("4,629원) x PER 35.0배", "3,850원) x PER 42.0배")
        ws.cell(r, 4, f"{formula_txt} | 순현금: {s['net_cash_eok']:+,}억").alignment = AL_LEFT
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
        ws.cell(r, 5, s["rt_basis"]).alignment = AL_LEFT
        ws.merge_cells(start_row=r, start_column=7, end_row=r, end_column=8)
        ws.cell(r, 7, s["ks_1"]).alignment = AL_LEFT
        style_range(ws, 1, max_col, r, fill=fill, font=FONT_DATA, border=BORDER_DATA)
        ws.cell(r, 1).font = FONT_DATA_BOLD
        ws.cell(r, 2).font = FONT_DATA_BOLD
        if "REJECT" in s["audit_verdict"]:
            ws.cell(r, 3).fill = FILL_RED; ws.cell(r, 3).font = FONT_RED
        elif "COND" in s["audit_verdict"]:
            ws.cell(r, 3).fill = FILL_YELLOW; ws.cell(r, 3).font = FONT_YELLOW
        else:
            ws.cell(r, 3).fill = FILL_GREEN; ws.cell(r, 3).font = FONT_GREEN

    widths = [7, 21, 24, 36, 28, 28, 24, 24]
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
    print(f"Saved Upgraded 7-Sheet Memory Excel Simulator: {OUT_PATH} ({OUT_PATH.stat().st_size:,} bytes)")


if __name__ == "__main__":
    main()
