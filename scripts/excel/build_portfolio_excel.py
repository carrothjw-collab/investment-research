#!/usr/bin/env python3
"""
보유 7종목 + 지주사 비교·관찰 종목 시나리오(Bull/Base/Bear) 손익비·EV 시뮬레이터 엑셀 생성기.
- 모든 목표가 등락률, 손익비, EV, TSR EV, 포트폴리오 가중평균, 판정 상태, 민감도 표는 Excel 수식으로 작성됨.
- 파란 글씨/연노란 배경 셀(현재가, 목표가, 확률, 보유금액, 배당률)을 수정하면 즉시 전 시트가 재계산됨.
"""

from pathlib import Path
import json
import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

WORKDIR = Path(__file__).resolve().parents[2]
OUT_PATH = WORKDIR / "대시보드" / "보유종목_시나리오_손익비_시뮬레이터.xlsx"
REGISTRY_PATH = WORKDIR / "대시보드" / "universe_registry.json"
QUANT_PATH = WORKDIR / "scripts" / "logs" / "quant_snapshot_latest.json"


def load_ssot_and_quant() -> tuple[dict, dict, dict, dict, str]:
    reg = json.loads(REGISTRY_PATH.read_text(encoding="utf-8")) if REGISTRY_PATH.is_file() else {}
    reg_by_code = {x["code"]: x for x in reg.get("anchored_items", []) if x.get("code")}
    quant = json.loads(QUANT_PATH.read_text(encoding="utf-8")) if QUANT_PATH.is_file() else {}
    q_recs = quant.get("records", {})
    q_flows = quant.get("investor_flows", {})
    raw_date = str(quant.get("date") or reg.get("updated_at") or "2026-12-24").strip()
    if len(raw_date) == 8 and raw_date.isdigit():
        snap_date = f"{raw_date[:4]}-{raw_date[4:6]}-{raw_date[6:8]}"
    else:
        snap_date = raw_date[:10]
    return reg, reg_by_code, quant, {"records": q_recs, "flows": q_flows}, snap_date


def round_for_code(val: float, code: str):
    if code.isdigit() or code.endswith(".KS") or code.endswith(".KQ") or code == "0167A0" or code.endswith(".T"):
        return int(round(val))
    return round(float(val), 2)

# ── Palette & Styles ──────────────────────────────────────────────────────────
FONT_NAME = "Apple SD Gothic Neo"

NAVY = "1E293B"
BLUE_HEADER = "1E3A8A"
SUB_HEADER = "334155"
ACCENT_BLUE = "DBEAFE"
INPUT_BG = "FFFBEB"     # 연노란 (직접 수정 가능)
INPUT_FONT = "1D4ED8"   # 파란 글씨 (입력값)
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
DARK_BORDER = "64748B"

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

FONT_TITLE = Font(name=FONT_NAME, size=15, bold=True, color="FFFFFF")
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
FMT_MAN = "#,##0"


def apply_banner(ws, max_col: int, title: str, subtitle: str) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(row=1, column=1, value=title)
    c1.font = FONT_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 34

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(row=2, column=1, value=subtitle)
    c2.font = FONT_SUBTITLE
    c2.fill = FILL_BANNER
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True)
    ws.row_dimensions[2].height = 24


def build_portfolio_table(
    ws,
    start_row: int,
    rows_data: list[dict],
    global_prob_refs: tuple[str, str, str],
    include_portfolio_total: bool = True,
) -> tuple[int, int]:
    """
    시나리오 손익비 메인 테이블 작성.
    반환: (first_data_row, last_data_row)
    """
    headers = [
        ("종목명", 27),
        ("티커", 10),
        ("구분 / 전략", 18),
        ("현재가\n(원)", 12),
        ("보유금액\n(만 원)", 11),
        ("비중\n(%)", 8),
        ("배당률\n(예상 %)", 9),
        ("Bull\n목표가", 12),
        ("Base\n목표가", 12),
        ("Bear\n목표가", 12),
        ("Bull\n확률", 8.5),
        ("Base\n확률", 8.5),
        ("Bear\n확률", 8.5),
        ("확률\n합계", 8),
        ("Bull\n등락률", 9.5),
        ("Base\n등락률", 9.5),
        ("Bear\n등락률", 9.5),
        ("Base\n손익비", 9.5),
        ("Bull/Bear\n손익비", 10),
        ("기대주가\n(원)", 12),
        ("EV\n(배당 제외)", 10.5),
        ("TSR EV\n(배당 포함)", 10.5),
        ("규칙 판정\n(자동)", 13),
        ("목표가 공식 · 기준 메모", 34),
    ]

    for col_idx, (label, width) in enumerate(headers, start=1):
        cell = ws.cell(row=start_row, column=col_idx, value=label)
        cell.font = FONT_HDR
        cell.fill = FILL_HEADER
        cell.alignment = AL_CENTER
        cell.border = BORDER_HEADER
        cur_w = ws.column_dimensions[get_column_letter(col_idx)].width or 0
        if width > cur_w:
            ws.column_dimensions[get_column_letter(col_idx)].width = width
    ws.row_dimensions[start_row].height = 30

    first_row = start_row + 1
    last_row = first_row + len(rows_data) - 1
    g_bull, g_base, g_bear = global_prob_refs

    for i, item in enumerate(rows_data):
        r = first_row + i
        row_fill = FILL_WHITE if i % 2 == 0 else FILL_ALT
        ws.row_dimensions[r].height = 28

        # 텍스트 기본
        c_name = ws.cell(r, 1, item["name"])
        c_name.font = FONT_DATA_BOLD
        c_name.fill = row_fill
        c_name.alignment = AL_LEFT

        c_ticker = ws.cell(r, 2, item["ticker"])
        c_ticker.font = FONT_DATA
        c_ticker.fill = row_fill
        c_ticker.alignment = AL_CENTER

        c_cat = ws.cell(r, 3, item["category"])
        c_cat.font = FONT_DATA
        c_cat.fill = row_fill
        c_cat.alignment = AL_CENTER

        # 입력값 셀 (파란 글씨 / 연노란 배경)
        c_px = ws.cell(r, 4, item["price"])
        c_px.font, c_px.fill, c_px.alignment, c_px.number_format = FONT_INPUT, FILL_INPUT, AL_RIGHT, FMT_KRW

        c_amt = ws.cell(r, 5, item.get("amount", 0))
        c_amt.font, c_amt.fill, c_amt.alignment, c_amt.number_format = FONT_INPUT, FILL_INPUT, AL_RIGHT, FMT_MAN

        # 비중 (%)
        c_wt = ws.cell(r, 6, f"=IF(SUM($E${first_row}:$E${last_row})>0,E{r}/SUM($E${first_row}:$E${last_row}),0)")
        c_wt.font, c_wt.fill, c_wt.alignment, c_wt.number_format = FONT_DATA, row_fill, AL_RIGHT, FMT_PCT_PLAIN

        c_div = ws.cell(r, 7, item["div_yield"])
        c_div.font, c_div.fill, c_div.alignment, c_div.number_format = FONT_INPUT, FILL_INPUT, AL_RIGHT, FMT_PCT_PLAIN

        c_bull = ws.cell(r, 8, item["bull"])
        c_bull.font, c_bull.fill, c_bull.alignment, c_bull.number_format = FONT_INPUT, FILL_INPUT, AL_RIGHT, FMT_KRW

        c_base = ws.cell(r, 9, item["base"])
        c_base.font, c_base.fill, c_base.alignment, c_base.number_format = FONT_INPUT, FILL_INPUT, AL_RIGHT, FMT_KRW

        c_bear = ws.cell(r, 10, item["bear"])
        c_bear.font, c_bear.fill, c_bear.alignment, c_bear.number_format = FONT_INPUT, FILL_INPUT, AL_RIGHT, FMT_KRW

        # 확률 (기본적으로 글로벌 규칙 셀 참조 — 개별 셀 직접 덮어쓰기 가능)
        pb_val = item.get("p_bull", f"={g_bull}")
        pm_val = item.get("p_base", f"={g_base}")
        pr_val = item.get("p_bear", f"={g_bear}")
        for col_p, val_p in [(11, pb_val), (12, pm_val), (13, pr_val)]:
            cp = ws.cell(r, col_p, val_p)
            cp.font, cp.fill, cp.alignment, cp.number_format = FONT_INPUT, FILL_INPUT, AL_CENTER, FMT_PCT_PLAIN

        # 확률 합계
        c_psum = ws.cell(r, 14, f"=SUM(K{r}:M{r})")
        c_psum.font, c_psum.fill, c_psum.alignment, c_psum.number_format = FONT_DATA_BOLD, row_fill, AL_CENTER, FMT_PCT_PLAIN

        # 등락률
        c_ub = ws.cell(r, 15, f"=IF(D{r}>0,(H{r}-D{r})/D{r},0)")
        c_um = ws.cell(r, 16, f"=IF(D{r}>0,(I{r}-D{r})/D{r},0)")
        c_ur = ws.cell(r, 17, f"=IF(D{r}>0,(J{r}-D{r})/D{r},0)")
        for cu in (c_ub, c_um, c_ur):
            cu.font, cu.fill, cu.alignment, cu.number_format = FONT_DATA, row_fill, AL_RIGHT, FMT_PCT1

        # 손익비 (Base 상승률 / |Bear 하락률|, Bull / |Bear|)
        c_rr_base = ws.cell(r, 18, f'=IF(Q{r}<0,P{r}/ABS(Q{r}),"-")')
        c_rr_bull = ws.cell(r, 19, f'=IF(Q{r}<0,O{r}/ABS(Q{r}),"-")')
        for cr in (c_rr_base, c_rr_bull):
            cr.font, cr.fill, cr.alignment, cr.number_format = FONT_DATA_BOLD, row_fill, AL_RIGHT, FMT_RATIO

        # 기대주가
        c_epx = ws.cell(r, 20, f"=H{r}*K{r}+I{r}*L{r}+J{r}*M{r}")
        c_epx.font, c_epx.fill, c_epx.alignment, c_epx.number_format = FONT_DATA_BOLD, row_fill, AL_RIGHT, FMT_KRW

        # EV (배당 제외 / 포함)
        c_ev = ws.cell(r, 21, f"=O{r}*K{r}+P{r}*L{r}+Q{r}*M{r}")
        c_ev.font, c_ev.fill, c_ev.alignment, c_ev.number_format = FONT_DATA_BOLD, row_fill, AL_RIGHT, FMT_PCT1

        c_tsr = ws.cell(r, 22, f"=U{r}+G{r}")
        c_tsr.font, c_tsr.fill, c_tsr.alignment, c_tsr.number_format = FONT_DATA_BOLD, row_fill, AL_RIGHT, FMT_PCT1

        # 규칙 판정 (자동)
        c_judge = ws.cell(
            r,
            23,
            f'=IF(ABS(N{r}-1)>0.001,"확률합≠100%",IF(AND(U{r}>=0.15,ISNUMBER(R{r}),R{r}>=1.3),"적극/유지",IF(AND(U{r}>=0.05,ISNUMBER(R{r}),R{r}>=1),"선별/보유","조정대기/경계")))',
        )
        c_judge.font, c_judge.fill, c_judge.alignment = FONT_DATA_BOLD, row_fill, AL_CENTER

        c_memo = ws.cell(r, 24, item["memo"])
        c_memo.font, c_memo.fill, c_memo.alignment = FONT_NOTE, row_fill, AL_LEFT

        for col_idx in range(1, 25):
            ws.cell(r, col_idx).border = BORDER_DATA

    # 합계 / 포트폴리오 가중평균 행
    if include_portfolio_total:
        tr = last_row + 1
        ws.row_dimensions[tr].height = 26
        ws.cell(tr, 1, "포트폴리오 합계 / 가중평균").alignment = AL_LEFT
        ws.cell(tr, 2, f'=COUNTA(A{first_row}:A{last_row})&"종목"').alignment = AL_CENTER
        ws.cell(tr, 3, "보유금액 입력 시 가중").alignment = AL_CENTER
        ws.cell(tr, 5, f"=SUM(E{first_row}:E{last_row})").number_format = FMT_MAN
        ws.cell(tr, 6, f"=SUM(F{first_row}:F{last_row})").number_format = FMT_PCT_PLAIN
        # 보유금액 없으면 단순평균, 있으면 금액 가중평균
        ws.cell(tr, 7, f"=IF(E{tr}>0,SUMPRODUCT(F{first_row}:F{last_row},G{first_row}:G{last_row}),AVERAGE(G{first_row}:G{last_row}))").number_format = FMT_PCT_PLAIN
        ws.cell(tr, 11, f"=AVERAGE(K{first_row}:K{last_row})").number_format = FMT_PCT_PLAIN
        ws.cell(tr, 12, f"=AVERAGE(L{first_row}:L{last_row})").number_format = FMT_PCT_PLAIN
        ws.cell(tr, 13, f"=AVERAGE(M{first_row}:M{last_row})").number_format = FMT_PCT_PLAIN
        ws.cell(tr, 14, f"=SUM(K{tr}:M{tr})").number_format = FMT_PCT_PLAIN
        for col_t in (15, 16, 17, 21, 22):
            L = get_column_letter(col_t)
            ws.cell(tr, col_t, f"=IF($E${tr}>0,SUMPRODUCT($F${first_row}:$F${last_row},{L}{first_row}:{L}{last_row}),AVERAGE({L}{first_row}:{L}{last_row}))").number_format = FMT_PCT1
        ws.cell(tr, 18, f'=IF(Q{tr}<0,P{tr}/ABS(Q{tr}),"-")').number_format = FMT_RATIO
        ws.cell(tr, 19, f'=IF(Q{tr}<0,O{tr}/ABS(Q{tr}),"-")').number_format = FMT_RATIO
        ws.cell(tr, 23, f'=IF(E{tr}>0,"금액가중 기준","단순평균 기준")').alignment = AL_CENTER
        ws.cell(tr, 24, "E열(보유금액)에 실제 매입·평가액을 넣으면 가중 EV 자동 계산됨").alignment = AL_LEFT

        for col_idx in range(1, 25):
            cc = ws.cell(tr, col_idx)
            cc.fill = FILL_TOTAL
            cc.border = BORDER_TOTAL
            if col_idx in (5, 6, 7, 15, 16, 17, 18, 19, 21, 22):
                cc.alignment = AL_RIGHT
                cc.font = FONT_DATA_BOLD
            elif col_idx in (2, 3, 11, 12, 13, 14, 23):
                cc.alignment = AL_CENTER
                cc.font = FONT_DATA_BOLD
            elif col_idx == 24:
                cc.font = FONT_NOTE
            else:
                cc.font = FONT_DATA_BOLD

    # 조건부 서식
    rng_psum = f"N{first_row}:N{last_row}"
    ws.conditional_formatting.add(
        rng_psum,
        FormulaRule(formula=[f"ABS(N{first_row}-1)>0.001"], fill=FILL_RED, font=FONT_RED),
    )

    rng_rr = f"R{first_row}:R{last_row}"
    ws.conditional_formatting.add(rng_rr, CellIsRule(operator="greaterThanOrEqual", formula=["1.5"], fill=FILL_GREEN, font=FONT_GREEN))
    ws.conditional_formatting.add(rng_rr, CellIsRule(operator="between", formula=["1.0", "1.4999"], fill=FILL_YELLOW, font=FONT_YELLOW))
    ws.conditional_formatting.add(rng_rr, CellIsRule(operator="lessThan", formula=["1.0"], fill=FILL_RED, font=FONT_RED))

    rng_ev = f"U{first_row}:V{last_row}"
    ws.conditional_formatting.add(rng_ev, CellIsRule(operator="greaterThanOrEqual", formula=["0.15"], fill=FILL_GREEN, font=FONT_GREEN))
    ws.conditional_formatting.add(rng_ev, CellIsRule(operator="between", formula=["0.05", "0.1499"], fill=FILL_YELLOW, font=FONT_YELLOW))
    ws.conditional_formatting.add(rng_ev, CellIsRule(operator="lessThan", formula=["0.05"], fill=FILL_RED, font=FONT_RED))

    rng_judge = f"W{first_row}:W{last_row}"
    ws.conditional_formatting.add(rng_judge, CellIsRule(operator="equal", formula=['"적극/유지"'], fill=FILL_GREEN, font=FONT_GREEN))
    ws.conditional_formatting.add(rng_judge, CellIsRule(operator="equal", formula=['"선별/보유"'], fill=FILL_YELLOW, font=FONT_YELLOW))
    ws.conditional_formatting.add(rng_judge, CellIsRule(operator="equal", formula=['"조정대기/경계"'], fill=FILL_RED, font=FONT_RED))

    return first_row, last_row


def build_workbook() -> Path:
    reg, reg_by_code, quant, qmap, snap_date = load_ssot_and_quant()
    q_recs = qmap["records"]
    q_flows = qmap["flows"]
    mmdd = f"{snap_date[5:7]}/{snap_date[8:10]}"

    def sync_item(item: dict, use_registry_targets: bool = True) -> dict:
        code = item["ticker"]
        out = dict(item)
        rec = q_recs.get(code)
        if rec and rec.get("price") is not None:
            out["price"] = round_for_code(rec["price"], code)
        elif code in reg_by_code and reg_by_code[code].get("anchor_price"):
            out["price"] = round_for_code(reg_by_code[code]["anchor_price"], code)
        if use_registry_targets and code in reg_by_code:
            rx = reg_by_code[code]
            out["bull"] = round_for_code(rx["bull"], code)
            out["base"] = round_for_code(rx["base"], code)
            out["bear"] = round_for_code(rx["bear"], code)
            out["div_yield"] = float(rx.get("div_yield", out.get("div_yield", 0.0)))
        return out

    wb = openpyxl.Workbook()

    # ══════════════════════════════════════════════════════════════════════════
    # Sheet 1: 보유종목_시뮬레이터 (메인 대시보드)
    # ══════════════════════════════════════════════════════════════════════════
    ws1 = wb.active
    ws1.title = "보유종목_시뮬레이터"
    ws1.views.sheetView[0].showGridLines = True

    apply_banner(
        ws1,
        24,
        "보유 7종목 12개월 시나리오 · 손익비 · EV 시뮬레이터 (SSOT 앵커 동기화)",
        f"기준일: {snap_date} 최신 종가 (quant_snapshot 자동 연동)  |  목표가: universe_registry.json 정본 잠금(20/50/30 통일)  |  파란 글씨·연노란 셀 수정 시 전 시트 자동 재계산",
    )

    # 글로벌 기본 확률 컨트롤 박스 (Row 4 ~ 5)
    ws1.row_dimensions[3].height = 8
    ws1.merge_cells("A4:C4")
    lbl = ws1.cell(4, 1, "공통 고정 확률 규칙 (수정 시 전 종목 반영)")
    lbl.font = FONT_HDR
    lbl.fill = FILL_SUB
    lbl.alignment = AL_CENTER
    lbl.border = BORDER_HEADER

    g_labels = [(4, "Bull 확률"), (5, "Base 확률"), (6, "Bear 확률"), (7, "합계 체크"), (8, "규칙 상태")]
    for col_idx, txt in g_labels:
        c = ws1.cell(4, col_idx, txt)
        c.font = FONT_HDR
        c.fill = FILL_SUB
        c.alignment = AL_CENTER
        c.border = BORDER_HEADER

    ws1.merge_cells("A5:C5")
    g_desc = ws1.cell(5, 1, "보수 기준점: 20% / 50% / 30%  (대칭 테스트: 25% / 50% / 25%)")
    g_desc.font = FONT_NOTE
    g_desc.fill = FILL_ALT
    g_desc.alignment = AL_CENTER
    g_desc.border = BORDER_DATA

    # 실제 글로벌 확률 입력 셀: D5=Bull, E5=Base, F5=Bear
    for col_idx, val in [(4, 0.20), (5, 0.50), (6, 0.30)]:
        cg = ws1.cell(5, col_idx, val)
        cg.font, cg.fill, cg.alignment, cg.number_format, cg.border = FONT_INPUT, FILL_INPUT, AL_CENTER, FMT_PCT_PLAIN, BORDER_DATA

    c_gsum = ws1.cell(5, 7, "=SUM(D5:F5)")
    c_gsum.font, c_gsum.fill, c_gsum.alignment, c_gsum.number_format, c_gsum.border = FONT_DATA_BOLD, FILL_WHITE, AL_CENTER, FMT_PCT_PLAIN, BORDER_DATA

    c_gstat = ws1.cell(5, 8, '=IF(ABS(G5-1)>0.001,"100% 아님",IF(D5>0.3,"Bull 30% 초과","규칙 준수"))')
    c_gstat.font, c_gstat.fill, c_gstat.alignment, c_gstat.border = FONT_GREEN, FILL_GREEN, AL_CENTER, BORDER_DATA
    ws1.conditional_formatting.add("G5", FormulaRule(formula=["ABS(G5-1)>0.001"], fill=FILL_RED, font=FONT_RED))
    ws1.conditional_formatting.add("H5", FormulaRule(formula=["OR(ABS(G5-1)>0.001,D5>0.3)"], fill=FILL_YELLOW, font=FONT_YELLOW))

    # 범례 안내 (Row 5 오른쪽)
    ws1.merge_cells("J4:X5")
    legend = ws1.cell(
        4,
        10,
        "판정 기준 (자동):  [적극/유지] EV(배당 제외) ≥ +15.0% AND Base 손익비 ≥ 1.30배   |   "
        "[선별/보유] EV ≥ +5.0% AND Base 손익비 ≥ 1.00배   |   "
        "[조정대기/경계] 그 미만 또는 하방 리스크 우세\n"
        "개별 종목 확률(K~M열)은 공통 셀($D$5~$F$5)을 참조함. DART 확정 공시·시행령 발표로 특정 종목만 확률을 조정할 때는 해당 셀에 직접 숫자를 덮어쓰면 됨.",
    )
    legend.font = FONT_NOTE
    legend.fill = FILL_ALT
    legend.alignment = AL_LEFT
    legend.border = BORDER_DATA
    ws1.row_dimensions[4].height = 20
    ws1.row_dimensions[5].height = 22
    ws1.row_dimensions[6].height = 8

    # 보유 7종목 데이터 (universe_registry.json SSOT + 최신 종가 자동 동기화)
    held_stocks = [
        sync_item({
            "name": "삼성전자",
            "ticker": "005930",
            "category": "메모리 / 자산·수익",
            "price": 183900,
            "amount": 0,
            "div_yield": 0.025,
            "bull": 308000,
            "base": 232000,
            "bear": 115000,
            "memo": "12/27 정본(SSOT): 27E BPS 133.3k×1.74x (28E 정규화 EPS×7.0x)",
        }),
        sync_item({
            "name": "SK하이닉스",
            "ticker": "000660",
            "category": "메모리 / 성장가치",
            "price": 1175000,
            "amount": 0,
            "div_yield": 0.01,
            "bull": 2400000,
            "base": 1620000,
            "bear": 680000,
            "memo": "12/27 정본(SSOT): 독립 포렌식(R1~R6)+레드팀 Bear 68만 교정",
        }),
        sync_item({
            "name": "HANARO 반도체핵심공정주도주",
            "ticker": "476260",
            "category": "ETF(소부장) / 성장",
            "price": 9035,
            "amount": 0,
            "div_yield": 0.005,
            "bull": 14800,
            "base": 11100,
            "bear": 5250,
            "memo": "12/27 정본(SSOT): 메모리 2사 CapEx 연동 소부장 분산 ETF",
        }),
        sync_item({
            "name": "SOL AI반도체TOP2플러스",
            "ticker": "0167A0",
            "category": "ETF(TOP2+기판)",
            "price": 12240,
            "amount": 0,
            "div_yield": 0.008,
            "bull": 21200,
            "base": 15600,
            "bear": 7100,
            "memo": "12/27 정본(SSOT): 하이닉스·삼성 ~53%+SK스퀘어·기판·장비 10종 압축",
        }),
        sync_item({
            "name": "CJ",
            "ticker": "001040",
            "category": "지주사 / 성장가치",
            "price": 124900,
            "amount": 0,
            "div_yield": 0.0265,
            "bull": 235000,
            "base": 180000,
            "bear": 95000,
            "memo": "12/24 정본 SOTP(올리브영 66.06% 통일 · 20/50/30 교차비교 통일)",
        }),
        sync_item({
            "name": "삼성물산",
            "ticker": "028260",
            "category": "지주사 / 자산·수익",
            "price": 321000,
            "amount": 0,
            "div_yield": 0.0255,
            "bull": 510000,
            "base": 440000,
            "bear": 250000,
            "memo": "12/24 정본 SOTP(유안타 TP 44만 · 26F DPS 8,200원 · 20/50/30 통일)",
        }),
        sync_item({
            "name": "HDC",
            "ticker": "012630",
            "category": "지주사 / 자산·수익",
            "price": 23750,
            "amount": 0,
            "div_yield": 0.019,
            "bull": 42400,
            "base": 30300,
            "bear": 18800,
            "memo": "12/24 정본 PBR 밴드(BPS 67,286 · 20/50/30 통일)",
        }),
    ]

    first_r, last_r = build_portfolio_table(
        ws1,
        start_row=7,
        rows_data=held_stocks,
        global_prob_refs=("$D$5", "$E$5", "$F$5"),
        include_portfolio_total=True,
    )

    # 차트 영역 (보유종목 등락률 · EV 비교)
    chart_row = last_r + 3
    ch = BarChart()
    ch.type = "col"
    ch.grouping = "clustered"
    ch.title = "보유 7종목 시나리오별 등락률 vs 확률가중 EV (배당 제외)"
    ch.y_axis.title = "수익률 (%)"
    ch.y_axis.number_format = "0%"
    ch.y_axis.majorGridlines = openpyxl.chart.axis.ChartLines()
    ch.style = 10
    ch.width = 27
    ch.height = 11.5

    cats = Reference(ws1, min_col=1, min_row=first_r, max_row=last_r)
    data_ref = Reference(ws1, min_col=15, max_col=17, min_row=7, max_row=last_r)
    ev_ref = Reference(ws1, min_col=21, max_col=21, min_row=7, max_row=last_r)
    ch.add_data(data_ref, titles_from_data=True)
    ch.add_data(ev_ref, titles_from_data=True)
    ch.set_categories(cats)

    series_colors = ["16A34A", "2563EB", "DC2626", "0F172A"]
    for s, col_hex in zip(ch.series, series_colors):
        s.graphicalProperties.solidFill = col_hex
    ch.legend.position = "b"
    ws1.add_chart(ch, f"A{chart_row}")

    # 우측 미니 포트폴리오 체크 박스 (N ~ X)
    ws1.merge_cells(f"O{chart_row}:X{chart_row}")
    hdr_box = ws1.cell(chart_row, 15, "[사용 팁 & 현재 고정 규칙 핵심 요약]")
    hdr_box.font = FONT_HDR
    hdr_box.fill = FILL_SUB
    hdr_box.alignment = AL_LEFT
    hdr_box.border = BORDER_HEADER

    tips = [
        "1. 보유금액(E8:E14)에 실제 평가액(만 원)을 입력하면 비중(F열)과 포트폴리오 가중 EV(15행)가 즉시 계산됨.",
        "2. D5:F5(20% / 50% / 30%)를 25% / 50% / 25%로 바꾸면 전 종목과 지주사비교 시트가 한 번에 대칭 확률로 재계산됨.",
        "3. 파란 글씨 셀(현재가·목표가·배당률)만 수정하면 됨. 특히 '현재가'에 본인 매입 평균단가를 넣으면 내 평단 기준 손익비가 바로 나옴.",
        "4. 삼성전자(005930)·SK하이닉스(000660)·ETF 2종은 반도체 연동 비중이 높으므로, 지주사(CJ·삼성물산·HDC)와의 상관관계(삼성물산↔전자)를 함께 확인함.",
        "5. 확인 규칙: 보수 확률(20/50/30)에서도 EV ≥ +15% AND Base 손익비 ≥ 1.30배를 유지하는지 점검할 것.",
        "6. 두산(000150) 등 미보유 지주사 5종목과 매도/관찰 종목(티엘비·파마리서치)은 [지주사비교_관찰종목] 시트에서 동일 규칙으로 비교 가능함.",
        "7. 확률 민감도 매트릭스는 [확률민감도_비교] 시트에서 종목별로 즉시 확인할 수 있음.",
    ]
    for idx_t, t_txt in enumerate(tips, start=1):
        rr = chart_row + idx_t
        ws1.merge_cells(f"O{rr}:X{rr}")
        ct = ws1.cell(rr, 15, t_txt)
        ct.font = FONT_DATA
        ct.fill = FILL_WHITE if idx_t % 2 == 1 else FILL_ALT
        ct.alignment = AL_LEFT
        ct.border = BORDER_DATA
        ws1.row_dimensions[rr].height = 24

    ws1.freeze_panes = "D8"

    # ══════════════════════════════════════════════════════════════════════════
    # Sheet 2: 지주사비교_관찰종목
    # ══════════════════════════════════════════════════════════════════════════
    ws2 = wb.create_sheet("지주사비교_관찰종목")
    ws2.views.sheetView[0].showGridLines = True

    apply_banner(
        ws2,
        24,
        "미보유 지주사 5종목 · 매도/관찰 2종목 시나리오 비교 (고정 규칙 적용)",
        f"보유종목_시뮬레이터의 공통 확률($D$5:$F$5 = 20%/50%/30%)에 자동 연동됨  |  현재가: {snap_date} 최신 종가 · 목표가: universe_registry.json 정본",
    )
    ws2.row_dimensions[3].height = 8

    ws2.merge_cells("A4:F4")
    c_link_lbl = ws2.cell(4, 1, "공통 확률 연동 (보유종목_시뮬레이터!D5:F5)")
    c_link_lbl.font, c_link_lbl.fill, c_link_lbl.alignment, c_link_lbl.border = FONT_HDR, FILL_SUB, AL_CENTER, BORDER_HEADER
    for col_i, ref, nm in [(7, "='보유종목_시뮬레이터'!D5", "Bull"), (8, "='보유종목_시뮬레이터'!E5", "Base"), (9, "='보유종목_시뮬레이터'!F5", "Bear")]:
        ws2.cell(4, col_i, nm).font = FONT_HDR
        ws2.cell(4, col_i).fill = FILL_SUB
        ws2.cell(4, col_i).alignment = AL_CENTER
        ws2.cell(4, col_i).border = BORDER_HEADER
        cr = ws2.cell(5, col_i, ref)
        cr.font, cr.fill, cr.alignment, cr.number_format, cr.border = FONT_DATA_BOLD, FILL_TOTAL, AL_CENTER, FMT_PCT_PLAIN, BORDER_DATA
    ws2.merge_cells("A5:F5")
    c_note2 = ws2.cell(5, 1, "공통 확률을 바꾸려면 1번 시트 [보유종목_시뮬레이터]의 D5:F5를 수정하세요. 개별 종목만 바꾸려면 아래 K~M열에 직접 입력.")
    c_note2.font, c_note2.fill, c_note2.alignment, c_note2.border = FONT_NOTE, FILL_ALT, AL_LEFT, BORDER_DATA
    ws2.row_dimensions[4].height = 20
    ws2.row_dimensions[5].height = 22
    ws2.row_dimensions[6].height = 8

    compare_stocks = [
        sync_item({
            "name": "한솔홀딩스",
            "ticker": "004150",
            "category": "지주사(미보유)",
            "price": 3510,
            "amount": 0,
            "div_yield": 0.0372,
            "bull": 5200,
            "base": 4400,
            "bear": 2900,
            "memo": "12/24 정본(BNK 보수 NAV 4,325원 · 배당 3.7% · 20/50/30 통일)",
        }),
        sync_item({
            "name": "두산",
            "ticker": "000150",
            "category": "지주사(고베타)",
            "price": 670000,
            "amount": 0,
            "div_yield": 0.0105,
            "bull": 1650000,
            "base": 1011000,
            "bear": 408000,
            "memo": "DART 정정 SOTP(우선주 428만주 차감 미반영 주의 · 20/50/30 통일)",
        }),
        sync_item({
            "name": "삼성화재",
            "ticker": "000810",
            "category": "금융·지주(미보유)",
            "price": 599000,
            "amount": 0,
            "div_yield": 0.0478,
            "bull": 840000,
            "base": 740000,
            "bear": 490000,
            "memo": "iM TP 74만 · 캐노피우스 2.26조 유출 체크 · 20/50/30 통일",
        }),
        sync_item({
            "name": "F&F홀딩스",
            "ticker": "007700",
            "category": "지주사(대기)",
            "price": 21350,
            "amount": 0,
            "div_yield": 0.0239,
            "bull": 30400,
            "base": 24900,
            "bear": 17400,
            "memo": "PBR 0.29/0.41/0.50x(테일러메이드 불행사 확정 · 20/50/30 통일)",
        }),
        sync_item({
            "name": "농심홀딩스",
            "ticker": "072710",
            "category": "지주사(관망)",
            "price": 101900,
            "amount": 0,
            "div_yield": 0.0294,
            "bull": 140000,
            "base": 115000,
            "bear": 82000,
            "memo": "12/24 정본(결산배당 3,000원 초과 확인 대기 · 20/50/30 통일)",
        }),
        sync_item({
            "name": "티엘비 (관찰)",
            "ticker": "356860",
            "category": "PCB(12/24 매도)",
            "price": 44750,
            "amount": 0,
            "div_yield": 0.005,
            "bull": 68000,
            "base": 56000,
            "bear": 34000,
            "memo": "PCB 정본 연동(12/24 매도 관찰 · 1/10 대만 ABF 월매출 대기)",
        }),
        sync_item({
            "name": "파마리서치 (관찰)",
            "ticker": "214450",
            "category": "에스테틱(기매도)",
            "price": 223000,
            "amount": 0,
            "div_yield": 0.008,
            "bull": 350000,
            "base": 290000,
            "bear": 175000,
            "memo": "보수 예시(자유 수정) · 기매도 관찰 · 미국 아마존/리플로라 추세 확인",
        }, use_registry_targets=False),
    ]

    build_portfolio_table(
        ws2,
        start_row=7,
        rows_data=compare_stocks,
        global_prob_refs=("'보유종목_시뮬레이터'!$D$5", "'보유종목_시뮬레이터'!$E$5", "'보유종목_시뮬레이터'!$F$5"),
        include_portfolio_total=False,
    )
    ws2.freeze_panes = "D8"

    # ══════════════════════════════════════════════════════════════════════════
    # Sheet 3: 확률민감도_비교
    # ══════════════════════════════════════════════════════════════════════════
    ws3 = wb.create_sheet("확률민감도_비교")
    ws3.views.sheetView[0].showGridLines = True

    apply_banner(
        ws3,
        11,
        "확률 민감도 매트릭스 — 확률을 보수적으로 낮춰도 EV가 버티는가?",
        "모든 숫자는 [보유종목_시뮬레이터] 시트의 현재가·목표가와 실시간 연동됨  |  목표가가 같아도 확률 가정에 따라 EV가 얼마나 흔들리는지 즉시 점검",
    )
    ws3.row_dimensions[3].height = 8

    sens_headers = [
        ("종목명", 25),
        ("현재가\n(원)", 12),
        ("Bull\n등락률", 10),
        ("Base\n등락률", 10),
        ("Bear\n등락률", 10),
        ("Base\n손익비", 10),
        ("초보수 EV\n(10/50/40)", 13),
        ("보수 기본 EV\n(20/50/30)", 13),
        ("대칭 EV\n(25/50/25)", 13),
        ("낙관 EV\n(35/45/20)", 13),
        ("내성 판정\n(초보수 EV>0 & Base≥1.3x)", 24),
    ]
    for col_i, (label, w) in enumerate(sens_headers, start=1):
        ch3 = ws3.cell(4, col_i, label)
        ch3.font, ch3.fill, ch3.alignment, ch3.border = FONT_HDR, FILL_HEADER, AL_CENTER, BORDER_HEADER
        ws3.column_dimensions[get_column_letter(col_i)].width = w
    ws3.row_dimensions[4].height = 30

    for i in range(len(held_stocks)):
        src_r = 8 + i
        r = 5 + i
        rf = FILL_WHITE if i % 2 == 0 else FILL_ALT
        ws3.row_dimensions[r].height = 24

        ws3.cell(r, 1, f"='보유종목_시뮬레이터'!A{src_r}").font = FONT_DATA_BOLD
        ws3.cell(r, 1).alignment = AL_LEFT
        ws3.cell(r, 2, f"='보유종목_시뮬레이터'!D{src_r}").number_format = FMT_KRW
        ws3.cell(r, 3, f"='보유종목_시뮬레이터'!O{src_r}").number_format = FMT_PCT1
        ws3.cell(r, 4, f"='보유종목_시뮬레이터'!P{src_r}").number_format = FMT_PCT1
        ws3.cell(r, 5, f"='보유종목_시뮬레이터'!Q{src_r}").number_format = FMT_PCT1
        ws3.cell(r, 6, f"='보유종목_시뮬레이터'!R{src_r}").number_format = FMT_RATIO

        # 4가지 확률 체제 EV
        ws3.cell(r, 7, f"=0.10*C{r}+0.50*D{r}+0.40*E{r}").number_format = FMT_PCT1
        ws3.cell(r, 8, f"=0.20*C{r}+0.50*D{r}+0.30*E{r}").number_format = FMT_PCT1
        ws3.cell(r, 9, f"=0.25*C{r}+0.50*D{r}+0.25*E{r}").number_format = FMT_PCT1
        ws3.cell(r, 10, f"=0.35*C{r}+0.45*D{r}+0.20*E{r}").number_format = FMT_PCT1

        ws3.cell(
            r,
            11,
            f'=IF(AND(G{r}>0,ISNUMBER(F{r}),F{r}>=1.3),"매우 견고 (하방 방어 우수)",IF(H{r}>=0.10,"보통 (가격 조정 대기 유리)","취약 (목표가·진입가 재점검)"))',
        ).alignment = AL_CENTER

        for col_i in range(1, 12):
            cell = ws3.cell(r, col_i)
            cell.fill = rf
            cell.border = BORDER_DATA
            if col_i in (2, 3, 4, 5, 6, 7, 8, 9, 10):
                cell.alignment = AL_RIGHT
                cell.font = FONT_DATA_BOLD if col_i in (6, 8) else FONT_DATA
            elif col_i == 11:
                cell.font = FONT_DATA_BOLD

    ws3.conditional_formatting.add("G5:J11", CellIsRule(operator="greaterThanOrEqual", formula=["0.15"], fill=FILL_GREEN, font=FONT_GREEN))
    ws3.conditional_formatting.add("G5:J11", CellIsRule(operator="between", formula=["0.05", "0.1499"], fill=FILL_YELLOW, font=FONT_YELLOW))
    ws3.conditional_formatting.add("G5:J11", CellIsRule(operator="lessThan", formula=["0.05"], fill=FILL_RED, font=FONT_RED))

    # 손익비 1.5배가 나오는 목표 매수가(진입 가격) 역산표!
    sr_title = 14
    ws3.merge_cells(f"A{sr_title}:K{sr_title}")
    st = ws3.cell(sr_title, 1, "[역산 계산기] 목표한 Base 손익비(1.5배 · 2.0배)를 확보하는 최대 진입 가격")
    st.font, st.fill, st.alignment, st.border = FONT_HDR, FILL_SUB, AL_LEFT, BORDER_HEADER
    ws3.row_dimensions[sr_title].height = 24

    inv_headers = [
        "종목명",
        "현재가\n(원)",
        "Base\n목표가",
        "Bear\n목표가",
        "손익비 1.0배\n진입가",
        "손익비 1.5배\n진입가",
        "손익비 2.0배\n진입가",
        "현재가 대비\n(1.5배까지 %)",
        "현재가 대비\n(2.0배까지 %)",
        "EV=0% Bear값\n(음수=0원도 EV+)",
        "실전 해석",
    ]
    for col_i, txt in enumerate(inv_headers, start=1):
        cc = ws3.cell(sr_title + 1, col_i, txt)
        cc.font, cc.fill, cc.alignment, cc.border = FONT_HDR, FILL_HEADER, AL_CENTER, BORDER_HEADER
    ws3.row_dimensions[sr_title + 1].height = 28

    # 수학 유도: (Base - P)/(P - Bear) = k  =>  P = (Base + k*Bear)/(1 + k)
    for i in range(len(held_stocks)):
        src_r = 8 + i
        r = sr_title + 2 + i
        rf = FILL_WHITE if i % 2 == 0 else FILL_ALT
        ws3.row_dimensions[r].height = 23

        ws3.cell(r, 1, f"='보유종목_시뮬레이터'!A{src_r}").font = FONT_DATA_BOLD
        ws3.cell(r, 1).alignment = AL_LEFT
        ws3.cell(r, 2, f"='보유종목_시뮬레이터'!D{src_r}").number_format = FMT_KRW
        ws3.cell(r, 3, f"='보유종목_시뮬레이터'!I{src_r}").number_format = FMT_KRW
        ws3.cell(r, 4, f"='보유종목_시뮬레이터'!J{src_r}").number_format = FMT_KRW
        ws3.cell(r, 5, f"=(C{r}+1.0*D{r})/(1+1.0)").number_format = FMT_KRW
        ws3.cell(r, 6, f"=(C{r}+1.5*D{r})/(1+1.5)").number_format = FMT_KRW
        ws3.cell(r, 7, f"=(C{r}+2.0*D{r})/(1+2.0)").number_format = FMT_KRW
        ws3.cell(r, 8, f"=IF(B{r}>0,(F{r}-B{r})/B{r},0)").number_format = FMT_PCT1
        ws3.cell(r, 9, f"=IF(B{r}>0,(G{r}-B{r})/B{r},0)").number_format = FMT_PCT1
        # EV=0%가 되는 Bear 하한 (공통 확률 D5:F5 기준): X = (P - Bull확률*Bull - Base확률*Base) / Bear확률
        ws3.cell(r, 10, f"=IF('보유종목_시뮬레이터'!$F$5>0,(B{r}-'보유종목_시뮬레이터'!$D$5*'보유종목_시뮬레이터'!H{src_r}-'보유종목_시뮬레이터'!$E$5*'보유종목_시뮬레이터'!I{src_r})/'보유종목_시뮬레이터'!$F$5,0)").number_format = FMT_KRW
        ws3.cell(r, 11, f'=IF(B{r}<=G{r},"2.0배+ 진입구간",IF(B{r}<=F{r},"1.5배+ 진입구간","조정 대기권"))').alignment = AL_CENTER

        for col_i in range(1, 12):
            cc = ws3.cell(r, col_i)
            cc.fill = rf
            cc.border = BORDER_DATA
            if col_i in range(2, 11):
                cc.alignment = AL_RIGHT
                cc.font = FONT_DATA_BOLD if col_i in (6, 7) else FONT_DATA
            elif col_i == 11:
                cc.font = FONT_DATA_BOLD

    ws3.conditional_formatting.add("K5:K11", CellIsRule(operator="equal", formula=['"매우 견고 (하방 방어 우수)"'], fill=FILL_GREEN, font=FONT_GREEN))
    ws3.conditional_formatting.add("K5:K11", CellIsRule(operator="equal", formula=['"보통 (가격 조정 대기 유리)"'], fill=FILL_YELLOW, font=FONT_YELLOW))
    ws3.conditional_formatting.add("K5:K11", CellIsRule(operator="equal", formula=['"취약 (목표가·진입가 재점검)"'], fill=FILL_RED, font=FONT_RED))

    # 참고 차트: 확률 체제별 EV 비교
    ch3 = BarChart()
    ch3.type = "col"
    ch3.grouping = "clustered"
    ch3.title = "확률 가정별 EV 비교 (10/50/40 vs 20/50/30 vs 25/50/25 vs 35/45/20)"
    ch3.y_axis.number_format = "0%"
    ch3.width = 25
    ch3.height = 10.5
    ch3.add_data(Reference(ws3, min_col=7, max_col=10, min_row=4, max_row=11), titles_from_data=True)
    ch3.set_categories(Reference(ws3, min_col=1, min_row=5, max_row=11))
    for s, col_hex in zip(ch3.series, ["94A3B8", "2563EB", "0D9488", "F59E0B"]):
        s.graphicalProperties.solidFill = col_hex
    ch3.legend.position = "b"
    ws3.add_chart(ch3, "A25")

    ws3.freeze_panes = "B5"

    # ══════════════════════════════════════════════════════════════════════════
    # Sheet 4: 규칙_산출근거
    # ══════════════════════════════════════════════════════════════════════════
    ws4 = wb.create_sheet("규칙_산출근거")
    ws4.views.sheetView[0].showGridLines = True

    apply_banner(
        ws4,
        5,
        "목표가 · 확률 고정 규칙 & 종목별 데이터 출처 정리",
        "작성일: 2026-12-24  |  모든 시나리오 수치는 배당 제외 주가 등락률 기준이며, 배당수익률은 별도 TSR EV로 분리 합산함",
    )
    ws4.row_dimensions[3].height = 8

    rules_headers = [("구분", 20), ("핵심 고정 규칙", 44), ("허용 / 금지 사항", 36), ("실전 적용 예시", 34), ("비고", 22)]
    for col_i, (label, w) in enumerate(rules_headers, start=1):
        c = ws4.cell(4, col_i, label)
        c.font, c.fill, c.alignment, c.border = FONT_HDR, FILL_HEADER, AL_CENTER, BORDER_HEADER
        ws4.column_dimensions[get_column_letter(col_i)].width = w
    ws4.row_dimensions[4].height = 26

    rules_rows = [
        ("1. 목표가 산정 공식", "이익주(삼성전자·하이닉스): 예상 EPS × PER\n저PBR주(HDC·한솔): BPS × PBR\n지주사(CJ·삼성물산): NAV × (1 − 할인율)", "금지: 6개월/12개월 혼용, Bull/Bear 간 다른 분모·지분율 사용", "CJ 올리브영 지분율은 Bull·Base·Bear 모두 자사주 제외 66.06%로 통일", "과거 밴드·업종 중앙값 우선"),
        ("2. 기본 확률 고정", "모든 종목 초기값: Bull 20% / Base 50% / Bear 30%\n(대칭 비교 시 25% / 50% / 25% 사용)", "상한 규칙: Bull ≤ 30%, Base + Bear ≥ 70%\n금지: 보유 종목 확증 편향으로 Bull 올리기", "보유종목_시뮬레이터 D5:F5 한 곳에서 전 종목 확률 일괄 관리", "시트3에서 4가지 체제 즉시 비교"),
        ("3. 확률 변경 조건", "공식 1차 근거(DART 공시·법 시행령 확정·대형 계약 종결) 발생 시에만 5 ~ 10%p 조정 허용", "금지: 세미나 추정·루머·미확인 행동주의 5% 설로 확률 상향", "예: 27.1월 시행령 산업재 확정 시 HDC Bull 상향 검토", "변경 시 사유·날짜 메모 필수"),
        ("4. 배당(TSR) 분리", "기본 EV와 손익비는 '주가 등락률'만으로 계산하고, 예상 배당수익률은 별도 열(G열)에서 TSR EV에 가산", "금지: 2개 사업연도 배당을 합산해 1년 수익률로 표기 (예: 두산 주의)", "삼성물산: 주가 EV + 26F DPS 8,200원(2.55%) 별도 표기", "현금배당 확정/추정 구분"),
        ("5. 진입 판단 기준", "보수 확률(20/50/30) 기준 EV ≥ +15% AND Base 손익비 ≥ 1.30배를 통과할 때 적극/유지", "확률 조금만 낮춰도 EV 꺾이면 '확률 문제'가 아니라 '비싼 진입 가격'임", "시트3 역산표에서 1.5배·2.0배 손익비 진입가를 확인 후 분할 매수", "F&F홀딩스 19 ~ 19.5k 사례"),
        ("6. SSOT 동기화 (Phase 4)", "보유 7종목·지주사·크로스섹터_조종석(75종)의 목표가는 universe_registry.json 정본과 100% 일치시킴", "금지: 구버전(12/24 메모리) 목표가를 신버전(12/27 76사 포렌식)과 혼용", "삼성전자(115k/232k/308k) · SK하이닉스(680k/1,620k/2,400k) · 지주사 20/50/30 통일", "매주 일요일 자동 시세 갱신"),
    ]
    for i, rdata in enumerate(rules_rows):
        r = 5 + i
        rf = FILL_WHITE if i % 2 == 0 else FILL_ALT
        ws4.row_dimensions[r].height = 42
        for col_i, val in enumerate(rdata, start=1):
            cc = ws4.cell(r, col_i, val)
            cc.fill = rf
            cc.border = BORDER_DATA
            cc.font = FONT_DATA_BOLD if col_i == 1 else FONT_DATA
            cc.alignment = AL_CENTER if col_i == 1 else AL_LEFT

    # 하단 종목별 Kill-Switch 요약
    ks_title = 12
    ws4.merge_cells(f"A{ks_title}:E{ks_title}")
    ck = ws4.cell(ks_title, 1, "보유 7종목 핵심 출처 & Kill-Switch 요약 (자동 데일리 알람 연동 기준)")
    ck.font, ck.fill, ck.alignment, ck.border = FONT_HDR, FILL_SUB, AL_LEFT, BORDER_HEADER
    ws4.row_dimensions[ks_title].height = 24

    ks_headers = ["종목명", "1차 출처 / 데이터 근거", "현재 시나리오 (Bear / Base / Bull)", "핵심 Kill-Switch (자동 감시 포함)", "다음 핵심 체크 일정"]
    for col_i, txt in enumerate(ks_headers, start=1):
        cc = ws4.cell(ks_title + 1, col_i, txt)
        cc.font, cc.fill, cc.alignment, cc.border = FONT_HDR, FILL_HEADER, AL_CENTER, BORDER_HEADER
    ws4.row_dimensions[ks_title + 1].height = 24

    ks_rows = [
        ("삼성전자 (005930)", "12/27 정본(76사 독립 포렌식) · 27E BPS 133.3k×1.74x", "115,000 / 232,000 / 308,000원", "종가 170,000원 하향 이탈 · 자사주 소각 비중 <30% · 시안 라이선스", "27.1월 말 이사회(잔여 환원 배분)"),
        ("SK하이닉스 (000660)", "12/27 정본(독립 포렌식 R1~R6 + 레드팀 Bear 68만 교정)", "680,000 / 1,620,000 / 2,400,000원", "종가 1,150,000원 하향 이탈 · HBM4 점유율 급감 · S.6088 규제", "빅테크 CapEx·4Q26 실적·미 수출규제"),
        ("HANARO 반도체핵심공정주도주", "12/27 정본(FnGuide 476260 · 소부장 분산 ETF)", "5,250 / 11,100 / 14,800원", "메모리 2사 CapEx 감축 · 관세청 수출/대만 월매출 2개월 급랭", "매월 1·11·21일 관세청 / 10일 대만 매출"),
        ("SOL AI반도체TOP2플러스", "12/27 정본(신한 0167A0 · TOP2 ~53%+기판·장비 10종)", "7,100 / 15,600 / 21,200원", "삼성<17만 또는 하이닉스<115만 이탈 · ABF 월매출 2개월 -5%", "매월 10일 대만 ABF 3사 월매출"),
        ("CJ (001040)", "DART 3Q26·올리브영 감사보고서(66.06%)·20/50/30 통일", "95,000 / 180,000 / 235,000원", "종가 95,000원 이탈 · 올리브영 OPM<10% · 자사주 제3자 매각", "27.3월 주총 · 5% 공시 · 27.9월 소각 시한"),
        ("삼성물산 (028260)", "DART 3Q26(별도 순현금 6,590억)·유안타 SOTP·20/50/30 통일", "250,000 / 440,000 / 510,000원", "종가 250,000원 이탈 · 자체 자사주 미실행 · 건설 OPM<5%", "27.1월 말 삼성전자 이사회 · 2~3월 배당"),
        ("HDC (012630)", "DART 3Q26(순현금 1,549억·잔여 자사주 12.12%)·20/50/30 통일", "18,800 / 30,300 / 42,400원", "종가 18,800원 이탈 · DPS 450원 동결 · 수취배당 330억 하회", "27.1월 시행령 · 2~3월 배당/소각 공시"),
    ]
    for i, kdata in enumerate(ks_rows):
        r = ks_title + 2 + i
        rf = FILL_WHITE if i % 2 == 0 else FILL_ALT
        ws4.row_dimensions[r].height = 34
        for col_i, val in enumerate(kdata, start=1):
            cc = ws4.cell(r, col_i, val)
            cc.fill = rf
            cc.border = BORDER_DATA
            cc.font = FONT_DATA_BOLD if col_i == 1 else FONT_DATA
            cc.alignment = AL_CENTER if col_i == 3 else AL_LEFT

    # 인쇄 설정 전 Sheet 5: 크로스섹터_조종석 (5대 섹터 75종 SSOT 통합 라이브 조종석)
    # ══════════════════════════════════════════════════════════════════════════
    ws5 = wb.create_sheet("크로스섹터_조종석")
    ws5.views.sheetView[0].showGridLines = True

    apply_banner(
        ws5,
        22,
        "크로스-섹터 자본배분 조종석 — 5대 섹터 · 29개 세부 분야 · 75종 SSOT 통합",
        f"시세 기준일: {snap_date} (quant_snapshot)  |  목표가: universe_registry.json 정본 잠금  |  확률: '보유종목_시뮬레이터'!$D$5:$F$5 연동 (20/50/30 통일)  |  정렬: P(1.0) 도달 우선 → TSR EV 내림차순",
    )
    ws5.row_dimensions[3].height = 8

    # 상단 매크로 KPI + 공통 확률 연동 바 (Row 4 ~ 5)
    fx_val = q_recs.get("KRW=X", {}).get("price", 1335.17)
    tnx_val = q_recs.get("^TNX", {}).get("price", 5.03)
    sox_val = q_recs.get("^SOX", {}).get("price", 0.0)
    dram_items = quant.get("dram_spot", {}).get("items", [])
    ddr5_txt = f"${dram_items[0]['avg_usd']:.2f} ({dram_items[0]['chg_1m']:+.1f}% 1M)" if dram_items else "—"

    kpi_cells = [
        (1, 2, "통일 Bull / Base / Bear 확률", f"='보유종목_시뮬레이터'!D5"),
        (3, 3, "Base 확률", "='보유종목_시뮬레이터'!E5"),
        (4, 4, "Bear 확률", "='보유종목_시뮬레이터'!F5"),
        (5, 6, "USD/KRW 환율", round(float(fx_val), 2)),
        (7, 8, "미 10Y 국채금리", round(float(tnx_val) / 100.0, 4)),
        (9, 10, "SOX 지수", round(float(sox_val), 1)),
        (11, 13, "DDR5 16Gb 현물 (InvestBot)", ddr5_txt),
        (14, 22, "사용 가이드", "파란 U열(배분금, 만원)에 섹터 간 목표 자본을 입력하면 상단 섹터별 실제 비중과 합계가 자동 계산됨. 목표가 수정은 Anchor-and-Bridge 규율에 따라 universe_registry.json 갱신 후 재생성 권장."),
    ]
    for c_s, c_e, lbl_txt, val_obj in kpi_cells:
        if c_e > c_s:
            ws5.merge_cells(start_row=4, start_column=c_s, end_row=4, end_column=c_e)
            ws5.merge_cells(start_row=5, start_column=c_s, end_row=5, end_column=c_e)
        lh = ws5.cell(4, c_s, lbl_txt)
        lh.font, lh.fill, lh.alignment, lh.border = FONT_HDR, FILL_SUB, AL_CENTER, BORDER_HEADER
        vv = ws5.cell(5, c_s, val_obj)
        vv.fill, vv.alignment, vv.border = FILL_ALT, AL_CENTER if c_s <= 13 else AL_LEFT, BORDER_DATA
        vv.font = FONT_DATA_BOLD if c_s <= 13 else FONT_NOTE
        if c_s in (1, 3, 4):
            vv.number_format = FMT_PCT_PLAIN
        elif c_s == 7:
            vv.number_format = "0.00%"
        elif c_s == 5:
            vv.number_format = "#,##0.00"
        elif c_s == 9:
            vv.number_format = "#,##0.0"
    ws5.row_dimensions[4].height = 20
    ws5.row_dimensions[5].height = 24
    ws5.row_dimensions[6].height = 8

    # Section A: 섹터별 자본배분 요약표 (Rows 7 ~ 12)
    sec_list = ["메모리", "전력기기", "지주사", "PCB", "보안"]
    sec_caps = {"메모리": 0.35, "전력기기": 0.18, "지주사": 0.25, "PCB": 0.12, "보안": 0.10}
    anchored = list(reg.get("anchored_items", []))

    def sort_key(it: dict) -> tuple:
        c = it["code"]
        rec = q_recs.get(c)
        px = float(rec["price"]) if rec and rec.get("price") else float(it.get("anchor_price") or 0)
        p10 = float(it.get("p10") or 0)
        reached = 1 if (px > 0 and p10 > 0 and px <= p10) else 0
        bull, base, bear = float(it.get("bull") or 0), float(it.get("base") or 0), float(it.get("bear") or 0)
        div = float(it.get("div_yield") or 0)
        ev = ((0.2 * bull + 0.5 * base + 0.3 * bear) / px - 1.0 + div) if px > 0 else -999
        return (-reached, -ev)

    anchored.sort(key=sort_key)
    m_hdr = 14
    m_r1 = m_hdr + 1
    m_r2 = m_r1 + len(anchored) - 1

    sum_headers = [
        (1, 2, "섹터"),
        (3, 3, "앵커 수"),
        (4, 4, "P(1.0) 도달"),
        (5, 5, "적극/유지"),
        (6, 6, "평균 TSR EV"),
        (7, 7, "최고 TSR EV"),
        (8, 8, "권장 상한%"),
        (9, 9, "배분금(만원)"),
        (10, 10, "현재 비중%"),
        (11, 12, "한도 상태"),
    ]
    for c_s, c_e, htxt in sum_headers:
        if c_e > c_s:
            ws5.merge_cells(start_row=7, start_column=c_s, end_row=7, end_column=c_e)
        hc = ws5.cell(7, c_s, htxt)
        hc.font, hc.fill, hc.alignment, hc.border = FONT_HDR, FILL_HEADER, AL_CENTER, BORDER_HEADER
    ws5.row_dimensions[7].height = 24

    for idx_s, sname in enumerate(sec_list):
        sr = 8 + idx_s
        rf = FILL_WHITE if idx_s % 2 == 0 else FILL_ALT
        ws5.merge_cells(start_row=sr, start_column=1, end_row=sr, end_column=2)
        ws5.merge_cells(start_row=sr, start_column=11, end_row=sr, end_column=12)
        ws5.cell(sr, 1, sname).font = FONT_DATA_BOLD
        ws5.cell(sr, 1).alignment = AL_CENTER
        ws5.cell(sr, 3, f'=COUNTIF($A${m_r1}:$A${m_r2},A{sr})').number_format = "#,##0"
        ws5.cell(sr, 4, f'=COUNTIFS($A${m_r1}:$A${m_r2},A{sr},$R${m_r1}:$R${m_r2},"<=0")').number_format = "#,##0"
        ws5.cell(sr, 5, f'=COUNTIFS($A${m_r1}:$A${m_r2},A{sr},$S${m_r1}:$S${m_r2},"적극/유지")').number_format = "#,##0"
        ws5.cell(sr, 6, f'=IFERROR(AVERAGEIF($A${m_r1}:$A${m_r2},A{sr},$P${m_r1}:$P${m_r2}),0)').number_format = FMT_PCT1
        ws5.cell(sr, 7, f'=IFERROR(_xlfn.MAXIFS($P${m_r1}:$P${m_r2},$A${m_r1}:$A${m_r2},A{sr}),0)').number_format = FMT_PCT1
        c_cap = ws5.cell(sr, 8, sec_caps[sname])
        c_cap.number_format = FMT_PCT_PLAIN
        ws5.cell(sr, 9, f'=SUMIF($A${m_r1}:$A${m_r2},A{sr},$U${m_r1}:$U${m_r2})').number_format = FMT_MAN
        ws5.cell(sr, 10, f'=IF($I$13>0,I{sr}/$I$13,0)').number_format = FMT_PCT_PLAIN
        ws5.cell(sr, 11, f'=IF(I{sr}=0,"미배분",IF(J{sr}>H{sr},"상한 초과","한도 내"))').alignment = AL_CENTER
        for cc_i in range(1, 13):
            cc = ws5.cell(sr, cc_i)
            cc.border = BORDER_DATA
            cc.fill = FILL_INPUT if cc_i == 8 else rf
            if cc_i == 8:
                cc.font = FONT_INPUT
                cc.alignment = AL_CENTER
            elif cc_i in (3, 4, 5):
                cc.font = FONT_DATA_BOLD
                cc.alignment = AL_CENTER
            elif cc_i in (6, 7, 9, 10):
                cc.font = FONT_DATA_BOLD if cc_i in (6, 10) else FONT_DATA
                cc.alignment = AL_RIGHT
            elif cc_i == 11:
                cc.font = FONT_DATA_BOLD
        ws5.row_dimensions[sr].height = 22

    # 합계 row 13
    ws5.merge_cells("A13:B13")
    ws5.merge_cells("K13:L13")
    ws5.cell(13, 1, "전 섹터 합계 / 평균").alignment = AL_CENTER
    ws5.cell(13, 3, "=SUM(C8:C12)").number_format = "#,##0"
    ws5.cell(13, 4, "=SUM(D8:D12)").number_format = "#,##0"
    ws5.cell(13, 5, "=SUM(E8:E12)").number_format = "#,##0"
    ws5.cell(13, 6, f"=AVERAGE($P${m_r1}:$P${m_r2})").number_format = FMT_PCT1
    ws5.cell(13, 7, f"=MAX($P${m_r1}:$P${m_r2})").number_format = FMT_PCT1
    ws5.cell(13, 8, "=SUM(H8:H12)").number_format = FMT_PCT_PLAIN
    ws5.cell(13, 9, "=SUM(I8:I12)").number_format = FMT_MAN
    ws5.cell(13, 10, "=SUM(J8:J12)").number_format = FMT_PCT_PLAIN
    ws5.cell(13, 11, '=IF(ABS(H13-1)>0.001,"상한합≠100%","OK")').alignment = AL_CENTER
    for cc_i in range(1, 13):
        cc = ws5.cell(13, cc_i)
        cc.fill = FILL_TOTAL
        cc.border = BORDER_TOTAL
        cc.font = FONT_DATA_BOLD
        if cc_i in (3, 4, 5, 8):
            cc.alignment = AL_CENTER
        elif cc_i in (6, 7, 9, 10):
            cc.alignment = AL_RIGHT
    ws5.row_dimensions[13].height = 22

    # 우측 미니 차트 (M7:V13) — 섹터별 평균 vs 최고 TSR EV
    ch5 = BarChart()
    ch5.type = "col"
    ch5.grouping = "clustered"
    ch5.title = "5대 섹터 평균 TSR EV vs 최고 TSR EV (20/50/30 통일)"
    ch5.y_axis.number_format = "0%"
    ch5.width = 22
    ch5.height = 5.4
    ch5.add_data(Reference(ws5, min_col=6, max_col=7, min_row=7, max_row=12), titles_from_data=True)
    ch5.set_categories(Reference(ws5, min_col=1, min_row=8, max_row=12))
    for s, col_hex in zip(ch5.series, ["2563EB", "16A34A"]):
        s.graphicalProperties.solidFill = col_hex
    ch5.legend.position = "r"
    ws5.add_chart(ch5, "M7")

    # Section B: 전 섹터 75종 통합 매트릭스 (Header Row 14, Data 15..89)
    c_headers = [
        ("섹터", 10),
        ("세부 분야", 16),
        ("종목명", 20),
        ("코드", 10),
        ("통화", 7),
        ("티어/보유", 12),
        (f"현재가\n({mmdd})", 11.5),
        ("5D\n등락", 8.5),
        ("52W\n고점대비", 9),
        ("외인5D\n(억 원)", 9.5),
        ("배당률\n(예상)", 8),
        ("Bull\n목표가", 11),
        ("Base\n목표가", 11),
        ("Bear\n목표가", 11),
        ("Base\n손익비", 9),
        ("TSR EV\n(배당포함)", 10),
        ("P(1.0)\n진입가", 11),
        ("P(1.0)\n괴리%", 9),
        ("판정\n(자동)", 11),
        ("가격EV\n(배당제외)", 9.5),
        ("배분금\n(만원)", 10.5),
        ("공식 / 주의 메모", 34),
    ]
    for ci, (label, width) in enumerate(c_headers, start=1):
        cell = ws5.cell(m_hdr, ci, label)
        cell.font, cell.fill, cell.alignment, cell.border = FONT_HDR, FILL_HEADER, AL_CENTER, BORDER_HEADER
        cur_w = ws5.column_dimensions[get_column_letter(ci)].width or 0
        if width > cur_w:
            ws5.column_dimensions[get_column_letter(ci)].width = width
    ws5.row_dimensions[m_hdr].height = 30

    for idx_i, it in enumerate(anchored):
        rr = m_r1 + idx_i
        rf = FILL_WHITE if idx_i % 2 == 0 else FILL_ALT
        code = it["code"]
        rec = q_recs.get(code)
        fl = q_flows.get(code)
        live_px = round_for_code(float(rec["price"]), code) if (rec and rec.get("price") is not None) else round_for_code(float(it.get("anchor_price") or 0), code)
        chg5 = float(rec["chg_5d"]) / 100.0 if (rec and rec.get("chg_5d") is not None) else None
        h52 = float(rec["from_52w_high"]) / 100.0 if (rec and rec.get("from_52w_high") is not None) else None
        frgn5 = float(fl["frgn_5d_eok"]) if (fl and fl.get("frgn_5d_eok") is not None) else None
        num_fmt_px = "#,##0" if it.get("currency") in ("KRW", "JPY") else "#,##0.00"
        tier_txt = f"★보유" if it.get("held") else str(it.get("tier") or "")

        ws5.cell(rr, 1, it["sector"]).alignment = AL_CENTER
        ws5.cell(rr, 2, it.get("sub_sector", "")).alignment = AL_LEFT
        ws5.cell(rr, 3, it["name"]).alignment = AL_LEFT
        ws5.cell(rr, 4, code).alignment = AL_CENTER
        ws5.cell(rr, 5, it.get("currency", "KRW")).alignment = AL_CENTER
        ws5.cell(rr, 6, tier_txt).alignment = AL_CENTER

        cpx = ws5.cell(rr, 7, live_px)
        cpx.number_format = num_fmt_px
        c5d = ws5.cell(rr, 8, chg5 if chg5 is not None else "—")
        c5d.number_format = FMT_PCT1 if chg5 is not None else "@"
        ch52 = ws5.cell(rr, 9, h52 if h52 is not None else "—")
        ch52.number_format = FMT_PCT1 if h52 is not None else "@"
        cfl = ws5.cell(rr, 10, frgn5 if frgn5 is not None else "—")
        cfl.number_format = "+#,##0;-#,##0;0" if frgn5 is not None else "@"
        cdiv = ws5.cell(rr, 11, float(it.get("div_yield") or 0.0))
        cdiv.number_format = FMT_PCT_PLAIN

        cbull = ws5.cell(rr, 12, round_for_code(float(it["bull"]), code))
        cbase = ws5.cell(rr, 13, round_for_code(float(it["base"]), code))
        cbear = ws5.cell(rr, 14, round_for_code(float(it["bear"]), code))
        for cp in (cbull, cbase, cbear):
            cp.number_format = num_fmt_px

        # Formulas linked to 보유종목_시뮬레이터!$D$5:$F$5
        ws5.cell(rr, 15, f'=IF(AND(G{rr}>N{rr},G{rr}>0),(M{rr}-G{rr})/(G{rr}-N{rr}),"-")').number_format = FMT_RATIO
        ws5.cell(rr, 16, f'=T{rr}+K{rr}').number_format = FMT_PCT1
        ws5.cell(rr, 17, f'=(M{rr}+N{rr})/2').number_format = num_fmt_px
        ws5.cell(rr, 18, f'=IF(Q{rr}>0,(G{rr}-Q{rr})/Q{rr},0)').number_format = FMT_PCT1
        ws5.cell(rr, 19, f'=IF(AND(T{rr}>=0.15,ISNUMBER(O{rr}),O{rr}>=1.3),"적극/유지",IF(AND(T{rr}>=0.05,ISNUMBER(O{rr}),O{rr}>=1),"선별/보유","조정대기"))').alignment = AL_CENTER
        ws5.cell(rr, 20, f'=IF(G{rr}>0,(L{rr}*$A$5+M{rr}*$C$5+N{rr}*$D$5)/G{rr}-1,0)').number_format = FMT_PCT1
        camt = ws5.cell(rr, 21, 0)
        camt.number_format = FMT_MAN
        memo_str = str(it.get("formula") or "")
        if it.get("sector_trap"):
            memo_str = f"{memo_str} | 주의: {str(it['sector_trap'])[:60]}"
        ws5.cell(rr, 22, memo_str).alignment = AL_LEFT

        for ci in range(1, 23):
            cc = ws5.cell(rr, ci)
            cc.border = BORDER_DATA
            cc.fill = FILL_INPUT if ci in (7, 21) else rf
            if ci in (7, 21):
                cc.font = FONT_INPUT
                cc.alignment = AL_RIGHT
            elif ci == 3:
                cc.font = FONT_DATA_BOLD
            elif ci in (8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 20):
                cc.font = FONT_DATA_BOLD if ci in (15, 16) else FONT_DATA
                cc.alignment = AL_RIGHT
            elif ci == 19:
                cc.font = FONT_DATA_BOLD
            elif ci == 22:
                cc.font = FONT_NOTE
            else:
                cc.font = FONT_DATA
        ws5.row_dimensions[rr].height = 22

    # 조건부 서식 (Sheet 5)
    ws5.conditional_formatting.add(f"R{m_r1}:R{m_r2}", CellIsRule(operator="lessThanOrEqual", formula=["0"], fill=FILL_GREEN, font=FONT_GREEN))
    ws5.conditional_formatting.add(f"P{m_r1}:P{m_r2}", CellIsRule(operator="greaterThanOrEqual", formula=["0.15"], fill=FILL_GREEN, font=FONT_GREEN))
    ws5.conditional_formatting.add(f"P{m_r1}:P{m_r2}", CellIsRule(operator="between", formula=["0.05", "0.1499"], fill=FILL_YELLOW, font=FONT_YELLOW))
    ws5.conditional_formatting.add(f"P{m_r1}:P{m_r2}", CellIsRule(operator="lessThan", formula=["0.05"], fill=FILL_RED, font=FONT_RED))
    ws5.conditional_formatting.add(f"S{m_r1}:S{m_r2}", CellIsRule(operator="equal", formula=['"적극/유지"'], fill=FILL_GREEN, font=FONT_GREEN))
    ws5.conditional_formatting.add(f"S{m_r1}:S{m_r2}", CellIsRule(operator="equal", formula=['"선별/보유"'], fill=FILL_YELLOW, font=FONT_YELLOW))
    ws5.conditional_formatting.add(f"S{m_r1}:S{m_r2}", CellIsRule(operator="equal", formula=['"조정대기"'], fill=FILL_RED, font=FONT_RED))
    ws5.conditional_formatting.add("K8:L12", CellIsRule(operator="equal", formula=['"상한 초과"'], fill=FILL_RED, font=FONT_RED))
    ws5.conditional_formatting.add("K8:L12", CellIsRule(operator="equal", formula=['"한도 내"'], fill=FILL_GREEN, font=FONT_GREEN))
    ws5.auto_filter.ref = f"A{m_hdr}:V{m_r2}"
    ws5.freeze_panes = f"G{m_r1}"

    # 인쇄 설정 (모든 시트 A4 가로 1페이지 맞춤)
    for ws in wb.worksheets:
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(OUT_PATH))
    return OUT_PATH


if __name__ == "__main__":
    p = build_workbook()
    print(f"Saved Excel workbook: {p} ({p.stat().st_size:,} bytes)")
