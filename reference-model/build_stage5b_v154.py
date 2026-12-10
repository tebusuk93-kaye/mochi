#!/usr/bin/env python3
"""Build Atelier_Mochi_Reference_Model_V2_Stage5B_DEMO_v1.5.4.xlsx from Stage1 Final v1.4.

Stage 5B v1.5.4 — genuine independent scenario comparison (scenario-dimensional
line calcs + formula-generated per-scenario FS blocks), source-based CM fixed costs.
Stage 5B v1.5.4: dynamic D28/D29 calendar, Production data separation, layout/capacity/debt fixes. No simultaneous scenarios. No dashboard. No lender-ready claim.
"""

from __future__ import annotations

import re
import shutil
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

import stage5b_v154_fs as s3fs
import stage5b_v154_analysis as s4an

SRC = Path(
    "/cursor/stores/bc-3c8878e9-fc31-40e3-a0a6-f0e1b3d92244/reference-model/"
    "Atelier_Mochi_Reference_Model_V2_Stage1_Final_v1.4.xlsx"
)

FONT_INPUT = Font(color="0000FF", name="Calibri", size=11)
FONT_LINK = Font(color="008000", name="Calibri", size=11)
FONT_CALC = Font(color="000000", name="Calibri", size=11)
FONT_HEADER = Font(color="000000", name="Calibri", size=11, bold=True)
FONT_TITLE = Font(color="000000", name="Calibri", size=14, bold=True)
FONT_SECTION = Font(color="000000", name="Calibri", size=12, bold=True)
FILL_HEADER = PatternFill("solid", fgColor="D9EAD3")
THIN = Border(
    left=Side(style="thin", color="CCCCCC"),
    right=Side(style="thin", color="CCCCCC"),
    top=Side(style="thin", color="CCCCCC"),
    bottom=Side(style="thin", color="CCCCCC"),
)

# Capacities — realistic CALC model (v1.3). DATA targets remain owner 5k/3k/…
# Cut WC MAT×MONTH + CAPEX asset×MONTH Cartesian; keep Sales≥720 over 36mo.
# Documented in capacity register + performance benchmark.
SALES_CAP = 800  # ≥720 sales over 36mo
PROD_CAP = 400
SHIFT_CAP = 400
PURCH_CAP = 400
COMP_SLOTS = 4  # ≥4 distinct physical products per selling SKU (assorted box)
EXP_CAP = 3200  # SALES_CAP * COMP_SLOTS — ONE authority with Sales/Revenue/AR/COGS bridge
PACK_CAP = 50  # pack master lines; CALC expands ×month for correct consumption
POOL_CAP = 36
RECIPE_LINE_CAP = 100  # recipe line masters; CALC expands ×month for correct consumption
MAT_CAP = 40  # materials with IDs — inventory MAT×MONTH only
OPEN_CAP = 50
OP_CAP = 800  # aligned release target; master-driven Scenario×Month×Pool×Product
MONTH_CAP = 36
CAL_HDR_ROW = 39  # 01_Assumptions calendar header
CAL_ROW0 = 40    # first calendar month key row (G40 = M1)
DATA_SALES_TARGET = 5000
DATA_PROD_TARGET = 3000
DATA_SHIFT_TARGET = 3000
DATA_PURCH_TARGET = 3000
DATA_OPKEY_TARGET = 5000
DATA_OPEX_TARGET = 1000
COST_POOL_CAP = 12
FORECAST_START = "2026-01"
HORIZON_MONTHS = 36
BUILD_MODE = "DEMO"


def _months_from(start: str, n: int) -> tuple[str, ...]:
    y, m = map(int, start.split("-"))
    out_m = []
    for _ in range(n):
        out_m.append(f"{y:04d}-{m:02d}")
        m += 1
        if m > 12:
            m = 1
            y += 1
    return tuple(out_m)


MONTHS = _months_from(FORECAST_START, HORIZON_MONTHS)


def cal_cell(i: int) -> str:
    """Absolute Assumptions calendar month-key cell for 0-based month index."""
    return f"'01_Assumptions'!$G${CAL_ROW0 + i}"


def _fy_year_expr(month_cell: str) -> str:
    """Fiscal year YYYY from month key cell, respecting 01!D30 FYE month."""
    fye = "'01_Assumptions'!$D$30"
    return (
        f'IF({month_cell}="","",'
        f'IF(VALUE(RIGHT({month_cell},2))<={fye},'
        f'LEFT({month_cell},4),TEXT(VALUE(LEFT({month_cell},4))+1,"0")))'
    )


def cal_in_horizon(i: int) -> str:
    return f"'01_Assumptions'!$H${CAL_ROW0 + i}"


def write_forecast_calendar(ws) -> None:
    """Editable D28/D29 drive formula-generated month keys (no rebuild)."""
    meta = globals()["meta"] if "meta" in globals() else None
    ws.cell(row=CAL_HDR_ROW, column=6, value="Cal Index").font = FONT_HEADER
    ws.cell(row=CAL_HDR_ROW, column=7, value="Month Key (YYYY-MM) — formula from D28/D29").font = FONT_HEADER
    ws.cell(row=CAL_HDR_ROW, column=8, value="In Horizon").font = FONT_HEADER
    ws.cell(row=CAL_HDR_ROW, column=9, value="Out-of-horizon Active plans → Model Checks FAIL").font = FONT_SECTION
    for i in range(MONTH_CAP):
        r = CAL_ROW0 + i
        calc(ws, r, 6, f"={i + 1}")
        # D28 = YYYY-MM text; D29 = horizon 1..36
        calc(
            ws,
            r,
            7,
            f'=IF({i + 1}>$D$29,"",'
            f'TEXT(EDATE(DATE(VALUE(LEFT($D$28,4)),VALUE(RIGHT($D$28,2)),1),{i}),"yyyy-mm"))',
        )
    # Horizon validation flags
    meta(ws, 33, 1, "Horizon Months Valid (1..36)")
    calc(ws, 33, 4, '=IF(AND(ISNUMBER(D29),D29>=1,D29<=36),"OK","INVALID")')
    meta(ws, 34, 1, "Forecast Start Format Valid (YYYY-MM)")
    calc(
        ws,
        34,
        4,
        '=IF(AND(LEN(D28)=7,MID(D28,5,1)="-",ISNUMBER(VALUE(LEFT(D28,4))),'
        'ISNUMBER(VALUE(RIGHT(D28,2))),VALUE(RIGHT(D28,2))>=1,VALUE(RIGHT(D28,2))<=12),"OK","INVALID")',
    )
    meta(ws, 35, 1, "Calendar Driven (no Python rebuild)")
    calc(ws, 35, 4, '="YES — edit D28/D29; dated plans do not auto-shift"')


def add_excel_table(ws, name: str, ref: str) -> None:
    """Attach a native Excel Table if not already present."""
    try:
        if name in ws.tables:
            return
        tab = Table(displayName=name, ref=ref)
        tab.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium2", showFirstColumn=False,
            showLastColumn=False, showRowStripes=True, showColumnStripes=False,
        )
        ws.add_table(tab)
    except Exception as exc:  # noqa: BLE001
        print("table skip", name, exc)




def wire_dynamic_month_keys(wb) -> None:
    """Wire ENTIRE month-key dependency chain to D28/D29 calendar.

    Build-time cal_cell(i) already seeds most CALC keys. This pass:
      1) FS headers + annual FY labels from calendar
      2) Remaining literal YYYY-MM month keys on CALC/OUTPUT sheets → calendar links
      3) Leaves DATA plan/master literal dates untouched (no silent tx shift)
    """
    # --- OUTPUT FS month headers + FY helper row + distinct FY annual keys ---
    from openpyxl.utils import get_column_letter as _gcl

    for sheet in ("29_P&L", "30_Cash Flow", "31_Balance Sheet"):
        if sheet not in wb.sheetnames:
            continue
        ws = wb[sheet]
        for i in range(MONTH_CAP):
            link(ws, 3, 2 + i, f"={cal_cell(i)}")
            col = _gcl(2 + i)
            # Row 2 = FY year helper (do not overwrite with notes)
            calc(
                ws,
                2,
                2 + i,
                f'=IF({col}3="","",{_fy_year_expr(col + "3")})',
            )
        total_col = 2 + MONTH_CAP
        if ws.cell(3, total_col).value in (None, "Total", "Total/End") or str(
            ws.cell(3, total_col).value or ""
        ).lower().startswith("total"):
            # preserve Total/End on BS
            if sheet != "31_Balance Sheet":
                ws.cell(3, total_col).value = "Total"
            ws.cell(3, total_col).font = FONT_HEADER
        last_h = _gcl(1 + MONTH_CAP)
        for yi in range(4):
            c = total_col + 1 + yi
            if yi == 0:
                calc(ws, 3, c, '=IF(B2="","","FY"&B2)')
            else:
                prev_last = _gcl(total_col + yi)
                first_ann = _gcl(total_col + 1)
                calc(
                    ws,
                    3,
                    c,
                    f'=IFERROR("FY"&INDEX($B$2:{last_h}$2,'
                    f'MATCH(1,INDEX(($B$2:{last_h}$2<>"")*'
                    f'(COUNTIF({first_ann}$3:{prev_last}$3,"FY"&$B$2:{last_h}$2)=0),0),0)),"")',
                )
        # Note in A2 only — never clobber FY helper row 2 month columns
        note = (
            "Month headers + FY labels = 01_Assumptions calendar (D28/D29/D30). "
            "FY helper row 2; annual keys = distinct FYs touched (partial/short horizons OK). "
            "Dated DATA plans do not auto-shift."
        )
        if ws.cell(2, 1).value in (None, "") or "Month headers" in str(ws.cell(2, 1).value or ""):
            ws.cell(2, 1).value = note
            ws.cell(2, 1).font = FONT_SECTION

    # --- Remaining hardcoded month keys on CALC/OUTPUT (not DATA) ---
    # Dedicated per-sheet calendar retrieval strip (green), then local refs (black)
    # to avoid thousands of cross-sheet edges that OOM formulas 1.3.4.
    month_set = set(MONTHS)
    skip_sheets = {
        "00_Guide",
        "01_Assumptions",
        "02_Materials",
        "03_Recipes",
        "04_Products",
        "05_Labour",
        "06_Operating Costs",
        "07_Trading Terms",
        "08_Activities",
        "09_Sales Plan",
        "10_Production Plan",
        "11_Shift Plan",
        "12_Purchase Plan",
        "13_OPEX Plan",
        "14_CAPEX Plan",
        "15_Operational Keys",
        "15F_Financing Plan",
        "16_Opening Balances",
    }
    idx_of = {m: i for i, m in enumerate(MONTHS)}
    mirror_col = 70  # BR — dedicated calendar retrieval
    mirror_letter = get_column_letter(mirror_col)
    pure_cal_refs = {f"={cal_cell(i)}": i for i in range(MONTH_CAP)}
    pure_cal_refs.update(
        {
            f"='01_Assumptions'!$G${CAL_ROW0 + i}": i for i in range(MONTH_CAP)
        }
    )
    pure_cal_refs.update(
        {
            f"='01_Assumptions'!G{CAL_ROW0 + i}": i for i in range(MONTH_CAP)
        }
    )

    for sheet in wb.sheetnames:
        if sheet in skip_sheets:
            continue
        ws = wb[sheet]
        # Retrieval strip (one cross-sheet link per month index)
        ws.cell(row=CAL_ROW0 - 1, column=mirror_col, value="CalMirror (retrieval)").font = FONT_SECTION
        for i in range(MONTH_CAP):
            link(ws, CAL_ROW0 + i, mirror_col, f"={cal_cell(i)}")

        max_r = min(ws.max_row or 1, 8000)
        max_c = min(ws.max_column or 1, 65)
        for row in ws.iter_rows(min_row=1, max_row=max_r, max_col=max_c):
            for cell in row:
                if cell.column == mirror_col:
                    continue
                v = cell.value
                if isinstance(v, str) and v in month_set:
                    rgb = None
                    try:
                        if cell.font and cell.font.color and cell.font.color.rgb:
                            rgb = str(cell.font.color.rgb)[-6:].upper()
                    except Exception:
                        rgb = None
                    if rgb in (None, "0000FF", "000000", "FF0000FF"):
                        i = idx_of[v]
                        cell.value = f"={mirror_letter}{CAL_ROW0 + i}"
                        cell.font = FONT_CALC
                elif isinstance(v, str) and v in pure_cal_refs:
                    i = pure_cal_refs[v]
                    cell.value = f"={mirror_letter}{CAL_ROW0 + i}"
                    cell.font = FONT_CALC


def apply_formula_color_audit(wb) -> None:
    """Blue inputs / green pure cross-sheet retrieval / black local (or mixed) calc.

    Dedicated retrieval columns stay green; local arithmetic columns stay black.
    Mixed formulas (cross-sheet + arithmetic) remain black — prefer split retrieval.
    """
    import re as _re

    cross_re = _re.compile(r"'[^']+'!|[A-Za-z_][A-Za-z0-9_ ]*!")
    # Arithmetic outside sheet refs (rough): + - * / after stripping quoted sheets
    def _style(cell, color: str) -> None:
        cell.font = Font(
            color=color,
            name=(cell.font.name if cell.font else None) or "Calibri",
            size=(cell.font.size if cell.font else None) or 11,
            bold=bool(cell.font.bold) if cell.font else False,
        )

    for sheet in wb.sheetnames:
        ws = wb[sheet]
        max_r = min(ws.max_row or 1, 8000)
        max_c = min(ws.max_column or 1, 60)
        for row in ws.iter_rows(min_row=1, max_row=max_r, max_col=max_c):
            for cell in row:
                v = cell.value
                if not isinstance(v, str) or not v.startswith("="):
                    continue
                has_cross = bool(cross_re.search(v))
                stripped = cross_re.sub("", v)
                has_arith = bool(_re.search(r"[+\-*/]", stripped))
                rgb = None
                try:
                    if cell.font and cell.font.color and cell.font.color.rgb:
                        rgb = str(cell.font.color.rgb)[-6:].upper()
                except Exception:
                    rgb = None
                if has_cross and not has_arith:
                    if rgb != "008000":
                        _style(cell, "008000")
                else:
                    # local or mixed → black
                    if rgb == "008000":
                        _style(cell, "000000")



def apply_data_validation(wb) -> None:
    """Add Active/Inactive and basic lists on plan status columns."""
    from openpyxl.worksheet.datavalidation import DataValidation

    specs = [
        ("09_Sales Plan", "M4:M5003"),
        ("10_Production Plan", "H4:H3003"),
        ("11_Shift Plan", "M4:M3003"),
        ("12_Purchase Plan", "E4:E3003"),
        ("13_OPEX Plan", "J4:J1003"),
        ("14_CAPEX Plan", "N4:N103"),
        ("15_Operational Keys", "G4:G5003"),
        ("15F_Financing Plan", "M4:M33"),
        ("08_Activities", "F4:F200"),
    ]
    for sheet, ref in specs:
        if sheet not in wb.sheetnames:
            continue
        ws = wb[sheet]
        dv = DataValidation(type="list", formula1='"Active,Inactive"', allow_blank=True)
        dv.error = "Select Active or Inactive"
        dv.errorTitle = "Status"
        ws.add_data_validation(dv)
        dv.add(ref)


def ensure_data_row_capacity(wb) -> None:
    """Reserve blank DATA rows toward owner targets (no formulas)."""
    reserves = [
        ("09_Sales Plan", DATA_SALES_TARGET, 15),
        ("10_Production Plan", DATA_PROD_TARGET, 12),
        ("11_Shift Plan", DATA_SHIFT_TARGET, 15),
        ("12_Purchase Plan", DATA_PURCH_TARGET, 11),
        ("13_OPEX Plan", DATA_OPEX_TARGET, 11),
        ("15_Operational Keys", DATA_OPKEY_TARGET, 7),
    ]
    for sheet, target, ncols in reserves:
        if sheet not in wb.sheetnames:
            continue
        ws = wb[sheet]
        # Touch last reserve row so Excel Table / filter can extend; leave blank
        last = 3 + target
        if ws.cell(last, 1).value is None:
            ws.cell(last, 1).value = None
        ws.cell(2, 1).value = (
            (str(ws.cell(2, 1).value) + " | " if ws.cell(2, 1).value else "")
            + f"DATA reserve rows toward targets"
        )


def finalize_usability(wb) -> None:
    """Freeze panes, widths, filters/tables on key DATA sheets."""
    plan_specs = [
        ("09_Sales Plan", "tblSalesPlan", SALES_CAP, 15, DATA_SALES_TARGET),
        ("10_Production Plan", "tblProductionPlan", PROD_CAP, 12, DATA_PROD_TARGET),
        ("11_Shift Plan", "tblShiftPlan", SHIFT_CAP, 15, DATA_SHIFT_TARGET),
        ("12_Purchase Plan", "tblPurchasePlan", PURCH_CAP, 11, DATA_PURCH_TARGET),
        ("13_OPEX Plan", "tblOpexPlan", OPEX_PLAN_CAP, 11, DATA_OPEX_TARGET),
        ("14_CAPEX Plan", "tblCapexPlan", ASSET_CAP, 12, 100),
        ("15_Operational Keys", "tblOpKeys", OP_CAP, 7, DATA_OPKEY_TARGET),
        ("15F_Financing Plan", "tblFinancing", LOAN_CAP, 15, 30),
    ]
    for sheet, tname, calc_cap, ncols, data_target in plan_specs:
        if sheet not in wb.sheetnames:
            continue
        ws = wb[sheet]
        ws.freeze_panes = "A4"
        ws.auto_filter.ref = f"A3:{get_column_letter(ncols)}{3 + max(calc_cap, 1)}"
        # Reserve empty DATA rows toward owner targets (no formulas — expansion without rebuild)
        reserve = min(data_target, max(calc_cap + OVERFLOW_PAD, calc_cap))
        # Keep reserved blank rows for typing; table covers calc+overflow pad
        # Table covers seeded rows + small pad (not full target) to avoid engine bloat
        used = max(4, ws.max_row)
        last = min(3 + calc_cap + OVERFLOW_PAD, max(used + 5, 3 + calc_cap))
        # Native Table over seeded DATA rows only (avoid formulas OOM on huge empty Table)
        add_excel_table(ws, tname, f"A3:{get_column_letter(ncols)}{max(4, min(ws.max_row, 3+calc_cap))}")
        for col in range(1, ncols + 1):
            ws.column_dimensions[get_column_letter(col)].width = min(18, 12 + (col % 5))
        # Note capacity
        ws.cell(row=2, column=max(2, ws.max_column)).value = (
            f"CALC capacity {calc_cap}; DATA reserve/target {data_target}; "
            f"overflow pad {OVERFLOW_PAD} → CRITICAL if exceeded"
        )

    ensure_data_row_capacity(wb)
    apply_data_validation(wb)
    apply_formula_color_audit(wb)


# Unconsumed DATA sentinel beyond CALC capacity (sparse overflow detection)
OVERFLOW_PAD = 50
ASSET_CAP = 24
LOAN_CAP = 20
OPEX_PLAN_CAP = 200
OPEN_ACCT_CAP = 20
# Month-aware explosion capacities
RECIPE_EXP_CAP = RECIPE_LINE_CAP * MONTH_CAP  # lines×months — month-correct consume
PACK_EXP_CAP = PACK_CAP * MONTH_CAP  # pack×months — month-correct consume
# Purchase price month-expansion on 02_Materials (filled by extend_masters_for_fixture_a)
# Active DEMO price rows: 47 + 49..58 = 11 records × 3 months
PURCH_PRICE_EXP_FIRST = 80
PURCH_PRICE_EXP_LAST = 80 + 11 * MONTH_CAP - 1  # = 112


def style_header(ws, row, n):
    for c in range(1, n + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.border = THIN
        cell.alignment = Alignment(wrap_text=True, vertical="center")


def inp(ws, r, c, v):
    cell = ws.cell(row=r, column=c, value=v)
    cell.font = FONT_INPUT
    cell.border = THIN
    return cell


def link(ws, r, c, formula):
    if not str(formula).startswith("="):
        formula = "=" + formula
    cell = ws.cell(row=r, column=c, value=formula)
    cell.font = FONT_LINK
    cell.border = THIN
    return cell


def calc(ws, r, c, formula):
    if not str(formula).startswith("="):
        formula = "=" + formula
    cell = ws.cell(row=r, column=c, value=formula)
    cell.font = FONT_CALC
    cell.border = THIN
    return cell



def recolor_cross_sheet_links(wb):
    """Fix 6: pure cross-sheet retrieval → green FONT_LINK; no accounting logic change."""
    import re as _re
    pure = _re.compile(r"^=(?:'[^']+'|[A-Za-z0-9_]+)!\$?[A-Z]+\$?\d+$")
    for ws in wb.worksheets:
        for row in ws.iter_rows(max_row=ws.max_row or 1, max_col=min(ws.max_column or 1, 80)):
            for cell in row:
                v = cell.value
                if isinstance(v, str) and pure.match(v.replace(" ", "")):
                    cell.font = FONT_LINK


def meta(ws, r, c, v):
    cell = ws.cell(row=r, column=c, value=v)
    cell.font = FONT_CALC
    cell.border = THIN
    return cell


def title(ws, text):
    ws["A1"] = text
    ws["A1"].font = FONT_TITLE


def autosize(ws, max_width=28):
    for col in ws.columns:
        letter = get_column_letter(col[0].column)
        length = 0
        for cell in col[:50]:
            if cell.value is not None:
                length = max(length, min(len(str(cell.value)), max_width))
        ws.column_dimensions[letter].width = max(10, length + 2)


def patch_stage1_carryforward(wb):
    """CF-A: replace COUNTIFS ?* with LEN-based SUMPRODUCT."""
    ws = wb["36_Model Checks"]
    for r in range(4, 80):
        for col in (4, 6):
            cell = ws.cell(r, col)
            v = cell.value
            if isinstance(v, str) and "COUNTIFS(" in v and ',"?*"' in v:

                def repl(m):
                    full = m.group(0)
                    body = full[len("COUNTIFS(") : -1]
                    if ',"?*",' not in body:
                        return full
                    id_rng, rest = body.split(',"?*",', 1)
                    status_rng, active_lit = rest.rsplit(",", 1)
                    return f"SUMPRODUCT((LEN({id_rng})>0)*({status_rng}={active_lit}))"

                cell.value = re.sub(r'COUNTIFS\([^)]*"\?\*"[^)]*\)', repl, v)
                cell.font = FONT_CALC


def extend_masters_for_fixture_a(wb):
    """DATA-only fixture extensions. CALC remains generic."""
    w2 = wb["02_Materials"]
    for c, v in enumerate(
        ("MAT-CUP", "Tea cup", "Packaging", "Packaging", "SUP-DEMO", "piece", "piece", 1.0, "Active", "DEMO", "Sale-stage tea"),
        1,
    ):
        inp(w2, 14, c, v)
    for c, v in enumerate(
        ("PRC-CUP", "MAT-CUP", "SUP-DEMO", 1, 0.20, "Base", "2026-01-01", "2099-12-31", "Active", "DEMO", "Sale pack"),
        1,
    ):
        inp(w2, 58, c, v)

    # Blank Employer Burden Override so Assumptions DefaultBurden drives forecast
    w5 = wb["05_Labour"]
    inp(w5, 27, 4, "")  # was 0

    w4 = wb["04_Products"]

    # --- Four-flavour assortment masters (PRD-CUS, PRD-BLK) ---
    # Physical products
    for c, v in enumerate(
        ("PRD-CUS", "Custard daifuku", "Daifuku", "RCP-CUS-FIN", "piece", "Batch", "Same-day dispose", 0.9, "Active"),
        1,
    ):
        inp(w4, 8, c, v)
    for c, v in enumerate(
        ("PRD-BLK", "Black sesame daifuku", "Daifuku", "RCP-BLK-FIN", "piece", "Batch", "Same-day dispose", 0.9, "Active"),
        1,
    ):
        inp(w4, 9, c, v)
    # Materials for new flavours (reserve rows on 02)
    for c, v in enumerate(
        ("MAT-CUS", "Custard filling", "Filling", "Ingredient", "SUP-DEMO", "g", "g", 1.0, "Active", "DEMO", "Four-flavour"),
        1,
    ):
        inp(w2, 15, c, v)
    for c, v in enumerate(
        ("MAT-BLK", "Black sesame", "Filling", "Ingredient", "SUP-DEMO", "g", "g", 1.0, "Active", "DEMO", "Four-flavour"),
        1,
    ):
        inp(w2, 16, c, v)
    for c, v in enumerate(
        ("MAT-CSK", "Custard skin", "Skin", "Ingredient", "SUP-DEMO", "g", "g", 1.0, "Active", "DEMO", "Four-flavour"),
        1,
    ):
        inp(w2, 17, c, v)
    for c, v in enumerate(
        ("MAT-BSK", "Black sesame skin", "Skin", "Ingredient", "SUP-DEMO", "g", "g", 1.0, "Active", "DEMO", "Four-flavour"),
        1,
    ):
        inp(w2, 18, c, v)
    # Prices for new materials (rows 59-62)
    for i, row in enumerate(
        [
            ("PRC-CUS", "MAT-CUS", "SUP-DEMO", 1, 0.40, "Base", "2026-01-01", "2099-12-31", "Active", "DEMO", "Four-flavour"),
            ("PRC-BLK", "MAT-BLK", "SUP-DEMO", 1, 0.35, "Base", "2026-01-01", "2099-12-31", "Active", "DEMO", "Four-flavour"),
            ("PRC-CSK", "MAT-CSK", "SUP-DEMO", 1, 0.25, "Base", "2026-01-01", "2099-12-31", "Active", "DEMO", "Four-flavour"),
            ("PRC-BSK", "MAT-BSK", "SUP-DEMO", 1, 0.25, "Base", "2026-01-01", "2099-12-31", "Active", "DEMO", "Four-flavour"),
        ]
    ):
        for c, v in enumerate(row, 1):
            inp(w2, 59 + i, c, v)
    # Recipe headers
    w3 = wb["03_Recipes"]
    for c, v in enumerate(("RCP-CUS-FIN", "Custard daifuku finished", "Finished Product", "PRD-CUS", "piece", 1, "v1"), 1):
        inp(w3, 9, c, v)
    for c, v in enumerate(("RCP-BLK-FIN", "Black sesame daifuku finished", "Finished Product", "PRD-BLK", "piece", 1, "v1"), 1):
        inp(w3, 10, c, v)
    # Recipe lines (append after RL-012 at row 48)
    for i, row in enumerate(
        [
            ("RL-013", "RCP-CUS-FIN", "v1", "Material", "MAT-CSK", "Custard skin", 1),
            ("RL-014", "RCP-CUS-FIN", "v1", "Material", "MAT-CUS", "Custard filling", 1),
            ("RL-015", "RCP-BLK-FIN", "v1", "Material", "MAT-BSK", "Black sesame skin", 1),
            ("RL-016", "RCP-BLK-FIN", "v1", "Material", "MAT-BLK", "Black sesame", 1),
        ]
    ):
        for c, v in enumerate(row, 1):
            inp(w3, 49 + i, c, v)
        inp(w3, 49 + i, 10, "Active")
    # SKU-BOX note + 4-comp composition (1 each of 4 flavours)
    for c, v in enumerate(
        ("SKU-BOX", "Four-piece box", "Bundle", "box", "TAX-DEMO-0", "Active", "DEMO", "2 STR + 2 MAT"),
        1,
    ):
        inp(w4, 39, c, v)
    # Replace SC-003/004 and add SC-008/009 for box slots 3-4
    for c, v in enumerate(("SC-003", "SKU-BOX", "PRD-STR", 2, "Active"), 1):
        inp(w4, 115, c, v)
    for c, v in enumerate(("SC-004", "SKU-BOX", "PRD-MAT", 2, "Active"), 1):
        inp(w4, 116, c, v)
    for c, v in enumerate(("SC-008", "SKU-BOX", "PRD-CUS", 1, "Inactive"), 1):
        inp(w4, 120, c, v)
    for c, v in enumerate(("SC-009", "SKU-BOX", "PRD-BLK", 1, "Inactive"), 1):
        inp(w4, 121, c, v)
    # Pack wraps for new products
    for c, v in enumerate(("PK-005", "Physical Product", "PRD-CUS", "MAT-WRAP", 1, "Production", "Sellable", "Active", ""), 1):
        inp(w4, 160, c, v)
    for c, v in enumerate(("PK-006", "Physical Product", "PRD-BLK", "MAT-WRAP", 1, "Production", "Sellable", "Active", ""), 1):
        inp(w4, 161, c, v)
    # Production / shifts / purchases / opkeys for CUS+BLK (keep Fixture A STR/MAT/TEA volumes)
    # PP-004/005: produce enough for 10 boxes × 1 each + buffer

    for c, v in enumerate(("SKU-SET", "Strawberry + tea set", "Bundle", "set", "TAX-DEMO-0", "Active", "DEMO", "1 STR + 1 TEA"), 1):
        inp(w4, 41, c, v)
    for c, v in enumerate(
        ("CP-SET-RET", "SKU-SET", "CH-RETAIL", 7.00, "Tax Exclusive", "TAX-DEMO-0", "Base", "2026-01-01", "2099-12-31", "Active", ""),
        1,
    ):
        inp(w4, 74, c, v)
    # Upside/Downside channel prices (equal economics) so scenario-tagged sales resolve
    _cp_extra = [
        ("CP-STR-RET-U", "SKU-STR", "CH-RETAIL", 5.00, "Tax Exclusive", "TAX-DEMO-0", "Upside", "2026-01-01", "2099-12-31", "Active", ""),
        ("CP-MAT-RET-U", "SKU-MAT", "CH-RETAIL", 4.00, "Tax Exclusive", "TAX-DEMO-0", "Upside", "2026-01-01", "2099-12-31", "Active", ""),
        ("CP-BOX-WH-U", "SKU-BOX", "CH-WHOLESALE", 18.00, "Tax Exclusive", "TAX-DEMO-0", "Upside", "2026-01-01", "2099-12-31", "Active", ""),
        ("CP-TEA-RET-U", "SKU-TEA", "CH-RETAIL", 3.00, "Tax Exclusive", "TAX-DEMO-0", "Upside", "2026-01-01", "2099-12-31", "Active", ""),
        ("CP-SET-RET-U", "SKU-SET", "CH-RETAIL", 7.00, "Tax Exclusive", "TAX-DEMO-0", "Upside", "2026-01-01", "2099-12-31", "Active", ""),
        ("CP-STR-RET-D", "SKU-STR", "CH-RETAIL", 5.00, "Tax Exclusive", "TAX-DEMO-0", "Downside", "2026-01-01", "2099-12-31", "Active", ""),
        ("CP-MAT-RET-D", "SKU-MAT", "CH-RETAIL", 4.00, "Tax Exclusive", "TAX-DEMO-0", "Downside", "2026-01-01", "2099-12-31", "Active", ""),
        ("CP-BOX-WH-D", "SKU-BOX", "CH-WHOLESALE", 18.00, "Tax Exclusive", "TAX-DEMO-0", "Downside", "2026-01-01", "2099-12-31", "Active", ""),
        ("CP-TEA-RET-D", "SKU-TEA", "CH-RETAIL", 3.00, "Tax Exclusive", "TAX-DEMO-0", "Downside", "2026-01-01", "2099-12-31", "Active", ""),
        ("CP-SET-RET-D", "SKU-SET", "CH-RETAIL", 7.00, "Tax Exclusive", "TAX-DEMO-0", "Downside", "2026-01-01", "2099-12-31", "Active", ""),
    ]
    for i, row in enumerate(_cp_extra):
        for c, v in enumerate(row, 1):
            inp(w4, 75 + i, c, v)

    # Composition header + ParentSKU|Seq helper key (INPUT) on column F
    w4.cell(row=112, column=6, value="ParentSKU|Seq")
    w4.cell(row=112, column=6).font = FONT_HEADER
    w4.cell(row=112, column=6).fill = FILL_HEADER

    # ParentSKU|Seq derived from editable Parent SKU (col B) + running seq — not hardcoded DEMO keys
    for r in range(113, 153):
        calc(
            w4,
            r,
            6,
            f'=IF(OR(B{r}="",B{r}=0),"",B{r}&"|"&COUNTIF($B$113:B{r},B{r}))',
        )

    for c, v in enumerate(("SC-006", "SKU-SET", "PRD-STR", 1, "Active"), 1):
        inp(w4, 118, c, v)
    for c, v in enumerate(("SC-007", "SKU-SET", "PRD-TEA", 1, "Active"), 1):
        inp(w4, 119, c, v)

    for c, v in enumerate(("PK-004", "Physical Product", "PRD-TEA", "MAT-CUP", 1, "Sale", "Physical unit sold", "Active", ""), 1):
        inp(w4, 159, c, v)

    # Channel Price retrieval helpers (cols L–O) — replace fragile per-row SUMPRODUCT
    w4.cell(row=69, column=12, value="LookupKey")
    w4.cell(row=69, column=13, value="Applicable")
    w4.cell(row=69, column=14, value="FromYM")
    w4.cell(row=69, column=15, value="ToYM")
    w4.cell(row=69, column=16, value="Price Basis")
    w4.cell(row=69, column=17, value="Tax Rate")
    for c in range(12, 18):
        w4.cell(row=69, column=c).font = FONT_HEADER
        w4.cell(row=69, column=c).fill = FILL_HEADER
    for r in range(70, 101):
        # LookupKey = SKU|Channel|Scenario
        calc(w4, r, 12, f'=IF(OR(B{r}="",B{r}=0),"",B{r}&"|"&C{r}&"|"&G{r})')
        calc(w4, r, 13, f'=IF(OR(A{r}="",A{r}=0),"",IF(LOWER(J{r})="active",1,0))')
        # Effective month bounds as INPUT text for sales-month dating
        if 70 <= r <= 84:
            # FromYM/ToYM from editable Effective From/To (H/I), not forecast start
            calc(
                w4,
                r,
                14,
                f'=IF(OR(A{r}="",H{r}=""),"",IF(ISNUMBER(H{r}),TEXT(H{r},"yyyy-mm"),'
                f'IF(AND(LEN(H{r})>=7,MID(H{r},5,1)="-"),LEFT(H{r},7),TEXT(DATEVALUE(H{r}),"yyyy-mm"))))',
            )
            calc(
                w4,
                r,
                15,
                f'=IF(OR(A{r}="",I{r}=""),"",IF(ISNUMBER(I{r}),TEXT(I{r},"yyyy-mm"),'
                f'IF(AND(LEN(I{r})>=7,MID(I{r},5,1)="-"),LEFT(I{r},7),TEXT(DATEVALUE(I{r}),"yyyy-mm"))))',
            )
            # Price Basis from Channel Price col E; rate from Tax Treatments (explicit 0 OK)
            link(w4, r, 16, f'=IF(A{r}="","",E{r})')
            calc(
                w4,
                r,
                17,
                f'=IF(A{r}="","",'
                f'IF(OR(F{r}="",COUNTIFS(\'07_Trading Terms\'!$A$22:$A$31,F{r},'
                f'\'07_Trading Terms\'!$D$22:$D$31,"Active")<>1),"",'
                f'XLOOKUP(F{r},\'07_Trading Terms\'!$A$22:$A$31,\'07_Trading Terms\'!$C$22:$C$31,"")))',
            )
        else:
            inp(w4, r, 14, "")
            inp(w4, r, 15, "")
            calc(w4, r, 16, f'=IF(A{r}="","",E{r})')
            calc(
                w4,
                r,
                17,
                f'=IF(A{r}="","",'
                f'IF(OR(F{r}="",COUNTIFS(\'07_Trading Terms\'!$A$22:$A$31,F{r},'
                f'\'07_Trading Terms\'!$D$22:$D$31,"Active")<>1),"",'
                f'XLOOKUP(F{r},\'07_Trading Terms\'!$A$22:$A$31,\'07_Trading Terms\'!$C$22:$C$31,"")))',
            )

    # Composition ParentSKU count helper (col G) — avoids brittle array SUMPRODUCT
    w4.cell(row=112, column=7, value="ParentSKU Count")
    w4.cell(row=112, column=7).font = FONT_HEADER
    w4.cell(row=112, column=7).fill = FILL_HEADER
    for r in range(113, 153):
        calc(w4, r, 7, f'=IF(OR(B{r}="",B{r}=0),"",COUNTIF($B$113:$B$152,B{r}))')

    # Supplier price FromYM/ToYM helpers for forecast purchase costing
    w2 = wb["02_Materials"]
    w2.cell(row=46, column=12, value="FromYM")
    w2.cell(row=46, column=13, value="ToYM")
    w2.cell(row=46, column=14, value="UnitPrice")
    w2.cell(row=46, column=15, value="Applicable")
    for c in range(12, 16):
        w2.cell(row=46, column=c).font = FONT_HEADER
        w2.cell(row=46, column=c).fill = FILL_HEADER
    w2.cell(row=46, column=18, value="Material|MonthKey")
    w2.cell(row=46, column=18).font = FONT_HEADER
    w2.cell(row=46, column=18).fill = FILL_HEADER
    # Expanded Material|Supplier|Month keys for Purchase Transaction XLOOKUP (no silent MUC)
    w2.cell(row=46, column=19, value="Mat|Sup|MonthKey")
    w2.cell(row=46, column=19).font = FONT_HEADER
    w2.cell(row=46, column=19).fill = FILL_HEADER
    for r in range(47, 76):
        # FromYM/ToYM derived from editable Effective From/To (cols G/H) — not forecast start.
        calc(
            w2,
            r,
            12,
            f'=IF(OR(A{r}="",A{r}=0,G{r}=""),"",IF(ISNUMBER(G{r}),TEXT(G{r},"yyyy-mm"),'
            f'IF(AND(LEN(G{r})>=7,MID(G{r},5,1)="-"),LEFT(G{r},7),TEXT(DATEVALUE(G{r}),"yyyy-mm"))))',
        )
        calc(
            w2,
            r,
            13,
            f'=IF(OR(A{r}="",A{r}=0,H{r}=""),"",IF(ISNUMBER(H{r}),TEXT(H{r},"yyyy-mm"),'
            f'IF(AND(LEN(H{r})>=7,MID(H{r},5,1)="-"),LEFT(H{r},7),TEXT(DATEVALUE(H{r}),"yyyy-mm"))))',
        )
        calc(
            w2,
            r,
            14,
            f'=IF(OR(A{r}="",A{r}=0,NOT(ISNUMBER(D{r})),D{r}=0,NOT(ISNUMBER(E{r}))),"",E{r}/D{r})',
        )
        calc(w2, r, 15, f'=IF(OR(A{r}="",A{r}=0),"",IF(LOWER(I{r})="active",1,0))')
        # Primary month key for XLOOKUP (FromYM)
        calc(w2, r, 18, f'=IF(OR(B{r}="",L{r}="",O{r}<>1),"",B{r}&"|"&L{r})')
        calc(
            w2,
            r,
            19,
            f'=IF(OR(B{r}="",C{r}="",L{r}="",O{r}<>1),"",B{r}&"|"&C{r}&"|"&L{r})',
        )

    # Purchase-price month expansion table (Material|Supplier|Month → UnitPrice) for all MONTHS
    # Placed below price records so Purchase Transaction Calc can XLOOKUP without SUMPRODUCT blanks
    exp_hdr = 78
    w2.cell(row=exp_hdr, column=1, value="Purchase Price Month Expansion (Base scenario)")
    w2.cell(row=exp_hdr, column=1).font = FONT_SECTION
    for c, h in enumerate(
        ["Expansion Key (Mat|Sup|Month)", "Unit Price", "Source Price Row", "Validation"], 1
    ):
        w2.cell(row=exp_hdr + 1, column=c, value=h)
        w2.cell(row=exp_hdr + 1, column=c).font = FONT_HEADER
        w2.cell(row=exp_hdr + 1, column=c).fill = FILL_HEADER
    # Active DEMO price rows 47,49-58 (skip 48 OLD); × 3 months
    active_price_rows = [47] + list(range(49, 59))
    er = exp_hdr + 2
    for pr in active_price_rows:
        for mi in range(MONTH_CAP):
            # Key uses calendar month cell (not hardcoded YYYY-MM)
            calc(
                w2,
                er,
                1,
                f'=IF(OR(B{pr}="",C{pr}="",O{pr}<>1,L{pr}="",M{pr}="",{cal_cell(mi)}="",'
                f'L{pr}>{cal_cell(mi)},M{pr}<{cal_cell(mi)}),"",'
                f'B{pr}&"|"&C{pr}&"|"&{cal_cell(mi)})',
            )
            calc(w2, er, 2, f'=IF(A{er}="","",N{pr})')
            meta(w2, er, 3, pr)
            calc(w2, er, 4, f'=IF(A{er}="","",IF(ISNUMBER(B{er}),"OK","INVALID"))')
            er += 1
    # Bound check — keep module constants in sync with this layout
    assert exp_hdr + 2 == PURCH_PRICE_EXP_FIRST
    assert er - 1 == PURCH_PRICE_EXP_LAST

    # Wage FromYM/ToYM for effective-dated forecast wages
    w5 = wb["05_Labour"]
    w5.cell(row=26, column=10, value="FromYM")
    w5.cell(row=26, column=11, value="ToYM")
    for c in range(10, 12):
        w5.cell(row=26, column=c).font = FONT_HEADER
        w5.cell(row=26, column=c).fill = FILL_HEADER
    for r in range(27, 56):
        if r == 27:
            link(w5, r, 10, f"={cal_cell(0)}")
            inp(w5, r, 11, "2099-12")
        else:
            inp(w5, r, 10, "")
            inp(w5, r, 11, "")


def add_trading_terms(wb):
    ws = wb.create_sheet("07_Trading Terms", 7)
    title(ws, "07_Trading Terms — DATA Master")
    ws["A2"] = (
        "Channels / Customers / Tax Treatments (DEMO illustrative rates only — "
        "not unsupported Canadian tax claims). Inactive terms must not be selected."
    )
    ws["A2"].font = FONT_SECTION
    headers = ["Record Type", "ID", "Name", "Notes", "Active Status"]
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    rows = [
        ("Channel", "CH-RETAIL", "Retail counter", "DEMO", "Active"),
        ("Channel", "CH-WHOLESALE", "Wholesale box", "DEMO", "Active"),
        ("Customer", "CUST-WALKIN", "Walk-in", "DEMO", "Active"),
        ("Customer", "CUST-BOX", "Box wholesale buyer", "DEMO", "Active"),
    ]
    for i, row in enumerate(rows):
        for c, v in enumerate(row, 1):
            inp(ws, 4 + i, c, v)
    # Tax Treatments table (explicit rate; zero ≠ missing; inactive rejected)
    ws["A20"] = "Tax Treatments (configurable DEMO)"
    ws["A20"].font = FONT_SECTION
    th = ["Tax Treatment ID", "Name", "Rate", "Active Status", "Notes"]
    for c, h in enumerate(th, 1):
        ws.cell(row=21, column=c, value=h)
    style_header(ws, 21, len(th))
    tax_rows = [
        ("TAX-DEMO-0", "No sales tax DEMO", 0, "Active", "Explicit zero rate — not missing config"),
        ("TAX-DEMO-13", "Illustrative 13% DEMO", 0.13, "Active", "Configurable assumption only"),
        ("TAX-INACTIVE", "Inactive example", 0.05, "Inactive", "Must not be selected when Inactive"),
    ]
    for i, row in enumerate(tax_rows):
        for c, v in enumerate(row, 1):
            inp(ws, 22 + i, c, v)
    # Keep legacy Tax record row for display compatibility
    for c, v in enumerate(("Tax", "TAX-DEMO-0", "No sales tax DEMO", "See Tax Treatments", "Active"), 1):
        inp(ws, 8, c, v)
    # Channel settlement timing (Fixture A: retail cash M0; wholesale box collect M+1)
    ws["A10"] = "Channel Settlement Terms"
    ws["A10"].font = FONT_SECTION
    sh = ["Channel ID", "Settlement Lag Months", "Payment Method", "Active Status", "Notes"]
    for c, h in enumerate(sh, 1):
        ws.cell(row=11, column=c, value=h)
    style_header(ws, 11, len(sh))
    for c, v in enumerate(("CH-RETAIL", 0, "Cash", "Active", "Collected in sale month"), 1):
        inp(ws, 12, c, v)
    for c, v in enumerate(("CH-WHOLESALE", 1, "Customer Credit", "Active", "Box AR collected next month"), 1):
        inp(ws, 13, c, v)
    # Supplier payment terms (default lag 0 = pay in purchase month)
    ws["A15"] = "Supplier Payment Terms"
    ws["A15"].font = FONT_SECTION
    sph = ["Supplier ID", "Payment Lag Months", "Payment Method", "Active Status", "Notes"]
    for c, h in enumerate(sph, 1):
        ws.cell(row=16, column=c, value=h)
    style_header(ws, 16, len(sph))
    for c, v in enumerate(("SUP-DEMO", 0, "Supplier Credit", "Active", "Fixture A paid in purchase month"), 1):
        inp(ws, 17, c, v)
    for r in range(18, 21):
        for c in range(1, len(sph) + 1):
            inp(ws, r, c, "")
    autosize(ws)


def add_activities(wb):
    ws = wb.create_sheet("08_Activities", 8)
    title(ws, "08_Activities — DATA Plan (Activities + Supply Pools)")
    ws["A2"] = "Activity Master"
    ws["A2"].font = FONT_SECTION
    ah = ["Activity ID", "Name", "Type", "Active Status", "Notes"]
    for c, h in enumerate(ah, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(ah))
    for c, v in enumerate(("ACT-M1", "Month 1 demo operations", "Production+Sales", "Active", "Fixture A"), 1):
        inp(ws, 4, c, v)
    for c, v in enumerate(("ACT-M2", "Month 2 continuing fixed costs", "Fixed-cost carry", "Active", "Fixture A M2 stub"), 1):
        inp(ws, 5, c, v)
    for c, v in enumerate(("ACT-M3", "Month 3 schedule coverage", "Fixed-cost carry", "Active", "v1.3 third month"), 1):
        inp(ws, 6, c, v)
    for c, v in enumerate(("ACT-M4", "Month 4 second sales month", "Production+Sales", "Active", "v1.5.4 multi-month recon"), 1):
        inp(ws, 7, c, v)

    ws["A8"] = "Supply Pools"
    ws["A8"].font = FONT_SECTION
    ph = [
        "Supply Pool ID",
        "Name",
        "Supply Date or Forecast Period",
        "Period Granularity",
        "Linked Activity ID",
        "Scenario ID",
        "Active Status",
        "Notes",
    ]
    for c, h in enumerate(ph, 1):
        ws.cell(row=9, column=c, value=h)
    style_header(ws, 9, len(ph))
    for c, v in enumerate(("POOL-M1", "Month 1 same-day pool", "2026-01", "Month", "ACT-M1", "Base", "Active", "DEMO Fixture A"), 1):
        inp(ws, 10, c, v)
    for c, v in enumerate(("POOL-M2", "Month 2 pool (zero prod/sales)", "2026-02", "Month", "ACT-M2", "Base", "Active", "FOH continues"), 1):
        inp(ws, 11, c, v)
    for c, v in enumerate(("POOL-M3", "Month 3 schedule pool", "2026-03", "Month", "ACT-M3", "Base", "Active", "Third month coverage"), 1):
        inp(ws, 12, c, v)
    for c, v in enumerate(("POOL-M4", "Month 4 second sales pool", "2026-04", "Month", "ACT-M4", "Base", "Active", "Second nonzero sales month"), 1):
        inp(ws, 13, c, v)
    for r in range(14, 9 + 1 + POOL_CAP):
        for c in range(1, len(ph) + 1):
            inp(ws, r, c, "")
    autosize(ws)


def add_sales_plan(wb):
    ws = wb.create_sheet("09_Sales Plan", 9)
    title(ws, "09_Sales Plan — DATA Plan (Fixture A M1; capacity ≥20)")
    headers = [
        "Sales Plan ID",
        "Forecast Month",
        "Supply Pool ID",
        "Activity ID",
        "Channel ID",
        "Customer ID",
        "Selling SKU ID",
        "Requested Selling Qty",
        "Approved Forecast Selling Qty",
        "Unit Price Override",
        "Price Basis Override",
        "Scenario ID",
        "Active Status",
        "Notes",
        "Settlement Lag Months Override",
        "Tax Treatment ID Override",
    ]
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    # Base fixture sales. Upside/Downside have equal-economics M1 copies (replace Base when
    # selected) so comparison shows nonzero sales per scenario while OPEX-switch freeze holds.
    sales = [
        ("SP-001", "2026-01", "POOL-M1", "ACT-M1", "CH-RETAIL", "CUST-WALKIN", "SKU-STR", 20, 20, None, None, "Base", "Active", "", None, None),
        ("SP-002", "2026-01", "POOL-M1", "ACT-M1", "CH-RETAIL", "CUST-WALKIN", "SKU-MAT", 12, 12, None, None, "Base", "Active", "", None, None),
        ("SP-003", "2026-01", "POOL-M1", "ACT-M1", "CH-WHOLESALE", "CUST-BOX", "SKU-BOX", 10, 10, None, None, "Base", "Active", "", None, None),
        ("SP-004", "2026-01", "POOL-M1", "ACT-M1", "CH-RETAIL", "CUST-WALKIN", "SKU-TEA", 6, 6, None, None, "Base", "Active", "", None, None),
        ("SP-005", "2026-01", "POOL-M1", "ACT-M1", "CH-RETAIL", "CUST-WALKIN", "SKU-SET", 4, 4, None, None, "Base", "Active", "", None, None),
        ("SP-U01", "2026-01", "POOL-M1", "ACT-M1", "CH-RETAIL", "CUST-WALKIN", "SKU-STR", 20, 20, None, None, "Upside", "Active", "Upside DEMO eq", None, None),
        ("SP-U02", "2026-01", "POOL-M1", "ACT-M1", "CH-RETAIL", "CUST-WALKIN", "SKU-MAT", 12, 12, None, None, "Upside", "Active", "Upside DEMO eq", None, None),
        ("SP-U03", "2026-01", "POOL-M1", "ACT-M1", "CH-WHOLESALE", "CUST-BOX", "SKU-BOX", 10, 10, None, None, "Upside", "Active", "Upside DEMO eq", None, None),
        ("SP-U04", "2026-01", "POOL-M1", "ACT-M1", "CH-RETAIL", "CUST-WALKIN", "SKU-TEA", 6, 6, None, None, "Upside", "Active", "Upside DEMO eq", None, None),
        ("SP-U05", "2026-01", "POOL-M1", "ACT-M1", "CH-RETAIL", "CUST-WALKIN", "SKU-SET", 4, 4, None, None, "Upside", "Active", "Upside DEMO eq", None, None),
        ("SP-D01", "2026-01", "POOL-M1", "ACT-M1", "CH-RETAIL", "CUST-WALKIN", "SKU-STR", 20, 20, None, None, "Downside", "Active", "Downside DEMO eq", None, None),
        ("SP-D02", "2026-01", "POOL-M1", "ACT-M1", "CH-RETAIL", "CUST-WALKIN", "SKU-MAT", 12, 12, None, None, "Downside", "Active", "Downside DEMO eq", None, None),
        ("SP-D03", "2026-01", "POOL-M1", "ACT-M1", "CH-WHOLESALE", "CUST-BOX", "SKU-BOX", 10, 10, None, None, "Downside", "Active", "Downside DEMO eq", None, None),
        ("SP-D04", "2026-01", "POOL-M1", "ACT-M1", "CH-RETAIL", "CUST-WALKIN", "SKU-TEA", 6, 6, None, None, "Downside", "Active", "Downside DEMO eq", None, None),
        ("SP-D05", "2026-01", "POOL-M1", "ACT-M1", "CH-RETAIL", "CUST-WALKIN", "SKU-SET", 4, 4, None, None, "Downside", "Active", "Downside DEMO eq", None, None),
        # M4 Base — second nonzero sales month (after M1–M3 cash path; does not alter Fixture A M1)
        ("SP-M4-01", "2026-04", "POOL-M4", "ACT-M4", "CH-RETAIL", "CUST-WALKIN", "SKU-STR", 10, 10, None, None, "Base", "Inactive", "mutation seed multi-month", None, None),
        ("SP-M4-02", "2026-04", "POOL-M4", "ACT-M4", "CH-RETAIL", "CUST-WALKIN", "SKU-MAT", 6, 6, None, None, "Base", "Inactive", "mutation seed multi-month", None, None),
    ]
    for i, row in enumerate(sales):
        for c, v in enumerate(row, 1):
            inp(ws, 4 + i, c, "" if v is None else v)
    # Preallocate CALC capacity + unconsumed overflow sentinel rows
    # Overflow pad beyond SALES_CAP left blank (no "" IDs for COUNTIFS capacity checks)
    _ = (4 + SALES_CAP + OVERFLOW_PAD)  # capacity documented; cells remain empty
    autosize(ws)


def add_production_plan(wb):
    ws = wb.create_sheet("10_Production Plan", 10)
    title(ws, "10_Production Plan — DATA Plan (Fixture A M1; session-tied; capacity blanks)")
    headers = [
        "Production Plan ID",
        "Forecast Month",
        "Supply Pool ID",
        "Activity ID",
        "Physical Product ID",
        "Planned Gross Production Qty",
        "Production Yield Override",
        "Active Status",
        "Production Session ID",
        "Notes",
        "Month|Pool|Product Key",
        "Scenario ID",
    ]
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    # Upside/Downside inherit Base production when they have no scenario-tagged PP rows.
    # Comparison shows Base production; mutation tests may add scenario PP rows (replace Base).
    prod = [
        ("PP-001", "2026-01", "POOL-M1", "ACT-M1", "PRD-STR", 60, 0.90, "Active", "SES-001", "yield 90% → 54 sellable", "Base"),
        ("PP-002", "2026-01", "POOL-M1", "ACT-M1", "PRD-MAT", 40, 0.90, "Active", "SES-002", "yield 90% → 36 sellable", "Base"),
        ("PP-003", "2026-01", "POOL-M1", "ACT-M1", "PRD-TEA", 10, 1.00, "Active", "SES-003", "yield 100% → 10 sellable", "Base"),
        ("PP-004", "2026-01", "POOL-M1", "ACT-M1", "PRD-CUS", 15, 0.90, "Inactive", "SES-004", "mutation seed four-flavour", "Base"),
        ("PP-005", "2026-01", "POOL-M1", "ACT-M1", "PRD-BLK", 15, 0.90, "Inactive", "SES-005", "mutation seed four-flavour", "Base"),
        ("PP-M4-01", "2026-04", "POOL-M4", "ACT-M4", "PRD-STR", 20, 0.90, "Inactive", "SES-M4-01", "mutation seed multi-month", "Base"),
        ("PP-M4-02", "2026-04", "POOL-M4", "ACT-M4", "PRD-MAT", 12, 0.90, "Inactive", "SES-M4-02", "mutation seed multi-month", "Base"),
    ]
    for i, row in enumerate(prod):
        vals = list(row)
        scen = vals.pop()
        for c, v in enumerate(vals, 1):
            inp(ws, 4 + i, c, v)
        r = 4 + i
        calc(ws, r, 11, f'=IF(OR(B{r}="",C{r}="",E{r}=""),"",B{r}&"|"&C{r}&"|"&E{r})')
        inp(ws, r, 12, scen)
    for r in range(4 + len(prod), 4 + PROD_CAP + OVERFLOW_PAD):
        calc(ws, r, 11, f'=IF(OR(B{r}="",C{r}="",E{r}=""),"",B{r}&"|"&C{r}&"|"&E{r})')
    autosize(ws)


def add_shift_plan(wb):
    ws = wb.create_sheet("11_Shift Plan", 11)
    title(ws, "11_Shift Plan — DATA Plan (planned payroll; shared-session ready)")
    ws["A2"] = (
        "Paid Person-hours = Employees × Paid Hours × Repetitions. "
        "Production Session ID defaults to one session per shift; shared sessions allocate once."
    )
    ws["A2"].font = FONT_SECTION
    headers = [
        "Shift Plan ID",
        "Forecast Month",
        "Supply Pool ID",
        "Labour Role ID",
        "Employees",
        "Paid Hours per Employee",
        "Repetitions",
        "Physical Product ID",
        "Production Session ID",
        "Wage Override",
        "Burden Override",
        "Classification",
        "Active Status",
        "Notes",
        "Scenario ID",
    ]
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    # Upside/Downside inherit Base shifts when they have no scenario-tagged rows.
    # Seed equal-economics copies so comparison shows nonzero payroll per scenario;
    # DL calc filters by Active Scenario (replace Base, not add).
    shifts = [
        ("SH-001", "2026-01", "POOL-M1", "LAB-PROD", 1, 3, 1, "PRD-STR", "SES-001", None, None, "Direct Production", "Active", "3 paid hrs → $60", "Base"),
        ("SH-002", "2026-01", "POOL-M1", "LAB-PROD", 1, 2, 1, "PRD-MAT", "SES-002", None, None, "Direct Production", "Active", "2 paid hrs → $40", "Base"),
        ("SH-003", "2026-01", "POOL-M1", "LAB-PROD", 1, 0.5, 1, "PRD-TEA", "SES-003", None, None, "Direct Production", "Active", "0.5 paid hrs", "Base"),
        ("SH-004", "2026-01", "POOL-M1", "LAB-PROD", 1, 0.75, 1, "PRD-CUS", "SES-004", None, None, "Direct Production", "Inactive", "mutation seed", "Base"),
        ("SH-005", "2026-01", "POOL-M1", "LAB-PROD", 1, 0.75, 1, "PRD-BLK", "SES-005", None, None, "Direct Production", "Inactive", "mutation seed", "Base"),
        ("SH-U01", "2026-01", "POOL-M1", "LAB-PROD", 1, 3.0, 1, "PRD-STR", "SES-001", None, None, "Direct Production", "Active", "Upside eq hrs", "Upside"),
        ("SH-U02", "2026-01", "POOL-M1", "LAB-PROD", 1, 2.0, 1, "PRD-MAT", "SES-002", None, None, "Direct Production", "Active", "Upside eq hrs", "Upside"),
        ("SH-U03", "2026-01", "POOL-M1", "LAB-PROD", 1, 0.5, 1, "PRD-TEA", "SES-003", None, None, "Direct Production", "Active", "Upside eq hrs", "Upside"),
        ("SH-D01", "2026-01", "POOL-M1", "LAB-PROD", 1, 3.0, 1, "PRD-STR", "SES-001", None, None, "Direct Production", "Active", "Downside eq hrs", "Downside"),
        ("SH-D02", "2026-01", "POOL-M1", "LAB-PROD", 1, 2.0, 1, "PRD-MAT", "SES-002", None, None, "Direct Production", "Active", "Downside eq hrs", "Downside"),
        ("SH-D03", "2026-01", "POOL-M1", "LAB-PROD", 1, 0.5, 1, "PRD-TEA", "SES-003", None, None, "Direct Production", "Active", "Downside eq hrs", "Downside"),
        ("SH-M4-01", "2026-04", "POOL-M4", "LAB-PROD", 1, 1.0, 1, "PRD-STR", "SES-M4-01", None, None, "Direct Production", "Inactive", "mutation seed multi-month", "Base"),
        ("SH-M4-02", "2026-04", "POOL-M4", "LAB-PROD", 1, 0.75, 1, "PRD-MAT", "SES-M4-02", None, None, "Direct Production", "Inactive", "mutation seed multi-month", "Base"),
    ]
    for i, row in enumerate(shifts):
        for c, v in enumerate(row, 1):
            if v is None:
                continue
            inp(ws, 4 + i, c, v)
    # Overflow pad left blank (no "" IDs)
    autosize(ws)


def add_purchase_plan(wb):
    ws = wb.create_sheet("12_Purchase Plan", 12)
    title(ws, "12_Purchase Plan — DATA Plan (buy = M1 consumption; capacity blanks)")
    headers = [
        "Purchase Plan ID",
        "Forecast Month",
        "Material ID",
        "Purchase Qty (base)",
        "Active Status",
        "Supplier ID",
        "Unit Cost Override",
        "Notes",
        "Override Flag",
        "Payment Lag Months Override",
        "Scenario ID",
    ]
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    # Base purchases; Upside/Downside inherit unless scenario-tagged rows added later
    purchases = [
        ("PU-001", "2026-01", "MAT-GF", 6, "Active", "SUP-DEMO", None, "skin explode", "Base"),
        ("PU-002", "2026-01", "MAT-ST", 6, "Active", "SUP-DEMO", None, "skin explode", "Base"),
        ("PU-003", "2026-01", "MAT-FILL", 60, "Active", "SUP-DEMO", None, "", "Base"),
        ("PU-004", "2026-01", "MAT-FRUIT", 60, "Active", "SUP-DEMO", None, "", "Base"),
        ("PU-005", "2026-01", "MAT-MATCHA", 40, "Active", "SUP-DEMO", None, "", "Base"),
        ("PU-006", "2026-01", "MAT-MFILL", 40, "Active", "SUP-DEMO", None, "", "Base"),
        ("PU-007", "2026-01", "MAT-MSK", 40, "Active", "SUP-DEMO", None, "", "Base"),
        ("PU-008", "2026-01", "MAT-TEA", 10, "Active", "SUP-DEMO", None, "", "Base"),
        ("PU-009", "2026-01", "MAT-WRAP", 90, "Active", "SUP-DEMO", None, "sellable daifuku pack", "Base"),
        ("PU-010", "2026-01", "MAT-BOX", 10, "Active", "SUP-DEMO", None, "boxes sold", "Base"),
        ("PU-011", "2026-01", "MAT-CUP", 10, "Active", "SUP-DEMO", None, "tea physical sold", "Base"),
        ("PU-012", "2026-01", "MAT-CUS", 15, "Active", "SUP-DEMO", None, "four-flavour", "Base"),
        ("PU-013", "2026-01", "MAT-BLK", 15, "Active", "SUP-DEMO", None, "four-flavour", "Base"),
        ("PU-014", "2026-01", "MAT-CSK", 15, "Active", "SUP-DEMO", None, "four-flavour", "Base"),
        ("PU-015", "2026-01", "MAT-BSK", 15, "Active", "SUP-DEMO", None, "four-flavour", "Base"),
        # Distinct Upside/Downside purchase qtys for comparison (eq economics for freeze)
        ("PU-U01", "2026-01", "MAT-GF", 6, "Active", "SUP-DEMO", None, "Upside eq", "Upside"),
        ("PU-U02", "2026-01", "MAT-ST", 6, "Active", "SUP-DEMO", None, "Upside eq", "Upside"),
        ("PU-U03", "2026-01", "MAT-FILL", 60, "Active", "SUP-DEMO", None, "Upside eq", "Upside"),
        ("PU-U04", "2026-01", "MAT-FRUIT", 60, "Active", "SUP-DEMO", None, "Upside eq", "Upside"),
        ("PU-U05", "2026-01", "MAT-MATCHA", 40, "Active", "SUP-DEMO", None, "Upside eq", "Upside"),
        ("PU-U06", "2026-01", "MAT-MFILL", 40, "Active", "SUP-DEMO", None, "Upside eq", "Upside"),
        ("PU-U07", "2026-01", "MAT-MSK", 40, "Active", "SUP-DEMO", None, "Upside eq", "Upside"),
        ("PU-U08", "2026-01", "MAT-TEA", 10, "Active", "SUP-DEMO", None, "Upside eq", "Upside"),
        ("PU-U09", "2026-01", "MAT-WRAP", 90, "Active", "SUP-DEMO", None, "Upside eq", "Upside"),
        ("PU-U10", "2026-01", "MAT-BOX", 10, "Active", "SUP-DEMO", None, "Upside eq", "Upside"),
        ("PU-U11", "2026-01", "MAT-CUP", 10, "Active", "SUP-DEMO", None, "Upside eq", "Upside"),
        ("PU-M4-01", "2026-04", "MAT-GF", 2, "Inactive", "SUP-DEMO", None, "M4", "Base"),
        ("PU-M4-02", "2026-04", "MAT-ST", 2, "Inactive", "SUP-DEMO", None, "M4", "Base"),
        ("PU-M4-03", "2026-04", "MAT-FILL", 20, "Inactive", "SUP-DEMO", None, "M4", "Base"),
        ("PU-M4-04", "2026-04", "MAT-FRUIT", 20, "Inactive", "SUP-DEMO", None, "M4", "Base"),
        ("PU-M4-05", "2026-04", "MAT-MATCHA", 12, "Inactive", "SUP-DEMO", None, "M4", "Base"),
        ("PU-M4-06", "2026-04", "MAT-MFILL", 12, "Inactive", "SUP-DEMO", None, "M4", "Base"),
        ("PU-M4-07", "2026-04", "MAT-MSK", 12, "Inactive", "SUP-DEMO", None, "M4", "Base"),
        ("PU-M4-08", "2026-04", "MAT-WRAP", 30, "Inactive", "SUP-DEMO", None, "M4", "Base"),
    ]
    for i, row in enumerate(purchases):
        vals = list(row)
        scen = vals.pop()
        for c, v in enumerate(vals, 1):
            if v is None or v == "":
                continue
            inp(ws, 4 + i, c, v)
        calc(ws, 4 + i, 9, f'=IF(ISNUMBER(G{4+i}),1,0)')
        inp(ws, 4 + i, 11, scen)
    for r in range(4 + len(purchases), 4 + PURCH_CAP + OVERFLOW_PAD):
        calc(ws, r, 9, f'=IF(ISNUMBER(G{r}),1,0)')
    autosize(ws)


def add_operational_keys(wb):
    """DATA Operational Key Register — Scenario×Month×Pool×Product (capacity ≥15)."""
    ws = wb.create_sheet("15_Operational Keys", 15)
    title(ws, "15_Operational Keys — DATA Register (operational grain)")
    ws["A2"] = (
        "Unique key = Scenario × Forecast Month × Supply Pool × Physical Product. "
        "Union of demand+supply keys. Empty INPUT rows for additional keys."
    )
    ws["A2"].font = FONT_SECTION
    headers = [
        "Operational Key ID",
        "Scenario ID",
        "Forecast Month",
        "Supply Pool ID",
        "Physical Product ID",
        "Composite Key",
        "Active Status",
        "Notes",
    ]
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    seeds = [
        ("OK-001", "Base", "2026-01", "POOL-M1", "PRD-STR", "Active", "Fixture A M1 STR"),
        ("OK-002", "Base", "2026-01", "POOL-M1", "PRD-MAT", "Active", "Fixture A M1 MAT"),
        ("OK-003", "Base", "2026-01", "POOL-M1", "PRD-TEA", "Active", "Fixture A M1 TEA"),
        ("OK-008", "Base", "2026-01", "POOL-M1", "PRD-CUS", "Inactive", "Mutation seed CUS"),
        ("OK-009", "Base", "2026-01", "POOL-M1", "PRD-BLK", "Inactive", "Mutation seed BLK"),
        ("OK-004", "Base", "2026-02", "POOL-M2", "PRD-STR", "Active", "M2 demand/supply key"),
        ("OK-005", "Base", "2026-02", "POOL-M2", "PRD-MAT", "Active", "Optional M2 MAT"),
        ("OK-006", "Base", "2026-02", "POOL-M2", "PRD-TEA", "Active", "Optional M2 TEA"),
        ("OK-007", "Base", "2026-03", "POOL-M3", "PRD-STR", "Active", "M3 capacity/schedule key"),
        ("OK-M4-01", "Base", "2026-04", "POOL-M4", "PRD-STR", "Inactive", "mutation seed multi-month"),
        ("OK-M4-02", "Base", "2026-04", "POOL-M4", "PRD-MAT", "Inactive", "mutation seed multi-month"),
        # Upside/Downside OpKeys exist as scenario-dim register rows but stay Inactive so
        # equal-economics scenarios inherit Base OpKeys (full DM/DL/OH/pack cost chain).
        # Activate + add scenario PP/shifts/purchases when modeling true alternate ops grain.
        ("OK-U01", "Upside", "2026-01", "POOL-M1", "PRD-STR", "Inactive", "Upside M1 STR (inherit Base OK)"),
        ("OK-U02", "Upside", "2026-01", "POOL-M1", "PRD-MAT", "Inactive", "Upside M1 MAT (inherit Base OK)"),
        ("OK-U03", "Upside", "2026-01", "POOL-M1", "PRD-TEA", "Inactive", "Upside M1 TEA (inherit Base OK)"),
        ("OK-D01", "Downside", "2026-01", "POOL-M1", "PRD-STR", "Inactive", "Downside M1 STR (inherit Base OK)"),
        ("OK-D02", "Downside", "2026-01", "POOL-M1", "PRD-MAT", "Inactive", "Downside M1 MAT (inherit Base OK)"),
        ("OK-D03", "Downside", "2026-01", "POOL-M1", "PRD-TEA", "Inactive", "Downside M1 TEA (inherit Base OK)"),
    ]
    for i, (oid, scen, month, pool, prd, active, notes) in enumerate(seeds):
        r = 4 + i
        inp(ws, r, 1, oid)
        inp(ws, r, 2, scen)
        inp(ws, r, 3, month)
        inp(ws, r, 4, pool)
        inp(ws, r, 5, prd)
        calc(ws, r, 6, f'=IF(OR(B{r}="",C{r}="",D{r}="",E{r}=""),"",B{r}&"|"&C{r}&"|"&D{r}&"|"&E{r})')
        inp(ws, r, 7, active)
        inp(ws, r, 8, notes)
        # Duplicate count helper
        calc(ws, r, 9, f'=IF(F{r}="","",COUNTIF($F$4:$F${3+OP_CAP},F{r}))')
    for r in range(4 + len(seeds), 4 + OP_CAP + OVERFLOW_PAD):
        calc(ws, r, 6, f'=IF(OR(B{r}="",C{r}="",D{r}="",E{r}=""),"",B{r}&"|"&C{r}&"|"&D{r}&"|"&E{r})')
        calc(ws, r, 9, f'=IF(F{r}="","",COUNTIF($F$4:$F${3+OP_CAP},F{r}))')
    # Header for duplicate helper
    ws.cell(row=3, column=9, value="Composite Dup Count")
    ws.cell(row=3, column=9).font = FONT_HEADER
    ws.cell(row=3, column=9).fill = FILL_HEADER
    autosize(ws)
    return {"op_first": 4, "op_last": 3 + OP_CAP}


def add_opening_balances(wb):
    ws = wb.create_sheet("16_Opening Balances")
    title(ws, "16_Opening Balances — DATA (materials + Opening Accounts; Fixture A)")
    meta(
        ws,
        2,
        1,
        "Opening Qty/Value feed WA. Accounts: Cash/AR/AP/FA/AD/Debt/Capital/RE/Tax connected to FS. No equity plug.",
    )
    headers = [
        "Material ID",
        "Opening Qty (base)",
        "Opening Value CAD",
        "As-Of Month",
        "Scenario ID",
        "Notes",
    ]
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    for i in range(OPEN_CAP):
        r = 4 + i
        src = 4 + i
        link(ws, r, 1, f"=IF(OR('02_Materials'!A{src}=\"\",'02_Materials'!A{src}=0),\"\",'02_Materials'!A{src})")
        inp(ws, r, 2, 0)
        inp(ws, r, 3, 0)
        inp(ws, r, 4, "2026-01")
        inp(ws, r, 5, "Base")
        inp(ws, r, 6, "")
    acct_start = 4 + OPEN_CAP + 2
    ws.cell(row=acct_start, column=1, value="Opening Accounts").font = FONT_SECTION
    ah = ["Account ID", "Account Category", "Opening Amount", "Scenario ID", "Status", "Notes"]
    for c, h in enumerate(ah, 1):
        ws.cell(row=acct_start + 1, column=c, value=h)
    style_header(ws, acct_start + 1, len(ah))
    # Fixed row map for FS links (do not reorder without updating returns)
    accounts = [
        ("OA-CASH", "Cash", 1000, "Base", "Active", "Fixture A opening cash"),
        ("OA-EQUITY", "Contributed Capital", 1000, "Base", "Active", "Fixture A opening equity"),
        ("OA-AR", "Customer AR", 0, "Base", "Active", "Opening AR feeds WC roll"),
        ("OA-AP", "Supplier AP", 0, "Base", "Active", "Opening AP feeds WC roll"),
        ("OA-DEBT", "Debt Principal", 0, "Base", "Active", "Opening debt feeds 26"),
        ("OA-RE", "Retained Earnings", 0, "Base", "Active", "Opening RE feeds equity"),
        ("OA-FA", "Gross Fixed Assets", 0, "Base", "Active", "Opening FA gross"),
        ("OA-AD", "Accumulated Depreciation", 0, "Base", "Active", "Opening AD"),
        ("OA-TAX", "Tax Payable", 0, "Base", "Active", "Opening tax payable"),
        ("OA-INV", "Materials Inventory", 0, "Base", "Active", "Summary; detail from material rows"),
    ]
    for i, row in enumerate(accounts):
        for c, v in enumerate(row, 1):
            inp(ws, acct_start + 2 + i, c, v)
    for r in range(acct_start + 2 + len(accounts), acct_start + 2 + OPEN_ACCT_CAP):
        for c in range(1, len(ah) + 1):
            inp(ws, r, c, "")
    # Material inventory opening value helper (authoritative detail sum)
    inv_helper = acct_start + 2 + OPEN_ACCT_CAP + 2
    meta(ws, inv_helper, 1, "Materials Opening Value (sum)")
    calc(ws, inv_helper, 2, f"=SUMIF(E4:E{3+OPEN_CAP},\"Base\",C4:C{3+OPEN_CAP})")
    autosize(ws)
    base = acct_start + 2
    # Derive OA-INV control from authoritative material detail (no self-compare)
    oa_inv_row = base + 9
    link(ws, oa_inv_row, 3, f"=B{inv_helper}")
    return {
        "acct_first": base,
        "acct_last": acct_start + 1 + OPEN_ACCT_CAP,
        "cash_open_cell": f"'16_Opening Balances'!C{base}",
        "equity_open_cell": f"'16_Opening Balances'!C{base + 1}",
        "ar_open_cell": f"'16_Opening Balances'!C{base + 2}",
        "ap_open_cell": f"'16_Opening Balances'!C{base + 3}",
        "debt_open_cell": f"'16_Opening Balances'!C{base + 4}",
        "re_open_cell": f"'16_Opening Balances'!C{base + 5}",
        "fa_gross_open_cell": f"'16_Opening Balances'!C{base + 6}",
        "fa_ad_open_cell": f"'16_Opening Balances'!C{base + 7}",
        "tax_open_cell": f"'16_Opening Balances'!C{base + 8}",
        "inv_control_cell": f"'16_Opening Balances'!C{oa_inv_row}",
        "inv_detail_sum_cell": f"'16_Opening Balances'!B{inv_helper}",
        "inv_open_cell": f"'16_Opening Balances'!B{inv_helper}",
    }


def add_quantity_calc(wb):
    ws = wb.create_sheet("17_Quantity Calc")
    title(ws, "17_Quantity Calc — CALC (SKU×slot expansion + operational recon)")
    ws["A2"] = (
        f"Table A — Demand Expansion | sales×{COMP_SLOTS} slots via XLOOKUP(ParentSKU|Seq); "
        f"capacity {EXP_CAP}. Table B keys off Operational Key Register (not PP ID)."
    )
    ws["A2"].font = FONT_SECTION

    ah = [
        "Expansion ID",
        "Sales Plan ID",
        "Forecast Month",
        "Supply Pool ID",
        "SKU ID",
        "Sales Active",
        "Approved Selling Qty",
        "Requested Selling Qty",
        "Slot",
        "Lookup Key",
        "Composition ID",
        "Physical Product ID",
        "Physical Qty per SKU",
        "Comp Active",
        "Approved Physical Qty",
        "Requested Physical Qty",
        "Validation",
        "Demand Op Key",
    ]
    for c, h in enumerate(ah, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(ah))

    COMP_KEY = "'04_Products'!$F$113:$F$152"
    COMP_ID = "'04_Products'!$A$113:$A$152"
    COMP_PRD = "'04_Products'!$C$113:$C$152"
    COMP_QTY = "'04_Products'!$D$113:$D$152"
    COMP_ACT = "'04_Products'!$E$113:$E$152"
    COMP_SKU = "'04_Products'!$B$113:$B$152"

    for i in range(EXP_CAP):
        r = 4 + i
        sales_row = 4 + (i // COMP_SLOTS)
        slot = (i % COMP_SLOTS) + 1
        inp(ws, r, 1, f"EX-{i+1:03d}")
        link(ws, r, 2, f"='09_Sales Plan'!A{sales_row}")
        link(ws, r, 3, f"='09_Sales Plan'!B{sales_row}")
        link(ws, r, 4, f"='09_Sales Plan'!C{sales_row}")
        link(ws, r, 5, f"='09_Sales Plan'!G{sales_row}")
        link(ws, r, 6, f"='09_Sales Plan'!M{sales_row}")
        link(ws, r, 7, f"='09_Sales Plan'!I{sales_row}")
        link(ws, r, 8, f"='09_Sales Plan'!H{sales_row}")
        inp(ws, r, 9, slot)
        link(ws, r, 11, f'=IF(J{r}="","",XLOOKUP(J{r},{COMP_KEY},{COMP_ID},""))')
        link(ws, r, 12, f'=IF(J{r}="","",XLOOKUP(J{r},{COMP_KEY},{COMP_PRD},""))')
        link(ws, r, 13, f'=IF(J{r}="","",XLOOKUP(J{r},{COMP_KEY},{COMP_QTY},""))')
        link(ws, r, 14, f'=IF(J{r}="","",XLOOKUP(J{r},{COMP_KEY},{COMP_ACT},""))')
        # Scenario applicability: Active Scenario match, or Base inheritance when no Active sales
        _scen_ok = (
            f'OR(\'09_Sales Plan\'!L{sales_row}=\'01_Assumptions\'!D5,'
            f'AND(\'09_Sales Plan\'!L{sales_row}="Base",'
            f'COUNTIFS(\'09_Sales Plan\'!$L$4:$L${3+SALES_CAP},\'01_Assumptions\'!D5,'
            f'\'09_Sales Plan\'!$M$4:$M${3+SALES_CAP},"Active")=0))'
        )
        calc(
            ws,
            r,
            15,
            f'=IF(OR(B{r}="",LOWER(F{r})<>"active",K{r}="",LOWER(N{r})<>"active",'
            f'NOT(ISNUMBER(G{r})),NOT(ISNUMBER(M{r})),NOT({_scen_ok})),"",G{r}*M{r})',
        )
        calc(
            ws,
            r,
            16,
            f'=IF(OR(B{r}="",LOWER(F{r})<>"active",K{r}="",LOWER(N{r})<>"active",'
            f'NOT(ISNUMBER(H{r})),NOT(ISNUMBER(M{r})),NOT({_scen_ok})),"",H{r}*M{r})',
        )
        calc(
            ws,
            r,
            17,
            f'=IF(OR(B{r}="",B{r}=0),"",IF(K{r}="","N/A",'
            f'IF(OR(LOWER(F{r})<>"active",LOWER(N{r})<>"active",NOT({_scen_ok})),"N/A",'
            f'IF(OR(NOT(ISNUMBER(O{r})),XLOOKUP(J{r},{COMP_KEY},{COMP_SKU},"")<>E{r}),"INVALID","OK"))))',
        )
        # Demand OpKey = effective Scenario|Month|Pool|Product.
        # Effective scenario = Active when Active OpKeys exist, else Base inheritance —
        # not the sales line's Scenario ID (sales may be Upside while ops inherit Base).
        _eff_ok_scen = (
            f'IF(COUNTIFS(\'15_Operational Keys\'!$B$4:$B${3+OP_CAP},\'01_Assumptions\'!D5,'
            f'\'15_Operational Keys\'!$G$4:$G${3+OP_CAP},"Active")>0,'
            f'\'01_Assumptions\'!D5,"Base")'
        )
        calc(
            ws,
            r,
            18,
            f'=IF(OR(L{r}="",C{r}="",D{r}=""),"",'
            f'{_eff_ok_scen}&"|"&C{r}&"|"&D{r}&"|"&L{r})',
        )
        # Register hit helper (1/0) — Active OpKey only; blank when expansion not OK
        calc(
            ws,
            r,
            19,
            f'=IF(OR(R{r}="",Q{r}<>"OK"),"",'
            f'IF(COUNTIFS(\'15_Operational Keys\'!$F$4:$F${3+OP_CAP},R{r},'
            f'\'15_Operational Keys\'!$G$4:$G${3+OP_CAP},"Active")>0,1,0))',
        )

    # Extend header for helper
    ws.cell(row=3, column=19, value="Register Hit")
    ws.cell(row=3, column=19).font = FONT_HEADER
    ws.cell(row=3, column=19).fill = FILL_HEADER

    exp_first, exp_last = 4, 3 + EXP_CAP

    # Table B — Operational Reconciliation (one row per operational key)
    br = exp_last + 3
    ws.cell(
        row=br,
        column=1,
        value=f"Table B — Operational Reconciliation (Scenario×Month×Pool×Product; capacity {OP_CAP})",
    ).font = FONT_SECTION
    bh = [
        "Operational Key ID",
        "Scenario ID",
        "Forecast Month",
        "Supply Pool ID",
        "Physical Product ID",
        "Recipe ID",
        "Key Active",
        "Composite Key",
        "Planned Gross",
        "Effective Yield",
        "Planned Sellable",
        "Production Defects",
        "Approved Physical Demand",
        "Requested Physical Demand",
        "Unsold / Disposal Qty",
        "Feasibility",
        "Validation",
        "In Register",
    ]
    for c, h in enumerate(bh, 1):
        ws.cell(row=br + 1, column=c, value=h)
    style_header(ws, br + 1, len(bh))

    PP_ID = f"'10_Production Plan'!$A$4:$A${3+PROD_CAP}"
    PP_MONTH = f"'10_Production Plan'!$B$4:$B${3+PROD_CAP}"
    PP_POOL = f"'10_Production Plan'!$C$4:$C${3+PROD_CAP}"
    PP_PRD = f"'10_Production Plan'!$E$4:$E${3+PROD_CAP}"
    PP_GROSS = f"'10_Production Plan'!$F$4:$F${3+PROD_CAP}"
    PP_YIELD = f"'10_Production Plan'!$G$4:$G${3+PROD_CAP}"
    PP_ACT = f"'10_Production Plan'!$H$4:$H${3+PROD_CAP}"
    PP_SCEN = f"'10_Production Plan'!$L$4:$L${3+PROD_CAP}"

    for i in range(OP_CAP):
        r = br + 2 + i
        ok = 4 + i
        link(ws, r, 1, f"='15_Operational Keys'!A{ok}")
        link(ws, r, 2, f"='15_Operational Keys'!B{ok}")
        link(ws, r, 3, f"='15_Operational Keys'!C{ok}")
        link(ws, r, 4, f"='15_Operational Keys'!D{ok}")
        link(ws, r, 5, f"='15_Operational Keys'!E{ok}")
        calc(
            ws,
            r,
            6,
            f'=IF(OR(A{r}="",E{r}=""),"",XLOOKUP(E{r},\'04_Products\'!$A$4:$A$33,\'04_Products\'!$D$4:$D$33,""))',
        )
        link(ws, r, 7, f"='15_Operational Keys'!G{ok}")
        link(ws, r, 8, f"='15_Operational Keys'!F{ok}")
        # OpKey in-scope: must be Active AND (scenario match OR Base inherit when Active
        # has no Active OpKeys). Inactive scenario-dim rows never enter the cost chain.
        calc(
            ws,
            r,
            20,
            f'=IF(OR(A{r}="",A{r}=0,LOWER(G{r})<>"active"),0,'
            f'IF(OR(B{r}=\'01_Assumptions\'!D5,'
            f'AND(B{r}="Base",'
            f'COUNTIFS(\'15_Operational Keys\'!$B$4:$B${3+OP_CAP},\'01_Assumptions\'!D5,'
            f'\'15_Operational Keys\'!$G$4:$G${3+OP_CAP},"Active")=0)),1,0))',
        )
        if i == 0:
            ws.cell(row=br + 1, column=20, value="Scenario In Scope")
            ws.cell(row=br + 1, column=20).font = FONT_HEADER
            ws.cell(row=br + 1, column=20).fill = FILL_HEADER
        # Gross = active PP by Month+Pool+Product+Scenario (inherit Base PP when no scenario PP)
        # Only for in-scope OpKeys — prevents Base+Upside double-count
        calc(
            ws,
            r,
            9,
            f'=IF(OR(A{r}="",LOWER(G{r})<>"active",N(T{r})<>1),"",'
            f'SUMIFS({PP_GROSS},{PP_MONTH},C{r},{PP_POOL},D{r},{PP_PRD},E{r},{PP_ACT},"Active",'
            f'{PP_SCEN},IF(COUNTIFS({PP_SCEN},\'01_Assumptions\'!D5,{PP_ACT},"Active")>0,'
            f'\'01_Assumptions\'!D5,"Base")))',
        )
        # Effective yield: gross-weighted from Active-Scenario-applicable PP overrides
        calc(
            ws,
            r,
            10,
            f'=IF(OR(A{r}="",LOWER(G{r})<>"active",N(T{r})<>1),"",'
            f'IF(SUMPRODUCT(({PP_MONTH}=C{r})*({PP_POOL}=D{r})*({PP_PRD}=E{r})*({PP_ACT}="Active")*'
            f'({PP_SCEN}=IF(COUNTIFS({PP_SCEN},\'01_Assumptions\'!D5,{PP_ACT},"Active")>0,'
            f'\'01_Assumptions\'!D5,"Base"))*({PP_GROSS}))>0,'
            f'SUMPRODUCT(({PP_MONTH}=C{r})*({PP_POOL}=D{r})*({PP_PRD}=E{r})*({PP_ACT}="Active")*'
            f'({PP_SCEN}=IF(COUNTIFS({PP_SCEN},\'01_Assumptions\'!D5,{PP_ACT},"Active")>0,'
            f'\'01_Assumptions\'!D5,"Base"))*({PP_GROSS})*({PP_YIELD}))/'
            f'SUMPRODUCT(({PP_MONTH}=C{r})*({PP_POOL}=D{r})*({PP_PRD}=E{r})*({PP_ACT}="Active")*'
            f'({PP_SCEN}=IF(COUNTIFS({PP_SCEN},\'01_Assumptions\'!D5,{PP_ACT},"Active")>0,'
            f'\'01_Assumptions\'!D5,"Base"))*({PP_GROSS})),'
            f'IF(ISNUMBER(XLOOKUP(E{r},\'04_Products\'!$A$4:$A$33,\'04_Products\'!$H$4:$H$33,"")),'
            f'XLOOKUP(E{r},\'04_Products\'!$A$4:$A$33,\'04_Products\'!$H$4:$H$33,""),\'01_Assumptions\'!$D$9)))',
        )
        calc(
            ws,
            r,
            11,
            f'=IF(OR(A{r}="",A{r}=0,N(T{r})<>1,NOT(ISNUMBER(I{r})),NOT(ISNUMBER(J{r})),J{r}<=0,J{r}>1),"",I{r}*J{r})',
        )
        # Demand from SKU expansion Month+Pool+Product (active OK rows) — in-scope only
        calc(
            ws,
            r,
            13,
            f'=IF(OR(A{r}="",A{r}=0,LOWER(G{r})<>"active",N(T{r})<>1),"",SUMIFS($O${exp_first}:$O${exp_last},$L${exp_first}:$L${exp_last},E{r},'
            f'$D${exp_first}:$D${exp_last},D{r},$C${exp_first}:$C${exp_last},C{r},$Q${exp_first}:$Q${exp_last},"OK"))',
        )
        calc(
            ws,
            r,
            14,
            f'=IF(OR(A{r}="",A{r}=0,LOWER(G{r})<>"active",N(T{r})<>1),"",SUMIFS($P${exp_first}:$P${exp_last},$L${exp_first}:$L${exp_last},E{r},'
            f'$D${exp_first}:$D${exp_last},D{r},$C${exp_first}:$C${exp_last},C{r},$Q${exp_first}:$Q${exp_last},"OK"))',
        )
        calc(
            ws,
            r,
            15,
            f'=IF(OR(N(T{r})<>1,LOWER(G{r})<>"active",NOT(ISNUMBER(K{r})),NOT(ISNUMBER(M{r}))),"",MAX(0,K{r}-M{r}))',
        )
        # FAIL if demand>sellable OR (demand>0 and no/zero sellable); out-of-scope → N/A
        calc(
            ws,
            r,
            16,
            f'=IF(OR(A{r}="",A{r}=0),"",IF(OR(N(T{r})<>1,LOWER(G{r})<>"active"),"N/A",'
            f'IF(OR(NOT(ISNUMBER(K{r})),NOT(ISNUMBER(M{r}))),"INVALID",'
            f'IF(OR(M{r}>K{r},AND(M{r}>0,OR(NOT(ISNUMBER(K{r})),K{r}<=0))),"FAIL","PASS"))))',
        )
        calc(
            ws,
            r,
            17,
            f'=IF(OR(A{r}="",A{r}=0),"",IF(OR(N(T{r})<>1,LOWER(G{r})<>"active"),"N/A",'
            f'IF(OR(NOT(ISNUMBER(J{r})),J{r}<=0,J{r}>1,P{r}<>"PASS"),"INVALID","OK")))',
        )

    recon_first = br + 2
    recon_last = br + 1 + OP_CAP

    # Table C — Demand keys coverage vs operational register
    cov = recon_last + 3
    ws.cell(row=cov, column=1, value="Table C — Demand Key Coverage vs Operational Register").font = FONT_SECTION
    for c, h in enumerate(["Metric", "Value"], 1):
        ws.cell(row=cov + 1, column=c, value=h)
    style_header(ws, cov + 1, 2)
    # Active OK expansions with Register Hit=0 (empty rows must NOT count as 0)
    meta(ws, cov + 2, 1, "Demand keys missing from operational register")
    calc(
        ws,
        cov + 2,
        2,
        f'=IF(COUNTIFS($Q${exp_first}:$Q${exp_last},"OK",$S${exp_first}:$S${exp_last},0)>0,"FAIL","PASS")',
    )
    meta(ws, cov + 3, 1, "Composition slots >4 overflow")
    calc(
        ws,
        cov + 3,
        2,
        f'=IF(COUNTIF(\'04_Products\'!$G$113:$G$152,">"&{COMP_SLOTS})>0,"FAIL","PASS")',
    )
    meta(ws, cov + 4, 1, "Duplicate operational composite keys")
    calc(
        ws,
        cov + 4,
        2,
        f'=IF(COUNTIF(\'15_Operational Keys\'!$I$4:$I${3+OP_CAP},">1")>0,"FAIL","PASS")',
    )
    meta(ws, cov + 5, 1, "Any recon Validation INVALID")
    calc(
        ws,
        cov + 5,
        2,
        f'=IF(COUNTIF(Q{recon_first}:Q{recon_last},"INVALID")>0,"FAIL","PASS")',
    )

    snap = cov + 8
    ws.cell(row=snap, column=1, value="Quantity Snapshot").font = FONT_SECTION
    ws.cell(row=snap + 1, column=1, value="Metric")
    ws.cell(row=snap + 1, column=2, value="Value")
    style_header(ws, snap + 1, 2)
    metrics = [
        ("Any feasibility FAIL", f'=IF(COUNTIF(P{recon_first}:P{recon_last},"FAIL")>0,"FAIL","PASS")'),
        ("Expansion OK rows", f'=COUNTIF(Q{exp_first}:Q{exp_last},"OK")'),
        ("Recon OK rows", f'=COUNTIF(Q{recon_first}:Q{recon_last},"OK")'),
        ("Demand coverage", f"=B{cov+2}"),
        ("Composition slot overflow", f"=B{cov+3}"),
        ("Duplicate OpKeys", f"=B{cov+4}"),
        ("Recon validation", f"=B{cov+5}"),
    ]
    for i, (lab, fml) in enumerate(metrics):
        meta(ws, snap + 2 + i, 1, lab)
        calc(ws, snap + 2 + i, 2, fml)
    autosize(ws)
    return {
        "exp_first": exp_first,
        "exp_last": exp_last,
        "recon_first": recon_first,
        "recon_last": recon_last,
        "feasibility_cell": f"'17_Quantity Calc'!B{snap+2}",
        "demand_cov_cell": f"'17_Quantity Calc'!B{cov+2}",
        "comp_overflow_cell": f"'17_Quantity Calc'!B{cov+3}",
        "dup_opkey_cell": f"'17_Quantity Calc'!B{cov+4}",
        "recon_invalid_cell": f"'17_Quantity Calc'!B{cov+5}",
        "snap_row": snap,
    }


def add_revenue_calc(wb, qty, readiness_cell):
    ws = wb.create_sheet("18_Revenue Calc")
    title(ws, "18_Revenue Calc — CALC (helper-key prices; draft vs validated; tax basis)")
    ws["A2"] = (
        f"Capacity {SALES_CAP}. Price = override if numeric else Channel Price LookupKey "
        "(SKU|Channel|Scenario) with Applicable=1 and FromYM≤ForecastMonth≤ToYM. "
        "Net unit price respects Tax Exclusive / Inclusive basis (TAX-DEMO-0 → rate 0)."
    )
    ws["A2"].font = FONT_SECTION
    headers = [
        "Sales Plan ID",
        "Forecast Month",
        "Channel ID",
        "SKU ID",
        "Scenario ID",
        "Active Status",
        "Approved Qty",
        "Price Lookup Key",
        "Applicable Price Count",
        "Default Price",
        "Price Basis",
        "Tax Rate",
        "Entered Unit Price",
        "Net Unit Price",
        "Line Revenue",
        "Validation",
        "Output Tax",
        "Gross Invoice",
    ]
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))

    CP_KEY = "'04_Products'!$L$70:$L$100"
    CP_APP = "'04_Products'!$M$70:$M$100"
    CP_PRICE = "'04_Products'!$D$70:$D$100"
    CP_FROM = "'04_Products'!$N$70:$N$100"
    CP_TO = "'04_Products'!$O$70:$O$100"
    CP_BASIS = "'04_Products'!$P$70:$P$100"
    CP_TAX = "'04_Products'!$Q$70:$Q$100"

    for i in range(SALES_CAP):
        r = 4 + i
        sp = 4 + i
        link(ws, r, 1, f"='09_Sales Plan'!A{sp}")
        link(ws, r, 2, f"='09_Sales Plan'!B{sp}")
        link(ws, r, 3, f"='09_Sales Plan'!E{sp}")
        link(ws, r, 4, f"='09_Sales Plan'!G{sp}")
        link(ws, r, 5, f"='09_Sales Plan'!L{sp}")
        link(ws, r, 6, f"='09_Sales Plan'!M{sp}")
        link(ws, r, 7, f"='09_Sales Plan'!I{sp}")
        calc(
            ws,
            r,
            9,
            f'=IF(OR(A{r}="",LOWER(F{r})<>"active"),"",'
            f'SUMPRODUCT(({CP_KEY}=H{r})*({CP_APP}=1)*({CP_FROM}<=B{r})*({CP_TO}>=B{r})))',
        )
        calc(
            ws,
            r,
            10,
            f'=IF(OR(A{r}="",LOWER(F{r})<>"active"),"",'
            f'IF(I{r}<>1,"",'
            f'IF(SUMPRODUCT(({CP_KEY}=H{r})*({CP_APP}=1)*({CP_FROM}<=B{r})*({CP_TO}>=B{r})*({CP_PRICE}))=0,"",'
            f'SUMPRODUCT(({CP_KEY}=H{r})*({CP_APP}=1)*({CP_FROM}<=B{r})*({CP_TO}>=B{r})*({CP_PRICE})))))',
        )
        # Price Basis: Sales Plan override if nonblank, else channel price basis
        calc(
            ws,
            r,
            11,
            f'=IF(OR(A{r}="",I{r}<>1),"",'
            f'IF(\'09_Sales Plan\'!K{sp}&""<>"",\'09_Sales Plan\'!K{sp},'
            f'XLOOKUP(H{r},{CP_KEY},{CP_BASIS},"")))',
        )
        # Tax Treatment ID: Sales Plan override else channel price F; rate from Tax Treatments
        # Explicit zero rate is valid; missing/inactive/ambiguous/negative → blank rate → INVALID
        calc(
            ws,
            r,
            19,
            f'=IF(A{r}="","",'
            f'IF(\'09_Sales Plan\'!P{sp}&""<>"",\'09_Sales Plan\'!P{sp},'
            f'XLOOKUP(H{r},\'04_Products\'!$L$70:$L$100,\'04_Products\'!$F$70:$F$100,"")))',
        )
        calc(
            ws,
            r,
            12,
            f'=IF(OR(A{r}="",I{r}<>1),"",'
            f'IF(OR(S{r}="",'
            f'COUNTIFS(\'07_Trading Terms\'!$A$22:$A$31,S{r},'
            f'\'07_Trading Terms\'!$D$22:$D$31,"Active")<>1),"",'
            f'IF(N(XLOOKUP(S{r},\'07_Trading Terms\'!$A$22:$A$31,'
            f'\'07_Trading Terms\'!$C$22:$C$31,""))<0,"",'
            f'XLOOKUP(S{r},\'07_Trading Terms\'!$A$22:$A$31,'
            f'\'07_Trading Terms\'!$C$22:$C$31,""))))',
        )
        calc(
            ws,
            r,
            13,
            f'=IF(A{r}="","",IF(ISNUMBER(\'09_Sales Plan\'!J{sp}),\'09_Sales Plan\'!J{sp},J{r}))',
        )
        # Net unit price: Tax Inclusive → Entered/(1+rate); Tax Exclusive → Entered
        calc(
            ws,
            r,
            14,
            f'=IF(OR(A{r}="",NOT(ISNUMBER(M{r}))),"",'
            f'IF(AND(ISNUMBER(L{r}),L{r}>=0,LOWER(K{r})="tax inclusive"),'
            f'IF(L{r}=0,M{r},M{r}/(1+L{r})),M{r}))',
        )
        calc(
            ws,
            r,
            15,
            f'=IF(OR(A{r}="",LOWER(F{r})<>"active",NOT(ISNUMBER(G{r})),NOT(ISNUMBER(N{r}))),"",'
            f'IF(OR(E{r}=\'01_Assumptions\'!D5,'
            f'AND(E{r}="Base",COUNTIFS(\'09_Sales Plan\'!$L$4:$L${3+SALES_CAP},'
            f'\'01_Assumptions\'!D5,\'09_Sales Plan\'!$M$4:$M${3+SALES_CAP},"Active")=0)),'
            f'G{r}*N{r},""))',
        )
        calc(
            ws,
            r,
            16,
            f'=IF(OR(A{r}="",A{r}=0),"",IF(LOWER(F{r})<>"active","N/A",'
            f'IF(AND(E{r}<>\'01_Assumptions\'!D5,'
            f'NOT(AND(E{r}="Base",COUNTIFS(\'09_Sales Plan\'!$L$4:$L${3+SALES_CAP},'
            f'\'01_Assumptions\'!D5,\'09_Sales Plan\'!$M$4:$M${3+SALES_CAP},"Active")=0))),"N/A",'
            f'IF(OR(\'01_Assumptions\'!D5="",'
            f'AND(\'01_Assumptions\'!D5<>"Base",\'01_Assumptions\'!D5<>"Upside",'
            f'\'01_Assumptions\'!D5<>"Downside")),"INVALID",'
            f'IF(OR(I{r}<>1,NOT(ISNUMBER(O{r})),O{r}<0,'
            f'S{r}="",NOT(ISNUMBER(L{r})),L{r}<0,'
            f'COUNTIFS(\'07_Trading Terms\'!$A$22:$A$31,S{r},'
            f'\'07_Trading Terms\'!$D$22:$D$31,"Active")<>1),'
            f'"INVALID","OK")))))',
        )
        # header helper note for Tax Treatment ID used (col S)
        if i == 0:
            ws.cell(row=3, column=19, value="Tax Treatment ID Used")
            ws.cell(row=3, column=19).font = FONT_HEADER
            ws.cell(row=3, column=19).fill = FILL_HEADER
            ws.cell(row=3, column=20, value="Comparison Line Revenue")
            ws.cell(row=3, column=20).font = FONT_HEADER
            ws.cell(row=3, column=20).fill = FILL_HEADER
            ws.cell(row=3, column=21, value="Comparison Validation")
            ws.cell(row=3, column=21).font = FONT_HEADER
            ws.cell(row=3, column=21).fill = FILL_HEADER
        # Output tax + Gross invoice (exclusive: net×rate; inclusive: entered×qty − net)
        calc(
            ws,
            r,
            17,
            f'=IF(OR(A{r}="",NOT(ISNUMBER(O{r}))),"",'
            f'IF(AND(ISNUMBER(L{r}),L{r}>0,LOWER(K{r})="tax inclusive"),'
            f'G{r}*M{r}-O{r},O{r}*N(L{r})))',
        )
        calc(
            ws,
            r,
            18,
            f'=IF(OR(A{r}="",NOT(ISNUMBER(O{r}))),"",N(O{r})+N(Q{r}))',
        )
        # Comparison Line Revenue — always-on for Active sales rows (independent of 01!D5)
        calc(
            ws,
            r,
            20,
            f'=IF(OR(A{r}="",LOWER(F{r})<>"active",NOT(ISNUMBER(G{r})),NOT(ISNUMBER(N{r}))),"",G{r}*N{r})',
        )
        calc(
            ws,
            r,
            21,
            f'=IF(OR(A{r}="",A{r}=0),"",IF(LOWER(F{r})<>"active","N/A",'
            f'IF(OR(I{r}<>1,NOT(ISNUMBER(T{r})),T{r}<0,'
            f'S{r}="",NOT(ISNUMBER(L{r})),L{r}<0,'
            f'COUNTIFS(\'07_Trading Terms\'!$A$22:$A$31,S{r},'
            f'\'07_Trading Terms\'!$D$22:$D$31,"Active")<>1),'
            f'"INVALID","OK")))',
        )

    rev_first, rev_last = 4, 3 + SALES_CAP
    snap = rev_last + 3
    ws.cell(row=snap, column=1, value="Revenue Totals").font = FONT_SECTION
    meta(ws, snap + 1, 1, "Draft Revenue (Active OK lines)")
    calc(ws, snap + 1, 2, f'=SUMIFS(O{rev_first}:O{rev_last},P{rev_first}:P{rev_last},"OK")')
    meta(ws, snap + 2, 1, "Validated Forecast Revenue (full readiness OK)")
    # Patched by finalize_readiness to use comprehensive readiness
    calc(
        ws,
        snap + 2,
        2,
        f'=IF({readiness_cell}="OK",B{snap+1},"")',
    )
    meta(ws, snap + 3, 1, "CAD — Fixture A M1 expected draft/validated 374 when ready")
    meta(ws, snap + 4, 1, "Plan Ready")
    calc(
        ws,
        snap + 4,
        2,
        f'=IF({readiness_cell}="OK","READY","NOT READY")',
    )
    meta(ws, snap + 5, 1, "Any INVALID active sales lines")
    calc(
        ws,
        snap + 5,
        2,
        f'=IF(COUNTIF(P{rev_first}:P{rev_last},"INVALID")>0,"FAIL","PASS")',
    )
    # Month-filtered draft revenue helpers for monthly schedule
    meta(ws, snap + 7, 1, "Draft Revenue by Month")
    for i, month in enumerate(MONTHS):
        meta(ws, snap + 8 + i, 1, month)
        calc(
            ws,
            snap + 8 + i,
            2,
            f'=SUMIFS(O{rev_first}:O{rev_last},P{rev_first}:P{rev_last},"OK",B{rev_first}:B{rev_last},A{snap+8+i})',
        )
    month_draft_first = snap + 8
    autosize(ws)
    return {
        "rev_first": rev_first,
        "rev_last": rev_last,
        "gross_col": "R",
        "draft_cell": f"'18_Revenue Calc'!B{snap+1}",
        "validated_cell": f"'18_Revenue Calc'!B{snap+2}",
        "ready_cell": f"'18_Revenue Calc'!B{snap+4}",
        "sales_invalid_cell": f"'18_Revenue Calc'!B{snap+5}",
        "month_draft_first": month_draft_first,
        "snap_row": snap,
        "validated_row": snap + 2,
        "ready_row": snap + 4,
    }

def extend_dl_forecast(wb, qty):
    """Planned payroll once per shift; allocate to OpKeys (never omit)."""
    ws = wb["20_DL Calc"]
    rf, rl = qty["recon_first"], qty["recon_last"]
    for i in range(30):
        r = 5 + i
        labour_row = 27 + i
        calc(
            ws,
            r,
            4,
            f'=IF(OR(A{r}="",A{r}=0),"",'
            f'IF(\'05_Labour\'!D{labour_row}="","",\'05_Labour\'!D{labour_row}))',
        )
    start = ws.max_row + 3
    ws.cell(
        row=start,
        column=1,
        value=f"Table F — Planned Payroll (Stage 2; shift-based; capacity {SHIFT_CAP})",
    ).font = FONT_SECTION
    headers = [
        "Shift Plan ID",
        "Forecast Month",
        "Labour Role ID",
        "Physical Product ID",
        "Production Session ID",
        "Classification",
        "Shift Active",
        "Employees",
        "Paid Hours",
        "Repetitions",
        "Paid Person-Hours",
        "ApplicableWageCount",
        "Hourly Wage",
        "Burden Override",
        "Effective Burden",
        "Loaded Hourly",
        "Loaded Payroll",
        "Alloc Driver Gross",
        "Allocated Payroll",
        "Unallocated Payroll",
        "Validation",
        "SessionOnly Flag",
    ]
    for c, h in enumerate(headers, 1):
        ws.cell(row=start + 1, column=c, value=h)
    style_header(ws, start + 1, len(headers))

    # Wage table on 20_DL Calc rows 5-34 mirrors Stage1; add FromYM filter via 05_Labour J/K
    WA_ROLE = "'05_Labour'!$B$27:$B$56"
    WA_WAGE = "'05_Labour'!$C$27:$C$56"
    WA_BUR = "'05_Labour'!$D$27:$D$56"
    WA_ACT = "'05_Labour'!$H$27:$H$56"
    WA_FROM = "'05_Labour'!$J$27:$J$56"
    WA_TO = "'05_Labour'!$K$27:$K$56"
    DEF_BUR = "'01_Assumptions'!$D$8"

    for i in range(SHIFT_CAP):
        r = start + 2 + i
        sh = 4 + i
        link(ws, r, 1, f"='11_Shift Plan'!A{sh}")
        link(ws, r, 2, f"='11_Shift Plan'!B{sh}")
        link(ws, r, 3, f"='11_Shift Plan'!D{sh}")
        # Coerce blank/0 product to blank so session-only path is detectable
        calc(
            ws,
            r,
            4,
            f'=IF(OR(\'11_Shift Plan\'!H{sh}="",\'11_Shift Plan\'!H{sh}=0),"",\'11_Shift Plan\'!H{sh})',
        )
        link(ws, r, 5, f"='11_Shift Plan'!I{sh}")
        link(ws, r, 6, f"='11_Shift Plan'!L{sh}")
        # Effective Active: plan Active AND scenario applicable (match Active Scenario or Base inherit)
        calc(
            ws,
            r,
            7,
            f'=IF(A{r}="","",'
            f'IF(OR(LOWER(\'11_Shift Plan\'!M{sh})<>"active",'
            f'AND(\'11_Shift Plan\'!O{sh}<>\'01_Assumptions\'!D5,'
            f'NOT(AND(\'11_Shift Plan\'!O{sh}="Base",'
            f'COUNTIFS(\'11_Shift Plan\'!$O$4:$O${3+SHIFT_CAP},\'01_Assumptions\'!D5,'
            f'\'11_Shift Plan\'!$M$4:$M${3+SHIFT_CAP},"Active")=0)))),'
            f'"N/A",\'11_Shift Plan\'!M{sh}))',
        )
        link(ws, r, 8, f"='11_Shift Plan'!E{sh}")
        link(ws, r, 9, f"='11_Shift Plan'!F{sh}")
        link(ws, r, 10, f"='11_Shift Plan'!G{sh}")
        calc(
            ws,
            r,
            11,
            f'=IF(OR(A{r}="",LOWER(G{r})<>"active",NOT(ISNUMBER(H{r})),NOT(ISNUMBER(I{r})),NOT(ISNUMBER(J{r})),'
            f'H{r}<0,I{r}<0,J{r}<0),"",H{r}*I{r}*J{r})',
        )
        # Applicable wage count for role with FromYM<=month<=ToYM and Active
        calc(
            ws,
            r,
            12,
            f'=IF(OR(A{r}="",LOWER(G{r})<>"active"),"",'
            f'SUMPRODUCT(({WA_ROLE}=C{r})*({WA_ACT}="Active")*({WA_FROM}<=B{r})*({WA_TO}>=B{r})))',
        )
        calc(
            ws,
            r,
            13,
            f'=IF(OR(A{r}="",L{r}<>1),"",'
            f'IF(ISNUMBER(\'11_Shift Plan\'!J{sh}),\'11_Shift Plan\'!J{sh},'
            f'SUMPRODUCT(({WA_ROLE}=C{r})*({WA_ACT}="Active")*({WA_FROM}<=B{r})*({WA_TO}>=B{r})*({WA_WAGE}))))',
        )
        calc(
            ws,
            r,
            14,
            f'=IF(OR(A{r}="",L{r}<>1),"",'
            f'IF(ISNUMBER(\'11_Shift Plan\'!K{sh}),\'11_Shift Plan\'!K{sh},""))',
        )
        calc(
            ws,
            r,
            15,
            f'=IF(OR(A{r}="",L{r}<>1),"",'
            f'IF(ISNUMBER(\'11_Shift Plan\'!K{sh}),\'11_Shift Plan\'!K{sh},'
            f'IF(ISNUMBER(SUMIFS({WA_BUR},{WA_ROLE},C{r},{WA_ACT},"Active")),'
            f'IF(SUMPRODUCT(({WA_ROLE}=C{r})*({WA_ACT}="Active")*({WA_FROM}<=B{r})*({WA_TO}>=B{r})*ISNUMBER({WA_BUR}))=1,'
            f'SUMPRODUCT(({WA_ROLE}=C{r})*({WA_ACT}="Active")*({WA_FROM}<=B{r})*({WA_TO}>=B{r})*({WA_BUR})),{DEF_BUR}),'
            f'{DEF_BUR})))',
        )
        calc(ws, r, 16, f'=IF(OR(NOT(ISNUMBER(M{r})),NOT(ISNUMBER(O{r}))),"",M{r}*(1+O{r}))')
        calc(ws, r, 17, f'=IF(OR(NOT(ISNUMBER(K{r})),NOT(ISNUMBER(P{r}))),"",K{r}*P{r})')
        # Alloc driver: product×month gross when product set; else session PP gross when session set
        # (never month-wide gross for session-only — that mixed unrelated sessions)
        # Treat blank OR 0 product as session-only eligible (formulas may coerce blank→0)
        PP_SES = f"'10_Production Plan'!$I$4:$I${3+PROD_CAP}"
        PP_GROSS_F = f"'10_Production Plan'!$F$4:$F${3+PROD_CAP}"
        PP_MONTH_F = f"'10_Production Plan'!$B$4:$B${3+PROD_CAP}"
        PP_ACT_F = f"'10_Production Plan'!$H$4:$H${3+PROD_CAP}"
        PP_PRD_F = f"'10_Production Plan'!$E$4:$E${3+PROD_CAP}"
        calc(
            ws,
            r,
            18,
            f'=IF(OR(A{r}="",LOWER(G{r})<>"active"),"",'
            f'IF(AND(D{r}<>"",D{r}<>0),'
            f'IF(E{r}<>"",'
            f'SUMIFS({PP_GROSS_F},{PP_PRD_F},D{r},{PP_MONTH_F},B{r},{PP_SES},E{r},{PP_ACT_F},"Active"),'
            f'SUMIFS(\'17_Quantity Calc\'!$I${rf}:$I${rl},\'17_Quantity Calc\'!$E${rf}:$E${rl},D{r},'
            f'\'17_Quantity Calc\'!$C${rf}:$C${rl},B{r})),'
            f'IF(E{r}="","",'
            f'SUMIFS({PP_GROSS_F},{PP_SES},E{r},{PP_MONTH_F},B{r},{PP_ACT_F},"Active"))))',
        )
        # Allocated when mfg class + driver>0; Selling/Admin → 0 (routed to OPEX)
        calc(
            ws,
            r,
            19,
            f'=IF(OR(A{r}="",LOWER(G{r})<>"active",NOT(ISNUMBER(Q{r}))),"",'
            f'IF(OR(F{r}="Selling",F{r}="Administrative"),0,'
            f'IF(AND(ISNUMBER(R{r}),R{r}>0),Q{r},0)))',
        )
        # Unallocated mfg only; Selling/Admin excluded from COGS path
        calc(
            ws,
            r,
            20,
            f'=IF(OR(A{r}="",LOWER(G{r})<>"active",NOT(ISNUMBER(Q{r}))),"",'
            f'IF(OR(F{r}="Selling",F{r}="Administrative"),0,'
            f'IF(AND(ISNUMBER(R{r}),R{r}>0),0,Q{r})))',
        )
        # Selling/Admin OK without session driver; mfg keeps prior INVALID rules
        calc(
            ws,
            r,
            21,
            f'=IF(OR(A{r}="",A{r}=0),"",IF(LOWER(G{r})<>"active","N/A",'
            f'IF(OR(F{r}="Selling",F{r}="Administrative"),'
            f'IF(ISNUMBER(Q{r}),"OK","INVALID"),'
            f'IF(OR(L{r}<>1,NOT(ISNUMBER(Q{r}))),"INVALID",'
            f'IF(AND(OR(D{r}="",D{r}=0),E{r}<>"",OR(NOT(ISNUMBER(R{r})),R{r}<=0)),"INVALID","OK")))))',
        )
        # Helper: session-only mfg (exclude Selling/Admin from G0 session path)
        calc(
            ws,
            r,
            22,
            f'=IF(OR(A{r}="",LOWER(G{r})<>"active",OR(F{r}="Selling",F{r}="Administrative")),0,'
            f'IF(AND(OR(D{r}="",D{r}=0),E{r}<>""),1,0))',
        )
        # Mfg class helper for G0 SUMIFS
        calc(
            ws,
            r,
            24,
            f'=IF(OR(A{r}="",LOWER(G{r})<>"active"),0,'
            f'IF(OR(F{r}="Direct Production",F{r}="Indirect Manufacturing",F{r}="Indirect Mfg"),1,0))',
        )
        # Session participant gross helper
        calc(
            ws,
            r,
            23,
            f'=IF(OR(A{r}="",LOWER(G{r})<>"active",E{r}=""),"",'
            f'SUMIFS({PP_GROSS_F},{PP_SES},E{r},{PP_MONTH_F},B{r},{PP_ACT_F},"Active"))',
        )

    pay_first = start + 2
    pay_last = start + 1 + SHIFT_CAP
    # Header for session gross helper + mfg class
    ws.cell(row=start + 1, column=23, value="Session Participant Gross")
    ws.cell(row=start + 1, column=23).font = FONT_HEADER
    ws.cell(row=start + 1, column=23).fill = FILL_HEADER
    ws.cell(row=start + 1, column=24, value="Mfg Class Flag")
    ws.cell(row=start + 1, column=24).font = FONT_HEADER
    ws.cell(row=start + 1, column=24).fill = FILL_HEADER

    # Table G0 — Shift/Session × OpKey grain via Production Plan rows (multi-session safe)
    # Product-specific shifts use eligible product-session gross as denominator (not total session).
    # Session-only shifts share by each product's session gross / total session gross.
    s0 = pay_last + 3
    ws.cell(
        row=s0,
        column=1,
        value=(
            f"Table G0 — Session×OpKey participation (PP grain; capacity {PROD_CAP}; "
            "multi-session OpKeys SUMIFS here)"
        ),
    ).font = FONT_SECTION
    PP_SES = f"'10_Production Plan'!$I$4:$I${3+PROD_CAP}"
    PP_GROSS_G = f"'10_Production Plan'!$F$4:$F${3+PROD_CAP}"
    PP_MONTH_G = f"'10_Production Plan'!$B$4:$B${3+PROD_CAP}"
    PP_ACT_G = f"'10_Production Plan'!$H$4:$H${3+PROD_CAP}"
    PP_PRD_G = f"'10_Production Plan'!$E$4:$E${3+PROD_CAP}"
    PP_POOL_G = f"'10_Production Plan'!$C$4:$C${3+PROD_CAP}"
    OK_ID = f"'15_Operational Keys'!$A$4:$A${3+OP_CAP}"
    OK_COMP = f"'15_Operational Keys'!$F$4:$F${3+OP_CAP}"
    OK_SCEN = f"'15_Operational Keys'!$B$4:$B${3+OP_CAP}"
    for c, h in enumerate(
        [
            "Production Plan ID",
            "Forecast Month",
            "Supply Pool ID",
            "Physical Product ID",
            "Production Session ID",
            "PP Gross",
            "PP Active",
            "Operational Key ID",
            "Session Participant Gross",
            "Product-Session Gross",
            "DL from Product Shifts (sessioned)",
            "DL from Session Shifts",
            "Allocated Sessioned DL",
            "Validation",
        ],
        1,
    ):
        ws.cell(row=s0 + 1, column=c, value=h)
    style_header(ws, s0 + 1, 14)
    for i in range(PROD_CAP):
        r = s0 + 2 + i
        pp = 4 + i
        link(ws, r, 1, f"='10_Production Plan'!A{pp}")
        link(ws, r, 2, f"=IF(A{r}=\"\",\"\",'10_Production Plan'!B{pp})")
        link(ws, r, 3, f"=IF(A{r}=\"\",\"\",'10_Production Plan'!C{pp})")
        link(ws, r, 4, f"=IF(A{r}=\"\",\"\",'10_Production Plan'!E{pp})")
        link(ws, r, 5, f"=IF(A{r}=\"\",\"\",'10_Production Plan'!I{pp})")
        link(ws, r, 6, f"=IF(A{r}=\"\",\"\",'10_Production Plan'!F{pp})")
        link(ws, r, 7, f"=IF(A{r}=\"\",\"\",'10_Production Plan'!H{pp})")
        # OpKey via Scenario|Month|Pool|Product (Base default for fixture)
        calc(
            ws,
            r,
            8,
            f'=IF(OR(A{r}="",LOWER(G{r})<>"active"),"",'
            f'IFERROR(XLOOKUP("Base|"&B{r}&"|"&C{r}&"|"&D{r},{OK_COMP},{OK_ID},""),""))',
        )
        calc(
            ws,
            r,
            9,
            f'=IF(OR(A{r}="",E{r}="",LOWER(G{r})<>"active"),"",'
            f'SUMIFS({PP_GROSS_G},{PP_SES},E{r},{PP_MONTH_G},B{r},{PP_ACT_G},"Active"))',
        )
        calc(
            ws,
            r,
            10,
            f'=IF(OR(A{r}="",E{r}="",LOWER(G{r})<>"active"),"",'
            f'SUMIFS({PP_GROSS_G},{PP_SES},E{r},{PP_MONTH_G},B{r},{PP_PRD_G},D{r},{PP_ACT_G},"Active"))',
        )
        # Product-specific (SessionOnly=0) with matching session: denom = product-session gross
        calc(
            ws,
            r,
            11,
            f'=IF(OR(A{r}="",H{r}="",E{r}="",LOWER(G{r})<>"active",NOT(ISNUMBER(F{r})),F{r}=0,'
            f'NOT(ISNUMBER(J{r})),J{r}=0),0,'
            f'SUMIFS($Q${pay_first}:$Q${pay_last},$D${pay_first}:$D${pay_last},D{r},'
            f'$B${pay_first}:$B${pay_last},B{r},$E${pay_first}:$E${pay_last},E{r},'
            f'$V${pay_first}:$V${pay_last},0,$X${pay_first}:$X${pay_last},1,'
            f'$U${pay_first}:$U${pay_last},"OK")*F{r}/J{r})',
        )
        # Session-only: share by PP gross / session total (mfg class only)
        calc(
            ws,
            r,
            12,
            f'=IF(OR(A{r}="",H{r}="",E{r}="",LOWER(G{r})<>"active",NOT(ISNUMBER(F{r})),F{r}=0,'
            f'NOT(ISNUMBER(I{r})),I{r}=0),0,'
            f'SUMIFS($Q${pay_first}:$Q${pay_last},$V${pay_first}:$V${pay_last},1,'
            f'$E${pay_first}:$E${pay_last},E{r},$B${pay_first}:$B${pay_last},B{r},'
            f'$X${pay_first}:$X${pay_last},1,'
            f'$U${pay_first}:$U${pay_last},"OK")*F{r}/I{r})',
        )
        calc(
            ws,
            r,
            14,
            f'=IF(OR(A{r}="",LOWER(G{r})<>"active"),"",'
            f'IF(OR(H{r}="",NOT(ISNUMBER(M{r}))),"INVALID","OK"))',
        )
    g0_first = s0 + 2
    g0_last = s0 + 1 + PROD_CAP

    # Table G — OpKey rollup (SUMIFS all sessions) + unsessioned product shifts
    s2 = g0_last + 3
    ws.cell(
        row=s2,
        column=1,
        value="Table G — Forecast DL by Operational Key (SUMIFS all sessions; unsessioned product add-on)",
    ).font = FONT_SECTION
    for c, h in enumerate(
        [
            "Operational Key ID",
            "Forecast Month",
            "Supply Pool ID",
            "Physical Product ID",
            "OpKey Gross",
            "Product-Month Gross",
            "DL from G0 Sessioned",
            "DL from Unsessioned Product Shifts",
            "Spare",
            "DL from Product Shifts",
            "DL from Session Shifts",
            "Allocated Forecast DL",
            "Validation",
        ],
        1,
    ):
        ws.cell(row=s2 + 1, column=c, value=h)
    style_header(ws, s2 + 1, 13)
    for i in range(OP_CAP):
        r = s2 + 2 + i
        ok = 4 + i
        link(ws, r, 1, f"='15_Operational Keys'!A{ok}")
        link(ws, r, 2, f"=IF(A{r}=\"\",\"\",'15_Operational Keys'!C{ok})")
        link(ws, r, 3, f"=IF(A{r}=\"\",\"\",'15_Operational Keys'!D{ok})")
        link(ws, r, 4, f"=IF(A{r}=\"\",\"\",'15_Operational Keys'!E{ok})")
        calc(
            ws,
            r,
            5,
            f'=IF(A{r}="","",XLOOKUP(A{r},\'17_Quantity Calc\'!$A${rf}:$A${rl},'
            f'\'17_Quantity Calc\'!$I${rf}:$I${rl},0))',
        )
        calc(
            ws,
            r,
            6,
            f'=IF(A{r}="","",SUMIFS(\'17_Quantity Calc\'!$I${rf}:$I${rl},'
            f'\'17_Quantity Calc\'!$E${rf}:$E${rl},D{r},\'17_Quantity Calc\'!$C${rf}:$C${rl},B{r}))',
        )
        calc(
            ws,
            r,
            7,
            f'=IF(A{r}="","",SUMIFS($M${g0_first}:$M${g0_last},$H${g0_first}:$H${g0_last},A{r},'
            f'$N${g0_first}:$N${g0_last},"OK"))',
        )
        calc(
            ws,
            r,
            8,
            f'=IF(OR(A{r}="",NOT(ISNUMBER(F{r})),F{r}=0,NOT(ISNUMBER(E{r}))),0,'
            f'SUMIFS($Q${pay_first}:$Q${pay_last},$D${pay_first}:$D${pay_last},D{r},'
            f'$B${pay_first}:$B${pay_last},B{r},$E${pay_first}:$E${pay_last},"",'
            f'$V${pay_first}:$V${pay_last},0,$X${pay_first}:$X${pay_last},1,'
            f'$U${pay_first}:$U${pay_last},"OK")*E{r}/F{r})',
        )
        meta(ws, r, 9, "")
        # Col J(10)=product DL, K(11)=session DL, L(12)=allocated — smoke + UPC contract
        calc(
            ws,
            r,
            10,
            f'=IF(A{r}="","",N(H{r})+SUMIFS($K${g0_first}:$K${g0_last},$H${g0_first}:$H${g0_last},A{r},'
            f'$N${g0_first}:$N${g0_last},"OK"))',
        )
        calc(
            ws,
            r,
            11,
            f'=IF(A{r}="","",SUMIFS($L${g0_first}:$L${g0_last},$H${g0_first}:$H${g0_last},A{r},'
            f'$N${g0_first}:$N${g0_last},"OK"))',
        )
    fdl_first = s2 + 2
    fdl_last = s2 + 1 + OP_CAP

    tot = fdl_last + 2
    meta(ws, tot, 1, "Total Active Planned Payroll (allocated + unallocated + Selling/Admin)")
    calc(
        ws,
        tot,
        2,
        f'=SUMIFS(S{pay_first}:S{pay_last},U{pay_first}:U{pay_last},"OK")+'
        f'SUMIFS(T{pay_first}:T{pay_last},U{pay_first}:U{pay_last},"OK")+'
        f'SUMIFS(T{pay_first}:T{pay_last},U{pay_first}:U{pay_last},"INVALID")+'
        f'SUMIFS(Q{pay_first}:Q{pay_last},F{pay_first}:F{pay_last},"Selling",U{pay_first}:U{pay_last},"OK")+'
        f'SUMIFS(Q{pay_first}:Q{pay_last},F{pay_first}:F{pay_last},"Administrative",U{pay_first}:U{pay_last},"OK")',
    )
    # Mfg identity: alloc+unalloc = mfg loaded (X=1). Selling/Admin excluded from both sides.
    meta(ws, tot + 1, 1, "Payroll identity check (mfg alloc+unalloc = mfg loaded)")
    calc(
        ws,
        tot + 1,
        2,
        f'=IF(ABS((SUMIFS(S{pay_first}:S{pay_last},U{pay_first}:U{pay_last},"OK")+'
        f'SUMIFS(T{pay_first}:T{pay_last},U{pay_first}:U{pay_last},"OK")+'
        f'SUMIFS(S{pay_first}:S{pay_last},U{pay_first}:U{pay_last},"INVALID")+'
        f'SUMIFS(T{pay_first}:T{pay_last},U{pay_first}:U{pay_last},"INVALID"))-'
        f'(SUMIFS(Q{pay_first}:Q{pay_last},X{pay_first}:X{pay_last},1,U{pay_first}:U{pay_last},"OK")+'
        f'SUMIFS(Q{pay_first}:Q{pay_last},X{pay_first}:X{pay_last},1,U{pay_first}:U{pay_last},"INVALID")))'
        f'<=0.01,"PASS","FAIL")',
    )
    meta(ws, tot + 2, 1, "Any INVALID / incomplete payroll allocation")
    calc(
        ws,
        tot + 2,
        2,
        f'=IF(COUNTIF(U{pay_first}:U{pay_last},"INVALID")>0,"FAIL","PASS")',
    )
    meta(ws, tot + 3, 1, "Unallocated payroll total (OK+INVALID)")
    calc(
        ws,
        tot + 3,
        2,
        f'=SUMIFS(T{pay_first}:T{pay_last},U{pay_first}:U{pay_last},"OK")+'
        f'SUMIFS(T{pay_first}:T{pay_last},U{pay_first}:U{pay_last},"INVALID")',
    )
    meta(ws, tot + 4, 1, "Manufacturing payroll incurred (excludes Selling/Admin)")
    calc(
        ws,
        tot + 4,
        2,
        f'=SUMIFS(Q{pay_first}:Q{pay_last},X{pay_first}:X{pay_last},1,U{pay_first}:U{pay_last},"OK")+'
        f'SUMIFS(Q{pay_first}:Q{pay_last},X{pay_first}:X{pay_last},1,U{pay_first}:U{pay_last},"INVALID")',
    )
    meta(ws, tot + 5, 1, "Selling/Admin payroll (to OPEX)")
    calc(
        ws,
        tot + 5,
        2,
        f'=SUMIFS(Q{pay_first}:Q{pay_last},F{pay_first}:F{pay_last},"Selling",U{pay_first}:U{pay_last},"OK")+'
        f'SUMIFS(Q{pay_first}:Q{pay_last},F{pay_first}:F{pay_last},"Administrative",U{pay_first}:U{pay_last},"OK")',
    )
    # Per-month selling/admin for OPEX Calc
    sa0 = tot + 7
    ws.cell(row=sa0, column=1, value="Selling/Admin Payroll by Month").font = FONT_SECTION
    for i, month in enumerate(MONTHS):
        inp(ws, sa0 + 1 + i, 1, month)
        calc(
            ws,
            sa0 + 1 + i,
            2,
            f'=SUMIFS(Q{pay_first}:Q{pay_last},B{pay_first}:B{pay_last},A{sa0+1+i},'
            f'F{pay_first}:F{pay_last},"Selling",U{pay_first}:U{pay_last},"OK")+'
            f'SUMIFS(Q{pay_first}:Q{pay_last},B{pay_first}:B{pay_last},A{sa0+1+i},'
            f'F{pay_first}:F{pay_last},"Administrative",U{pay_first}:U{pay_last},"OK")',
        )
    return {
        "pay_first": pay_first,
        "pay_last": pay_last,
        "fdl_first": fdl_first,
        "fdl_last": fdl_last,
        "g0_first": g0_first,
        "g0_last": g0_last,
        "payroll_total": f"'20_DL Calc'!B{tot+4}",  # mfg-only for source recon
        "payroll_all_cell": f"'20_DL Calc'!B{tot}",
        "payroll_id_cell": f"'20_DL Calc'!B{tot+1}",
        "payroll_invalid_cell": f"'20_DL Calc'!B{tot+2}",
        "unalloc_payroll_cell": f"'20_DL Calc'!B{tot+3}",
        "sell_admin_total": f"'20_DL Calc'!B{tot+5}",
        "sell_admin_by_month": {
            m: f"'20_DL Calc'!B{sa0+1+i}" for i, m in enumerate(MONTHS)
        },
    }


def extend_oh_forecast(wb, qty):
    """OH by Scenario × Month × Cost Pool — monthly fixed OH once (not per supply pool)."""
    ws = wb["21_OH Calc"]
    start = ws.max_row + 3
    rf, rl = qty["recon_first"], qty["recon_last"]

    ws.cell(
        row=start,
        column=1,
        value="Table C — Forecast OH by Scenario × Month × Cost Pool (mfg dep = 0)",
    ).font = FONT_SECTION
    headers = [
        "Cost Pool ID",
        "Forecast Month",
        "Scenario ID",
        "Pool Active",
        "VOH Rate",
        "FOH Amount",
        "Normal Capacity",
        "Gross Driver",
        "VOH Incurred",
        "FOH Rate",
        "FOH Allocated",
        "FOH Unallocated",
        "Mfg Depreciation",
        "Validation",
    ]
    for c, h in enumerate(headers, 1):
        ws.cell(row=start + 1, column=c, value=h)
    style_header(ws, start + 1, len(headers))

    OC_CLASS = "'06_Operating Costs'!$D$4:$D$33"
    OC_RATE = "'06_Operating Costs'!$H$4:$H$33"
    OC_POOL = "'06_Operating Costs'!$I$4:$I$33"
    OC_CAP = "'06_Operating Costs'!$J$4:$J$33"
    OC_ACT = "'06_Operating Costs'!$K$4:$K$33"
    PCM_PRD = "'06_Operating Costs'!$B$38:$B$67"
    PCM_POOL = "'06_Operating Costs'!$C$38:$C$67"
    PCM_ACT = "'06_Operating Costs'!$D$38:$D$67"
    CP_REG = "'06_Operating Costs'!$A$71:$A$80"
    CP_ACT_REG = "'06_Operating Costs'!$C$71:$C$80"

    # Build Month × Cost Pool rows (MONTH_CAP × COST_POOL_CAP)
    oh_rows = []
    idx = 0
    for mi, month in enumerate(MONTHS):
        for pi in range(COST_POOL_CAP):
            r = start + 2 + idx
            cp_src = 71 + pi
            link(ws, r, 1, f"=IF(OR('06_Operating Costs'!A{cp_src}=\"\",'06_Operating Costs'!A{cp_src}=0),\"\",'06_Operating Costs'!A{cp_src})")
            link(ws, r, 2, f"={cal_cell(mi)}")
            inp(ws, r, 3, "Base")
            calc(
                ws,
                r,
                5,
                f'=IF(OR(A{r}="",LOWER(D{r})<>"active"),"",'
                f'SUMIFS({OC_RATE},{OC_CLASS},"VOH",{OC_POOL},A{r},{OC_ACT},"Active"))',
            )
            calc(
                ws,
                r,
                6,
                # FOH period amount only when an Active supply pool exists for the month
                # (prevents blank horizon months from recognizing master FOH).
                f'=IF(OR(A{r}="",LOWER(D{r})<>"active"),"",'
                f'IF(COUNTIFS(\'08_Activities\'!$C$10:$C$45,B{r},'
                f'\'08_Activities\'!$G$10:$G$45,"Active")=0,0,'
                f'SUMIFS({OC_RATE},{OC_CLASS},"FOH",{OC_POOL},A{r},{OC_ACT},"Active")))',
            )
            calc(
                ws,
                r,
                7,
                f'=IF(OR(A{r}="",LOWER(D{r})<>"active"),"",'
                f'SUMIFS({OC_CAP},{OC_CLASS},"FOH",{OC_POOL},A{r},{OC_ACT},"Active"))',
            )
            # Gross driver patched after product table exists
            calc(ws, r, 9, f'=IF(OR(NOT(ISNUMBER(E{r})),NOT(ISNUMBER(H{r}))),"",E{r}*H{r})')
            calc(
                ws,
                r,
                10,
                f'=IF(OR(NOT(ISNUMBER(F{r}))),"",IF(F{r}=0,0,'
                f'IF(OR(NOT(ISNUMBER(G{r})),G{r}<=0),"",F{r}/MAX(G{r},IF(ISNUMBER(H{r}),H{r},0)))))',
            )
            calc(
                ws,
                r,
                11,
                f'=IF(OR(NOT(ISNUMBER(F{r}))),"",IF(F{r}=0,0,'
                f'IF(OR(NOT(ISNUMBER(J{r})),NOT(ISNUMBER(H{r}))),"",J{r}*H{r})))',
            )
            calc(
                ws,
                r,
                12,
                f'=IF(OR(NOT(ISNUMBER(F{r}))),"",IF(F{r}=0,0,'
                f'IF(NOT(ISNUMBER(K{r})),"",F{r}-K{r})))',
            )
            calc(ws, r, 13, "=0")
            calc(
                ws,
                r,
                14,
                f'=IF(OR(A{r}="",A{r}=0),"",IF(LOWER(D{r})<>"active","N/A",'
                f'IF(AND(ISNUMBER(E{r}),E{r}=0,ISNUMBER(F{r}),F{r}=0),"OK",'
                f'IF(OR(NOT(ISNUMBER(I{r})),NOT(ISNUMBER(L{r}))),"INVALID","OK"))))',
            )
            oh_rows.append(r)
            idx += 1

    oh_first = start + 2
    oh_last = start + 1 + idx

    # Table D — per operational key OH allocation
    s2 = oh_last + 2
    ws.cell(row=s2, column=1, value="Table D — Operational Key OH Allocation").font = FONT_SECTION
    for c, h in enumerate(
        [
            "Operational Key ID",
            "Forecast Month",
            "Physical Product ID",
            "Cost Pool ID",
            "Key Active",
            "Gross Qty",
            "Driver Flag",
            "VOH Allocated",
            "FOH Allocated",
            "Validation",
        ],
        1,
    ):
        ws.cell(row=s2 + 1, column=c, value=h)
    style_header(ws, s2 + 1, 10)

    poh_first = s2 + 2
    for i in range(OP_CAP):
        r = poh_first + i
        ok = 4 + i
        link(ws, r, 1, f"='15_Operational Keys'!A{ok}")
        link(ws, r, 2, f"='15_Operational Keys'!C{ok}")
        link(ws, r, 3, f"='15_Operational Keys'!E{ok}")
        calc(
            ws,
            r,
            4,
            f'=IF(OR(A{r}="",A{r}=0),"",XLOOKUP(C{r},{PCM_PRD},{PCM_POOL},""))',
        )
        link(ws, r, 5, f"='15_Operational Keys'!G{ok}")
        calc(
            ws,
            r,
            6,
            f'=IF(OR(A{r}="",LOWER(E{r})<>"active"),"",'
            f'XLOOKUP(A{r},\'17_Quantity Calc\'!A{rf}:A{rl},\'17_Quantity Calc\'!I{rf}:I{rl},0))',
        )
        # Use Gross (col I in recon) — wait recon col I is Planned Gross (9th col = I). 
        # Operational recon: A=OK id ... I=Planned Gross. Yes I.
        calc(
            ws,
            r,
            6,
            f'=IF(OR(A{r}="",LOWER(E{r})<>"active"),"",'
            f'XLOOKUP(A{r},\'17_Quantity Calc\'!A{rf}:A{rl},\'17_Quantity Calc\'!I{rf}:I{rl},0))',
        )
        calc(
            ws,
            r,
            7,
            f'=IF(OR(A{r}="",D{r}=""),"",'
            f'IF(OR(SUMIFS({OC_RATE},{OC_POOL},D{r},{OC_CLASS},"VOH",{OC_ACT},"Active")<>0,'
            f'SUMIFS({OC_RATE},{OC_POOL},D{r},{OC_CLASS},"FOH",{OC_ACT},"Active")<>0),1,0))',
        )
        calc(
            ws,
            r,
            8,
            f'=IF(OR(A{r}="",LOWER(E{r})<>"active"),"",'
            f'IF(G{r}<>1,0,F{r}*SUMIFS({OC_RATE},{OC_POOL},D{r},{OC_CLASS},"VOH",{OC_ACT},"Active")))',
        )
        calc(
            ws,
            r,
            9,
            f'=IF(OR(A{r}="",LOWER(E{r})<>"active"),"",'
            f'IF(OR(G{r}<>1,'
            f'SUMIFS($H${oh_first}:$H${oh_last},$A${oh_first}:$A${oh_last},D{r},$B${oh_first}:$B${oh_last},B{r})=0),0,'
            f'F{r}/SUMIFS($H${oh_first}:$H${oh_last},$A${oh_first}:$A${oh_last},D{r},$B${oh_first}:$B${oh_last},B{r})*'
            f'SUMIFS($K${oh_first}:$K${oh_last},$A${oh_first}:$A${oh_last},D{r},$B${oh_first}:$B${oh_last},B{r})))',
        )
        calc(
            ws,
            r,
            10,
            f'=IF(OR(A{r}="",A{r}=0),"",IF(LOWER(E{r})<>"active","N/A",'
            f'IF(OR(NOT(ISNUMBER(H{r})),NOT(ISNUMBER(I{r}))),"INVALID","OK")))',
        )
    poh_last = poh_first + OP_CAP - 1

    # Patch month×cost-pool Gross Driver = sum product gross where cost pool matches and driver flag
    for r in range(oh_first, oh_last + 1):
        calc(
            ws,
            r,
            8,
            f'=IF(OR(A{r}="",LOWER(D{r})<>"active"),"",'
            f'SUMIFS($F${poh_first}:$F${poh_last},$B${poh_first}:$B${poh_last},B{r},'
            f'$D${poh_first}:$D${poh_last},A{r},$G${poh_first}:$G${poh_last},1))',
        )
        # Re-apply dependent formulas that reference H
        calc(ws, r, 9, f'=IF(OR(NOT(ISNUMBER(E{r})),NOT(ISNUMBER(H{r}))),"",E{r}*H{r})')
        calc(
            ws,
            r,
            10,
            f'=IF(OR(NOT(ISNUMBER(F{r}))),"",IF(F{r}=0,0,'
            f'IF(OR(NOT(ISNUMBER(G{r})),G{r}<=0),"",F{r}/MAX(G{r},IF(ISNUMBER(H{r}),H{r},0)))))',
        )
        calc(
            ws,
            r,
            11,
            f'=IF(OR(NOT(ISNUMBER(F{r}))),"",IF(F{r}=0,0,'
            f'IF(OR(NOT(ISNUMBER(J{r})),NOT(ISNUMBER(H{r}))),"",J{r}*H{r})))',
        )
        calc(
            ws,
            r,
            12,
            f'=IF(OR(NOT(ISNUMBER(F{r}))),"",IF(F{r}=0,0,'
            f'IF(NOT(ISNUMBER(K{r})),"",F{r}-K{r})))',
        )

    # Unalloc helpers by month: FOH unallocated + mfg dep (recognized once; allocated via pool or unalloc)
    unalloc_by_month = {
        m: (
            f"SUMIFS('21_OH Calc'!L{oh_first}:L{oh_last},"
            f"'21_OH Calc'!B{oh_first}:B{oh_last},{cal_cell(i)},"
            f"'21_OH Calc'!N{oh_first}:N{oh_last},\"OK\")+"
            f"SUMIFS('21_OH Calc'!M{oh_first}:M{oh_last},"
            f"'21_OH Calc'!B{oh_first}:B{oh_last},{cal_cell(i)},"
            f"'21_OH Calc'!N{oh_first}:N{oh_last},\"OK\")"
        )
        for i, m in enumerate(MONTHS)
    }
    unalloc_row_template = (
        f"SUMIFS('21_OH Calc'!L{oh_first}:L{oh_last},"
        f"'21_OH Calc'!B{oh_first}:B{oh_last},{{criteria}},"
        f"'21_OH Calc'!N{oh_first}:N{oh_last},\"OK\")+"
        f"SUMIFS('21_OH Calc'!M{oh_first}:M{oh_last},"
        f"'21_OH Calc'!B{oh_first}:B{oh_last},{{criteria}},"
        f"'21_OH Calc'!N{oh_first}:N{oh_last},\"OK\")"
    )
    # Total incurred mfg OH = FOH + VOH + Mfg Dep for OK rows
    total_oh_formula = (
        f"SUMIFS('21_OH Calc'!F{oh_first}:F{oh_last},'21_OH Calc'!N{oh_first}:N{oh_last},\"OK\")+"
        f"SUMIFS('21_OH Calc'!I{oh_first}:I{oh_last},'21_OH Calc'!N{oh_first}:N{oh_last},\"OK\")+"
        f"SUMIFS('21_OH Calc'!M{oh_first}:M{oh_last},'21_OH Calc'!N{oh_first}:N{oh_last},\"OK\")"
    )
    return {
        "oh_first": oh_first,
        "oh_last": oh_last,
        "poh_first": poh_first,
        "poh_last": poh_last,
        "unalloc_m1_formula": unalloc_by_month[MONTHS[0]],
        "unalloc_by_month": unalloc_by_month,
        "unalloc_row_template": unalloc_row_template,
        "total_oh_formula": total_oh_formula,
    }


def add_capex_stub(wb):
    ws = wb.create_sheet("25_CAPEX Calc")
    title(ws, "25_CAPEX Calc — CALC (Stage 2 limited: zero manufacturing depreciation)")
    ws["A2"] = (
        "Stage 2 fixture explicitly limits manufacturing depreciation to zero. "
        "Full CAPEX schedule is Stage 3."
    )
    ws["A2"].font = FONT_SECTION
    headers = ["Month", "Manufacturing Depreciation", "Non-Manufacturing Depreciation", "Notes"]
    for c, h in enumerate(headers, 1):
        ws.cell(row=4, column=c, value=h)
    style_header(ws, 4, len(headers))
    for i, month in enumerate(MONTHS):
        inp(ws, 5 + i, 1, month)
        calc(ws, 5 + i, 2, "=0")
        calc(ws, 5 + i, 3, "=0")
        meta(ws, 5 + i, 4, "Limited Stage 2 scope — feeds 21 as zero")
    autosize(ws)

def add_wc_and_packaging(wb, qty):
    """Month-aware material explosion, WA inventory, OpKey-safe packaging."""
    ws = wb.create_sheet("27_WC Calc")
    title(ws, "27_WC Calc — CALC (month-aware explosion + WA + packaging)")
    rf, rl = qty["recon_first"], qty["recon_last"]

    ws["A2"] = (
        f"Table A — Recipe Line Explosion × Month (capacity {RECIPE_EXP_CAP}; "
        f"{RECIPE_LINE_CAP} lines × {MONTH_CAP} months)"
    )
    ws["A2"].font = FONT_SECTION
    ah = [
        "Recipe Line ID",
        "Parent Recipe ID",
        "Input Type",
        "Input ID",
        "Qty per Batch",
        "Consumption Unit",
        "Line Active",
        "Forecast Month",
        "Batch Output Qty",
        "Finished Gross Demand",
        "Direct Material Qty",
        "Component Demand Qty",
        "Validation",
        "Issue Rate",
        "Direct Material Value",
    ]
    for c, h in enumerate(ah, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(ah))

    for i in range(RECIPE_EXP_CAP):
        r = 4 + i
        line_i = i % RECIPE_LINE_CAP
        mi = i // RECIPE_LINE_CAP
        src = 37 + line_i
        link(ws, r, 1, f"=IF(OR('03_Recipes'!A{src}=\"\",'03_Recipes'!A{src}=0),\"\",'03_Recipes'!A{src})")
        link(ws, r, 2, f'=IF(A{r}="","",\'03_Recipes\'!B{src})')
        link(ws, r, 3, f'=IF(A{r}="","",\'03_Recipes\'!D{src})')
        link(ws, r, 4, f'=IF(A{r}="","",\'03_Recipes\'!E{src})')
        link(ws, r, 5, f'=IF(A{r}="","",\'03_Recipes\'!G{src})')
        link(ws, r, 6, f'=IF(A{r}="","",\'03_Recipes\'!H{src})')
        link(ws, r, 7, f'=IF(A{r}="","",\'03_Recipes\'!J{src})')
        link(ws, r, 8, f"={cal_cell(mi)}")
        calc(
            ws,
            r,
            9,
            f'=IF(A{r}="","",XLOOKUP(B{r},\'03_Recipes\'!$A$4:$A$33,\'03_Recipes\'!$F$4:$F$33,""))',
        )
        calc(
            ws,
            r,
            10,
            f'=IF(OR(A{r}="",LOWER(G{r})<>"active"),"",'
            f'SUMIFS(\'17_Quantity Calc\'!$I${rf}:$I${rl},\'17_Quantity Calc\'!$F${rf}:$F${rl},B{r},'
            f'\'17_Quantity Calc\'!$C${rf}:$C${rl},H{r}))',
        )
        calc(
            ws,
            r,
            11,
            f'=IF(OR(A{r}="",LOWER(C{r})<>"material",NOT(ISNUMBER(J{r})),NOT(ISNUMBER(E{r})),NOT(ISNUMBER(I{r})),I{r}=0),"",'
            f'J{r}*E{r}/I{r})',
        )
        calc(
            ws,
            r,
            12,
            f'=IF(OR(A{r}="",LOWER(C{r})<>"component",NOT(ISNUMBER(J{r})),NOT(ISNUMBER(E{r}))),"",'
            f'IF(LOWER(F{r})="batch",'
            f'J{r}*E{r}*XLOOKUP(D{r},\'03_Recipes\'!$A$4:$A$33,\'03_Recipes\'!$F$4:$F$33,0),'
            f'J{r}*E{r}))',
        )
        calc(
            ws,
            r,
            13,
            f'=IF(A{r}="","",IF(LOWER(G{r})<>"active","N/A",'
            f'IF(OR(NOT(ISNUMBER(I{r})),I{r}<=0),"INVALID","OK")))',
        )

    ra_first, ra_last = 4, 3 + RECIPE_EXP_CAP

    b0 = ra_last + 3
    ws.cell(
        row=b0,
        column=1,
        value=f"Table B — Component Material Explosion × Month (capacity {RECIPE_EXP_CAP})",
    ).font = FONT_SECTION
    bh = [
        "Component Recipe Line ID",
        "Component Recipe ID",
        "Material ID",
        "Mat Qty per Comp Batch",
        "Comp Batch Output",
        "Line Active",
        "Forecast Month",
        "Component Demand (piece-eq)",
        "Exploded Material Qty",
        "Validation",
        "Issue Rate",
        "Exploded Material Value",
        "Finished Recipe Consumer",
    ]
    for c, h in enumerate(bh, 1):
        ws.cell(row=b0 + 1, column=c, value=h)
    style_header(ws, b0 + 1, len(bh))

    for i in range(RECIPE_EXP_CAP):
        r = b0 + 2 + i
        line_i = i % RECIPE_LINE_CAP
        mi = i // RECIPE_LINE_CAP
        src = 37 + line_i
        link(ws, r, 1, f"=IF(OR('03_Recipes'!A{src}=\"\",'03_Recipes'!A{src}=0),\"\",'03_Recipes'!A{src})")
        link(ws, r, 2, f'=IF(A{r}="","",\'03_Recipes\'!B{src})')
        link(ws, r, 3, f'=IF(OR(A{r}="",LOWER(\'03_Recipes\'!D{src})<>"material"),"",\'03_Recipes\'!E{src})')
        link(ws, r, 4, f'=IF(A{r}="","",\'03_Recipes\'!G{src})')
        calc(
            ws,
            r,
            5,
            f'=IF(A{r}="","",XLOOKUP(B{r},\'03_Recipes\'!$A$4:$A$33,\'03_Recipes\'!$F$4:$F$33,""))',
        )
        link(ws, r, 6, f'=IF(A{r}="","",\'03_Recipes\'!J{src})')
        link(ws, r, 7, f"={cal_cell(mi)}")
        calc(
            ws,
            r,
            8,
            f'=IF(OR(A{r}="",C{r}="",LOWER(F{r})<>"active"),"",'
            f'SUMIFS($L${ra_first}:$L${ra_last},$D${ra_first}:$D${ra_last},B{r},'
            f'$C${ra_first}:$C${ra_last},"Component",$M${ra_first}:$M${ra_last},"OK",'
            f'$H${ra_first}:$H${ra_last},G{r}))',
        )
        calc(
            ws,
            r,
            9,
            f'=IF(OR(A{r}="",C{r}="",NOT(ISNUMBER(H{r})),NOT(ISNUMBER(D{r})),NOT(ISNUMBER(E{r})),E{r}=0),"",'
            f'H{r}*D{r}/E{r})',
        )
        calc(
            ws,
            r,
            10,
            f'=IF(OR(A{r}="",C{r}=""),"",IF(LOWER(F{r})<>"active","N/A",IF(NOT(ISNUMBER(I{r})),"INVALID","OK")))',
        )
        calc(
            ws,
            r,
            13,
            f'=IF(OR(A{r}="",C{r}=""),"",'
            f'XLOOKUP(B{r},$D${ra_first}:$D${ra_last},$B${ra_first}:$B${ra_last},""))',
        )

    rb_first, rb_last = b0 + 2, b0 + 1 + RECIPE_EXP_CAP

    c0 = rb_last + 3
    ws.cell(
        row=c0,
        column=1,
        value=f"Table C — Packaging Composition × Month (capacity {PACK_EXP_CAP})",
    ).font = FONT_SECTION
    ch = [
        "Packaging Composition ID",
        "Applies To Entity Type",
        "Applies To ID",
        "Packaging Material ID",
        "Qty per Unit",
        "Application Stage",
        "Consumption Driver",
        "Status",
        "Forecast Month",
        "Driver Qty",
        "Pack Material Qty",
        "Validation",
    ]
    for c, h in enumerate(ch, 1):
        ws.cell(row=c0 + 1, column=c, value=h)
    style_header(ws, c0 + 1, len(ch))

    for i in range(PACK_EXP_CAP):
        r = c0 + 2 + i
        pack_i = i % PACK_CAP
        mi = i // PACK_CAP
        src = 156 + pack_i
        link(ws, r, 1, f"=IF(OR('04_Products'!A{src}=\"\",'04_Products'!A{src}=0),\"\",'04_Products'!A{src})")
        link(ws, r, 2, f'=IF(A{r}="","",\'04_Products\'!B{src})')
        link(ws, r, 3, f'=IF(A{r}="","",\'04_Products\'!C{src})')
        link(ws, r, 4, f'=IF(A{r}="","",\'04_Products\'!D{src})')
        link(ws, r, 5, f'=IF(A{r}="","",\'04_Products\'!E{src})')
        link(ws, r, 6, f'=IF(A{r}="","",\'04_Products\'!F{src})')
        link(ws, r, 7, f'=IF(A{r}="","",\'04_Products\'!G{src})')
        link(ws, r, 8, f'=IF(A{r}="","",\'04_Products\'!H{src})')
        link(ws, r, 9, f"={cal_cell(mi)}")
        calc(
            ws,
            r,
            10,
            f'=IF(OR(A{r}="",LOWER(H{r})<>"active"),"",'
            f'IF(LOWER(G{r})="gross",'
            f'SUMIFS(\'17_Quantity Calc\'!$I${rf}:$I${rl},\'17_Quantity Calc\'!$E${rf}:$E${rl},C{r},'
            f'\'17_Quantity Calc\'!$C${rf}:$C${rl},I{r}),'
            f'IF(LOWER(G{r})="sellable",'
            f'SUMIFS(\'17_Quantity Calc\'!$K${rf}:$K${rl},\'17_Quantity Calc\'!$E${rf}:$E${rl},C{r},'
            f'\'17_Quantity Calc\'!$C${rf}:$C${rl},I{r}),'
            f'IF(LOWER(G{r})="physical unit sold",'
            f'SUMIFS(\'17_Quantity Calc\'!$M${rf}:$M${rl},\'17_Quantity Calc\'!$E${rf}:$E${rl},C{r},'
            f'\'17_Quantity Calc\'!$C${rf}:$C${rl},I{r}),'
            f'IF(LOWER(G{r})="sku sold",'
            f'SUMIFS(\'09_Sales Plan\'!$I$4:$I${3+SALES_CAP},\'09_Sales Plan\'!$G$4:$G${3+SALES_CAP},C{r},'
            f'\'09_Sales Plan\'!$B$4:$B${3+SALES_CAP},I{r},'
            f'\'09_Sales Plan\'!$M$4:$M${3+SALES_CAP},"Active",'
            f'\'09_Sales Plan\'!$L$4:$L${3+SALES_CAP},'
            f'IF(COUNTIFS(\'09_Sales Plan\'!$L$4:$L${3+SALES_CAP},\'01_Assumptions\'!D5,'
            f'\'09_Sales Plan\'!$M$4:$M${3+SALES_CAP},"Active")>0,\'01_Assumptions\'!D5,"Base")),'
            f'"")))))',
        )
        calc(
            ws,
            r,
            11,
            f'=IF(OR(NOT(ISNUMBER(J{r})),NOT(ISNUMBER(E{r}))),"",J{r}*E{r})',
        )
        calc(
            ws,
            r,
            12,
            f'=IF(A{r}="","",IF(LOWER(H{r})<>"active","N/A",IF(NOT(ISNUMBER(K{r})),"INVALID","OK")))',
        )

    rc_first, rc_last = c0 + 2, c0 + 1 + PACK_EXP_CAP

    # Table D0 — Purchase Transaction Calc (value EACH purchase independently)
    pt0 = rc_last + 3
    ws.cell(
        row=pt0,
        column=1,
        value=f"Table D0 — Purchase Transaction Calc (per-purchase receipt; capacity {PURCH_CAP})",
    ).font = FONT_SECTION
    pth = [
        "Purchase Plan ID",
        "Scenario/Base",
        "Forecast Month",
        "Material ID",
        "Supplier ID",
        "Purchase Quantity",
        "Applicable Purchase Unit",
        "Conversion Factor",
        "Usable Yield",
        "Applicable Purchase Price",
        "Unit Price Override",
        "Effective Unit Price",
        "Receipt Quantity",
        "Receipt Value",
        "Validation",
        "Price Applic Count",
        "Active Flag",
    ]
    for c, h in enumerate(pth, 1):
        ws.cell(row=pt0 + 1, column=c, value=h)
    style_header(ws, pt0 + 1, len(pth))

    EXP_KEY = f"'02_Materials'!$A${PURCH_PRICE_EXP_FIRST}:$A${PURCH_PRICE_EXP_LAST}"
    EXP_UP = f"'02_Materials'!$B${PURCH_PRICE_EXP_FIRST}:$B${PURCH_PRICE_EXP_LAST}"

    for i in range(PURCH_CAP):
        r = pt0 + 2 + i
        src = 4 + i
        link(ws, r, 1, f"='12_Purchase Plan'!A{src}")
        # Inventory grain remains Scenario=Base; in-scope purchases map into Base inventory bucket
        calc(
            ws,
            r,
            2,
            f'=IF(A{r}="","",'
            f'IF(OR(\'12_Purchase Plan\'!K{src}=\'01_Assumptions\'!D5,'
            f'AND(\'12_Purchase Plan\'!K{src}="Base",'
            f'COUNTIFS(\'12_Purchase Plan\'!$K$4:$K${3+PURCH_CAP},\'01_Assumptions\'!D5,'
            f'\'12_Purchase Plan\'!$E$4:$E${3+PURCH_CAP},"Active")=0)),'
            f'"Base",\'12_Purchase Plan\'!K{src}))',
        )
        link(ws, r, 3, f"=IF(A{r}=\"\",\"\",'12_Purchase Plan'!B{src})")
        link(ws, r, 4, f"=IF(A{r}=\"\",\"\",'12_Purchase Plan'!C{src})")
        link(ws, r, 5, f"=IF(A{r}=\"\",\"\",'12_Purchase Plan'!F{src})")
        link(ws, r, 6, f"=IF(A{r}=\"\",\"\",'12_Purchase Plan'!D{src})")
        # Purchase unit + yield from materials entity; conversion = 1 when purchase qty already base
        calc(
            ws,
            r,
            7,
            f'=IF(OR(A{r}="",D{r}=""),"",XLOOKUP(D{r},\'02_Materials\'!$A$4:$A$43,\'02_Materials\'!$F$4:$F$43,""))',
        )
        calc(
            ws,
            r,
            9,
            f'=IF(OR(A{r}="",D{r}=""),"",XLOOKUP(D{r},\'02_Materials\'!$A$4:$A$43,\'02_Materials\'!$H$4:$H$43,""))',
        )
        # Applicable price via month-expansion XLOOKUP (Mat|Sup|Month); count via COUNTIF on key
        calc(
            ws,
            r,
            16,
            f'=IF(OR(A{r}="",D{r}="",E{r}="",C{r}=""),"",'
            f'COUNTIF({EXP_KEY},D{r}&"|"&E{r}&"|"&C{r}))',
        )
        calc(
            ws,
            r,
            10,
            f'=IF(OR(A{r}="",P{r}<>1),"",XLOOKUP(D{r}&"|"&E{r}&"|"&C{r},{EXP_KEY},{EXP_UP},""))',
        )
        # Override link + flag (do not treat blank-as-0 as override)
        link(ws, r, 11, f"=IF(A{r}=\"\",\"\",'12_Purchase Plan'!G{src})")
        calc(
            ws,
            r,
            12,
            f'=IF(A{r}="","",'
            f'IF(N(\'12_Purchase Plan\'!I{src})=1,'
            f'IF(ISNUMBER(K{r}),K{r},""),'
            f'IF(ISNUMBER(J{r}),J{r},"")))',
        )
        calc(
            ws,
            r,
            13,
            f'=IF(OR(NOT(ISNUMBER(F{r})),NOT(ISNUMBER(H{r})),NOT(ISNUMBER(I{r}))),"",F{r}*H{r}*I{r})',
        )
        # Receipt Value = pre-tax net (Qty × price). Nonrecoverable purchase tax is
        # added only in inventory aggregation so AP gross is not double-taxed (D-118).
        calc(
            ws,
            r,
            14,
            f'=IF(OR(NOT(ISNUMBER(F{r})),NOT(ISNUMBER(L{r}))),"",F{r}*L{r})',
        )
        # Active only when plan Active AND plan Scenario ID applicable (match or Base inherit).
        # Use plan Scenario ID — not col B inventory remapping ("Base") — or Upside purchases
        # incorrectly look out-of-scope after B is forced to Base for the inventory grain.
        calc(
            ws,
            r,
            17,
            f'=IF(A{r}="","",'
            f'IF(OR(LOWER(\'12_Purchase Plan\'!E{src})<>"active",'
            f'AND(\'12_Purchase Plan\'!K{src}<>\'01_Assumptions\'!D5,'
            f'NOT(AND(\'12_Purchase Plan\'!K{src}="Base",'
            f'COUNTIFS(\'12_Purchase Plan\'!$K$4:$K${3+PURCH_CAP},\'01_Assumptions\'!D5,'
            f'\'12_Purchase Plan\'!$E$4:$E${3+PURCH_CAP},"Active")=0)))),'
            f'0,1))',
        )
        # INVALID if active but missing qty/effective price/conversion/yield — never silent MUC
        calc(
            ws,
            r,
            15,
            f'=IF(A{r}="","",IF(Q{r}<>1,"N/A",'
            f'IF(OR(NOT(ISNUMBER(F{r})),F{r}<0,NOT(ISNUMBER(H{r})),H{r}<=0,'
            f'NOT(ISNUMBER(I{r})),I{r}<=0,NOT(ISNUMBER(L{r})),L{r}<0,'
            f'AND(N(\'12_Purchase Plan\'!I{src})<>1,P{r}<>1)),"INVALID","OK")))',
        )

    pt_first = pt0 + 2
    pt_last = pt0 + 1 + PURCH_CAP

    # Table D — Scenario × Month × Material inventory (aggregates Purchase Transaction Calc)
    d0 = pt_last + 3
    ws.cell(
        row=d0,
        column=1,
        value=f"Table D — Inventory Scenario×Month×Material (WA from txn receipts; capacity {MAT_CAP*MONTH_CAP})",
    ).font = FONT_SECTION
    dh = [
        "Scenario ID",
        "Forecast Month",
        "Material ID",
        "Opening Qty",
        "Opening Value",
        "Receipt Qty",
        "WA Receipt Unit Cost",
        "Receipt Value",
        "Recipe Consume",
        "Pack Consume",
        "Total Consume",
        "Available Qty",
        "Available Value",
        "Issue Rate",
        "Consume Value",
        "Closing Qty",
        "Closing Value",
        "Shortage",
        "Validation",
    ]
    for c, h in enumerate(dh, 1):
        ws.cell(row=d0 + 1, column=c, value=h)
    style_header(ws, d0 + 1, len(dh))

    inv_rows = []
    for mi, month in enumerate(MONTHS):
        for i in range(MAT_CAP):
            r = d0 + 2 + mi * MAT_CAP + i
            src = 4 + i
            inp(ws, r, 1, "Base")
            link(ws, r, 2, f"={cal_cell(mi)}")
            link(ws, r, 3, f"=IF(OR('02_Materials'!A{src}=\"\",'02_Materials'!A{src}=0),\"\",'02_Materials'!A{src})")
            if mi == 0:
                calc(
                    ws,
                    r,
                    4,
                    f'=IF(C{r}="","",SUMIFS(\'16_Opening Balances\'!$B$4:$B${3+OPEN_CAP},'
                    f'\'16_Opening Balances\'!$A$4:$A${3+OPEN_CAP},C{r},'
                    f'\'16_Opening Balances\'!$D$4:$D${3+OPEN_CAP},B{r},'
                    f'\'16_Opening Balances\'!$E$4:$E${3+OPEN_CAP},A{r}))',
                )
                calc(
                    ws,
                    r,
                    5,
                    f'=IF(C{r}="","",SUMIFS(\'16_Opening Balances\'!$C$4:$C${3+OPEN_CAP},'
                    f'\'16_Opening Balances\'!$A$4:$A${3+OPEN_CAP},C{r},'
                    f'\'16_Opening Balances\'!$D$4:$D${3+OPEN_CAP},B{r},'
                    f'\'16_Opening Balances\'!$E$4:$E${3+OPEN_CAP},A{r}))',
                )
            else:
                prev = d0 + 2 + (mi - 1) * MAT_CAP + i
            # Aggregate OK purchase transactions (Scenario×Month×Material)
            calc(
                ws,
                r,
                6,
                f'=IF(C{r}="","",SUMIFS($M${pt_first}:$M${pt_last},$D${pt_first}:$D${pt_last},C{r},'
                f'$C${pt_first}:$C${pt_last},B{r},$B${pt_first}:$B${pt_last},A{r},'
                f'$O${pt_first}:$O${pt_last},"OK"))',
            )
            # Inventory receipt value = pre-tax net × (1 + rate×(1−recoverable share))
            calc(
                ws,
                r,
                8,
                f'=IF(C{r}="","",SUMIFS($N${pt_first}:$N${pt_last},$D${pt_first}:$D${pt_last},C{r},'
                f'$C${pt_first}:$C${pt_last},B{r},$B${pt_first}:$B${pt_last},A{r},'
                f'$O${pt_first}:$O${pt_last},"OK")*'
                f'(1+IFERROR(N(\'01_Assumptions\'!D23),0)*'
                f'(1-IFERROR(N(\'01_Assumptions\'!D24),1))))',
            )
            # Display WA unit cost from aggregated receipts (not used to revalue)
            calc(
                ws,
                r,
                7,
                f'=IF(OR(NOT(ISNUMBER(F{r})),F{r}=0,NOT(ISNUMBER(H{r}))),"",H{r}/F{r})',
            )
            # Month-filtered recipe/pack consume (forecast-month criterion required)
            calc(
                ws,
                r,
                9,
                f'=IF(C{r}="","",'
                f'SUMIFS($K${ra_first}:$K${ra_last},$D${ra_first}:$D${ra_last},C{r},'
                f'$C${ra_first}:$C${ra_last},"Material",$M${ra_first}:$M${ra_last},"OK",'
                f'$H${ra_first}:$H${ra_last},B{r})+'
                f'SUMIFS($I${rb_first}:$I${rb_last},$C${rb_first}:$C${rb_last},C{r},'
                f'$J${rb_first}:$J${rb_last},"OK",$G${rb_first}:$G${rb_last},B{r}))',
            )
            calc(
                ws,
                r,
                10,
                f'=IF(C{r}="","",SUMIFS($K${rc_first}:$K${rc_last},$D${rc_first}:$D${rc_last},C{r},'
                f'$L${rc_first}:$L${rc_last},"OK",$I${rc_first}:$I${rc_last},B{r}))',
            )
            calc(
                ws,
                r,
                14,
                f'=IF(C{r}="","",IF(OR(NOT(ISNUMBER(L{r})),L{r}<=0),"",'
                f'IF(NOT(ISNUMBER(M{r})),"",M{r}/L{r})))',
            )
            calc(ws, r, 15, f'=IF(OR(NOT(ISNUMBER(K{r})),NOT(ISNUMBER(N{r}))),"",K{r}*N{r})')
            calc(ws, r, 16, f'=IF(OR(NOT(ISNUMBER(L{r})),NOT(ISNUMBER(K{r}))),"",L{r}-K{r})')
            calc(ws, r, 17, f'=IF(OR(NOT(ISNUMBER(P{r})),NOT(ISNUMBER(N{r}))),"",P{r}*N{r})')
            calc(
                ws,
                r,
                18,
                f'=IF(OR(NOT(ISNUMBER(K{r})),NOT(ISNUMBER(L{r}))),"",IF(K{r}>L{r},"SHORTAGE","OK"))',
            )
            calc(
                ws,
                r,
                19,
                f'=IF(C{r}="","",'
                f'IF(OR(AND(ISNUMBER(K{r}),K{r}>0,OR(NOT(ISNUMBER(N{r})),N{r}="")),R{r}="SHORTAGE"),"INVALID","OK"))',
            )
            inv_rows.append(r)

    rd_first = d0 + 2
    rd_last = d0 + 1 + MAT_CAP * MONTH_CAP

    # Patch Table A/B issue rates from same-month inventory rows
    for i in range(RECIPE_EXP_CAP):
        r = ra_first + i
        calc(
            ws,
            r,
            14,
            f'=IF(OR(A{r}="",LOWER(C{r})<>"material"),"",'
            f'SUMIFS($N${rd_first}:$N${rd_last},$C${rd_first}:$C${rd_last},D{r},$B${rd_first}:$B${rd_last},H{r}))',
        )
        calc(ws, r, 15, f'=IF(OR(NOT(ISNUMBER(K{r})),NOT(ISNUMBER(N{r}))),"",K{r}*N{r})')
        r2 = rb_first + i
        calc(
            ws,
            r2,
            11,
            f'=IF(OR(A{r2}="",C{r2}=""),"",'
            f'SUMIFS($N${rd_first}:$N${rd_last},$C${rd_first}:$C${rd_last},C{r2},$B${rd_first}:$B${rd_last},G{r2}))',
        )
        calc(ws, r2, 12, f'=IF(OR(NOT(ISNUMBER(I{r2})),NOT(ISNUMBER(K{r2}))),"",I{r2}*K{r2})')

    # Table E — Packaging cost by stage × month (composition grain; UPC uses OpKey grain separately)
    e0 = rd_last + 3
    ws.cell(row=e0, column=1, value="Table E — Packaging Cost by Stage × Month").font = FONT_SECTION
    for c, h in enumerate(
        [
            "Packaging Composition ID",
            "Stage",
            "Material ID",
            "Applies To ID",
            "Forecast Month",
            "Qty",
            "Issue Rate",
            "Extended Cost",
            "Validation",
        ],
        1,
    ):
        ws.cell(row=e0 + 1, column=c, value=h)
    style_header(ws, e0 + 1, 9)
    for i in range(PACK_EXP_CAP):
        r = e0 + 2 + i
        src_r = rc_first + i
        link(ws, r, 1, f"=IF(OR(A{src_r}=\"\",A{src_r}=0),\"\",A{src_r})")
        link(ws, r, 2, f'=IF(A{r}="","",F{src_r})')
        link(ws, r, 3, f'=IF(A{r}="","",D{src_r})')
        link(ws, r, 4, f'=IF(A{r}="","",C{src_r})')
        link(ws, r, 5, f'=IF(A{r}="","",I{src_r})')
        link(ws, r, 6, f'=IF(A{r}="","",K{src_r})')
        calc(
            ws,
            r,
            7,
            f'=IF(A{r}="","",SUMIFS($N${rd_first}:$N${rd_last},$C${rd_first}:$C${rd_last},C{r},'
            f'$B${rd_first}:$B${rd_last},E{r}))',
        )
        calc(ws, r, 8, f'=IF(OR(NOT(ISNUMBER(F{r})),NOT(ISNUMBER(G{r}))),"",F{r}*G{r})')
    re_first, re_last = e0 + 2, e0 + 1 + PACK_EXP_CAP

    # Table F — Production pack unit rate by product (for OpKey-grain UPC)
    f0 = re_last + 3
    ws.cell(row=f0, column=1, value="Table F — Production Pack Rate per Product (issue×qty/unit)").font = FONT_SECTION
    for c, h in enumerate(["Physical Product ID", "Prod Pack Rate per Sellable", "Validation"], 1):
        ws.cell(row=f0 + 1, column=c, value=h)
    style_header(ws, f0 + 1, 3)
    # Unique products from OpKeys (OP_CAP rows)
    for i in range(OP_CAP):
        r = f0 + 2 + i
        ok = 4 + i
        link(ws, r, 1, f"=IF(OR('15_Operational Keys'!A{ok}=\"\",'15_Operational Keys'!A{ok}=0),\"\",'15_Operational Keys'!E{ok})")
        # Rate = SUM of (QtyPerUnit * IssueRate) for Production+Sellable packs on this product in M1 rates
        # Use M1 inventory issue via Table E month 2026-01 / composition
        calc(
            ws,
            r,
            2,
            f'=IF(A{r}="","",'
            f'SUMIFS($H${re_first}:$H${re_last},$B${re_first}:$B${re_last},"Production",'
            f'$D${re_first}:$D${re_last},A{r},$E${re_first}:$E${re_last},{cal_cell(0)},'
            f'$I${re_first}:$I${re_last},"OK")/'
            f'MAX(1,SUMIFS(\'17_Quantity Calc\'!$K${rf}:$K${rl},\'17_Quantity Calc\'!$E${rf}:$E${rl},A{r},'
            f'\'17_Quantity Calc\'!$C${rf}:$C${rl},{cal_cell(0)})))',
        )
    rf_pack_first = f0 + 2
    rf_pack_last = f0 + 1 + OP_CAP

    snap = rf_pack_last + 3
    meta(ws, snap, 1, "Any inventory shortage")
    calc(ws, snap, 2, f'=IF(COUNTIF(R{rd_first}:R{rd_last},"SHORTAGE")>0,"SHORTAGE","OK")')
    meta(ws, snap + 1, 1, "Sale-stage pack cost (all months)")
    calc(
        ws,
        snap + 1,
        2,
        f'=SUMIFS(H{re_first}:H{re_last},B{re_first}:B{re_last},"Sale",I{re_first}:I{re_last},"OK")',
    )
    meta(ws, snap + 2, 1, "Production-stage pack cost (all months)")
    calc(
        ws,
        snap + 2,
        2,
        f'=SUMIFS(H{re_first}:H{re_last},B{re_first}:B{re_last},"Production",I{re_first}:I{re_last},"OK")',
    )
    meta(ws, snap + 3, 1, "Inventory readiness (no shortage / missing issue rate / purchase txn)")
    calc(
        ws,
        snap + 3,
        2,
        f'=IF(OR(B{snap}="SHORTAGE",COUNTIF(S{rd_first}:S{rd_last},"INVALID")>0,'
        f'COUNTIF(O{pt_first}:O{pt_last},"INVALID")>0),"INVALID","OK")',
    )
    meta(ws, snap + 4, 1, "Purchase transaction valuation check")
    calc(
        ws,
        snap + 4,
        2,
        f'=IF(COUNTIF(O{pt_first}:O{pt_last},"INVALID")>0,"FAIL","PASS")',
    )
    # Month-filtered sale pack helpers (must precede source snaps — N months long)
    meta(ws, snap + 5, 1, "Sale-stage pack by month")
    sale_pack_by_month = {}
    for i, month in enumerate(MONTHS):
        meta(ws, snap + 6 + i, 1, month)
        calc(
            ws,
            snap + 6 + i,
            2,
            f'=SUMIFS(H{re_first}:H{re_last},B{re_first}:B{re_last},"Sale",'
            f'E{re_first}:E{re_last},A{snap+6+i},I{re_first}:I{re_last},"OK")',
        )
        sale_pack_by_month[month] = f"'27_WC Calc'!B{snap+6+i}"

    # Source-side ingredient + component consume value AFTER month block
    src_ing = snap + 6 + len(MONTHS) + 2
    meta(ws, src_ing, 1, "Source ingredient consume value (recipe+component)")
    calc(
        ws,
        src_ing,
        2,
        f'=SUMIFS(O{ra_first}:O{ra_last},C{ra_first}:C{ra_last},"Material",M{ra_first}:M{ra_last},"OK")+'
        f'SUMIFS(L{rb_first}:L{rb_last},J{rb_first}:J{rb_last},"OK")',
    )
    meta(ws, src_ing + 1, 1, "Source production pack consume value")
    calc(ws, src_ing + 1, 2, f'=B{snap+2}')

    autosize(ws)
    return {
        "ra_first": ra_first,
        "ra_last": ra_last,
        "rb_first": rb_first,
        "rb_last": rb_last,
        "rc_first": rc_first,
        "rc_last": rc_last,
        "rd_first": rd_first,
        "rd_last": rd_last,
        "re_first": re_first,
        "re_last": re_last,
        "rf_pack_first": rf_pack_first,
        "rf_pack_last": rf_pack_last,
        "pt_first": pt_first,
        "pt_last": pt_last,
        "shortage_cell": f"'27_WC Calc'!B{snap}",
        "sale_pack_cell": f"'27_WC Calc'!B{snap+1}",
        "prod_pack_cell": f"'27_WC Calc'!B{snap+2}",
        "readiness_cell": f"'27_WC Calc'!B{snap+3}",
        "purchase_valid_cell": f"'27_WC Calc'!B{snap+4}",
        "source_ingredient_cell": f"'27_WC Calc'!B{src_ing}",
        "source_prod_pack_cell": f"'27_WC Calc'!B{src_ing+1}",
        "sale_pack_by_month": sale_pack_by_month,
    }


def extend_forecast_upc_and_cogs(wb, qty, rev, dl, oh, wc):
    """Forecast manufacturing cost one row per operational key + generic monthly COGS."""
    w22 = wb["22_UPC Calc"]
    rf, rl = qty["recon_first"], qty["recon_last"]
    start = w22.max_row + 3
    w22.cell(
        row=start,
        column=1,
        value=f"Table E — Forecast Manufacturing Cost (one row per operational key; capacity {OP_CAP})",
    ).font = FONT_SECTION
    headers = [
        "Operational Key ID",
        "Physical Product ID",
        "Recipe ID",
        "Forecast Month",
        "Supply Pool ID",
        "Planned Gross",
        "Sellable Qty",
        "Forecast DM",
        "Forecast DL",
        "Forecast VOH",
        "Forecast FOH",
        "Production Pack",
        "Allocated Mfg Cost",
        "Forecast Cost per Sellable",
        "Validation",
    ]
    for c, h in enumerate(headers, 1):
        w22.cell(row=start + 1, column=c, value=h)
    style_header(w22, start + 1, len(headers))

    ra_f, ra_l = wc["ra_first"], wc["ra_last"]
    rb_f, rb_l = wc["rb_first"], wc["rb_last"]
    rc_f, rc_l = wc["rc_first"], wc["rc_last"]
    rd_f, rd_l = wc["rd_first"], wc["rd_last"]
    re_f, re_l = wc["re_first"], wc["re_last"]
    poh_f, poh_l = oh["poh_first"], oh["poh_last"]
    fdl_f, fdl_l = dl["fdl_first"], dl["fdl_last"]

    for i in range(OP_CAP):
        r = start + 2 + i
        ok = 4 + i
        link(w22, r, 1, f"='15_Operational Keys'!A{ok}")
        link(w22, r, 2, f"='15_Operational Keys'!E{ok}")
        calc(
            w22,
            r,
            3,
            f'=IF(A{r}="","",XLOOKUP(B{r},\'04_Products\'!$A$4:$A$33,\'04_Products\'!$D$4:$D$33,""))',
        )
        link(w22, r, 4, f"='15_Operational Keys'!C{ok}")
        link(w22, r, 5, f"='15_Operational Keys'!D{ok}")
        calc(
            w22,
            r,
            6,
            f'=IF(A{r}="","",XLOOKUP(A{r},\'17_Quantity Calc\'!A{rf}:A{rl},\'17_Quantity Calc\'!I{rf}:I{rl},""))',
        )
        calc(
            w22,
            r,
            7,
            f'=IF(A{r}="","",XLOOKUP(A{r},\'17_Quantity Calc\'!A{rf}:A{rl},\'17_Quantity Calc\'!K{rf}:K{rl},""))',
        )
        # Forecast DM: month-filtered recipe DM × key_gross / month recipe gross
        calc(
            w22,
            r,
            8,
            f'=IF(OR(A{r}="",C{r}=""),"",'
            f'IF(OR(NOT(ISNUMBER(F{r})),F{r}=0),0,'
            f'IF(SUMIFS(\'17_Quantity Calc\'!$I${rf}:$I${rl},\'17_Quantity Calc\'!$F${rf}:$F${rl},C{r},'
            f'\'17_Quantity Calc\'!$C${rf}:$C${rl},D{r})=0,0,'
            f'(SUMIFS(\'27_WC Calc\'!$O${ra_f}:$O${ra_l},\'27_WC Calc\'!$B${ra_f}:$B${ra_l},C{r},'
            f'\'27_WC Calc\'!$C${ra_f}:$C${ra_l},"Material",\'27_WC Calc\'!$M${ra_f}:$M${ra_l},"OK",'
            f'\'27_WC Calc\'!$H${ra_f}:$H${ra_l},D{r})+'
            f'SUMIFS(\'27_WC Calc\'!$L${rb_f}:$L${rb_l},\'27_WC Calc\'!$M${rb_f}:$M${rb_l},C{r},'
            f'\'27_WC Calc\'!$J${rb_f}:$J${rb_l},"OK",\'27_WC Calc\'!$G${rb_f}:$G${rb_l},D{r}))*'
            f'F{r}/SUMIFS(\'17_Quantity Calc\'!$I${rf}:$I${rl},\'17_Quantity Calc\'!$F${rf}:$F${rl},C{r},'
            f'\'17_Quantity Calc\'!$C${rf}:$C${rl},D{r}))))',
        )
        # DL by OpKey ID (never product+month alone) — Table G Allocated Forecast DL is col L
        calc(
            w22,
            r,
            9,
            f'=IF(A{r}="","",XLOOKUP(A{r},\'20_DL Calc\'!A{fdl_f}:A{fdl_l},\'20_DL Calc\'!L{fdl_f}:L{fdl_l},0))',
        )
        calc(
            w22,
            r,
            10,
            f'=IF(A{r}="","",XLOOKUP(A{r},\'21_OH Calc\'!A{poh_f}:A{poh_l},\'21_OH Calc\'!H{poh_f}:H{poh_l},""))',
        )
        calc(
            w22,
            r,
            11,
            f'=IF(A{r}="","",XLOOKUP(A{r},\'21_OH Calc\'!A{poh_f}:A{poh_l},\'21_OH Calc\'!I{poh_f}:I{poh_l},""))',
        )
        # Production pack at OpKey grain: sellable × Σ(qty/unit × issue rate) for Production/Sellable packs
        # = this key's sellable share of month product pack cost, equivalently G * unit rate
        calc(
            w22,
            r,
            12,
            f'=IF(OR(A{r}="",NOT(ISNUMBER(G{r}))),"",'
            f'IF(G{r}=0,0,'
            f'G{r}*IF(SUMIFS(\'17_Quantity Calc\'!$K${rf}:$K${rl},\'17_Quantity Calc\'!$E${rf}:$E${rl},B{r},'
            f'\'17_Quantity Calc\'!$C${rf}:$C${rl},D{r})=0,0,'
            f'SUMIFS(\'27_WC Calc\'!$H${re_f}:$H${re_l},\'27_WC Calc\'!$B${re_f}:$B${re_l},"Production",'
            f'\'27_WC Calc\'!$D${re_f}:$D${re_l},B{r},\'27_WC Calc\'!$E${re_f}:$E${re_l},D{r},'
            f'\'27_WC Calc\'!$I${re_f}:$I${re_l},"OK")/'
            f'SUMIFS(\'17_Quantity Calc\'!$K${rf}:$K${rl},\'17_Quantity Calc\'!$E${rf}:$E${rl},B{r},'
            f'\'17_Quantity Calc\'!$C${rf}:$C${rl},D{r}))))',
        )
        calc(
            w22,
            r,
            13,
            f'=IF(A{r}="","",N(H{r})+N(I{r})+N(J{r})+N(K{r})+N(L{r}))',
        )
        calc(w22, r, 14, f'=IF(OR(NOT(ISNUMBER(M{r})),NOT(ISNUMBER(G{r})),G{r}<=0),"",M{r}/G{r})')
        calc(
            w22,
            r,
            15,
            f'=IF(A{r}="","",IF(NOT(ISNUMBER(M{r})),"INVALID",'
            f'IF(OR(ISNUMBER(N{r}),AND(ISNUMBER(G{r}),G{r}=0)),"OK","INVALID")))',
        )

    fmc_first = start + 2
    fmc_last = start + 1 + OP_CAP

    # --- 23_COGS Calc ---
    ws = wb.create_sheet("23_COGS Calc")
    title(ws, "23_COGS Calc — CALC (sold/disposal by operational key; generic monthly schedule)")
    ws["A2"] = "Table A — Sold / disposal by operational key (split/cross-pool invariant)"
    ws["A2"].font = FONT_SECTION
    ah = [
        "Operational Key ID",
        "Physical Product ID",
        "Forecast Month",
        "Approved Sold Qty",
        "Forecast Cost/Sellable",
        "Sold Mfg Cost",
        "Disposal Qty",
        "Disposal Cost",
        "Validation",
    ]
    for c, h in enumerate(ah, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(ah))
    for i in range(OP_CAP):
        r = 4 + i
        link(ws, r, 1, f"='15_Operational Keys'!A{4+i}")
        link(ws, r, 2, f"='15_Operational Keys'!E{4+i}")
        link(ws, r, 3, f"='15_Operational Keys'!C{4+i}")
        # Mirror quantity-calc scenario scope (N/A rows excluded from COGS sums)
        calc(
            ws,
            r,
            10,
            f'=IF(A{r}="","",XLOOKUP(A{r},\'17_Quantity Calc\'!A{rf}:A{rl},\'17_Quantity Calc\'!Q{rf}:Q{rl},""))',
        )
        calc(
            ws,
            r,
            4,
            f'=IF(OR(A{r}="",J{r}="N/A"),"",XLOOKUP(A{r},\'17_Quantity Calc\'!A{rf}:A{rl},\'17_Quantity Calc\'!M{rf}:M{rl},""))',
        )
        calc(
            ws,
            r,
            5,
            f'=IF(OR(A{r}="",J{r}="N/A"),"",XLOOKUP(A{r},\'22_UPC Calc\'!A{fmc_first}:A{fmc_last},\'22_UPC Calc\'!N{fmc_first}:N{fmc_last},""))',
        )
        calc(ws, r, 6, f'=IF(OR(NOT(ISNUMBER(D{r})),NOT(ISNUMBER(E{r}))),"",D{r}*E{r})')
        calc(
            ws,
            r,
            7,
            f'=IF(OR(A{r}="",J{r}="N/A"),"",XLOOKUP(A{r},\'17_Quantity Calc\'!A{rf}:A{rl},\'17_Quantity Calc\'!O{rf}:O{rl},""))',
        )
        calc(ws, r, 8, f'=IF(OR(NOT(ISNUMBER(G{r})),NOT(ISNUMBER(E{r}))),"",G{r}*E{r})')
        calc(
            ws,
            r,
            9,
            f'=IF(A{r}="","",IF(J{r}="N/A","N/A",'
            f'IF(OR(NOT(ISNUMBER(F{r})),NOT(ISNUMBER(H{r}))),"INVALID","OK")))',
        )
    # header for scope helper
    ws.cell(row=3, column=10, value="Qty Validation")
    ws.cell(row=3, column=10).font = FONT_HEADER
    ws.cell(row=3, column=10).fill = FILL_HEADER
    sold_first, sold_last = 4, 3 + OP_CAP

    # Table B — M1 headline reconciliation
    ws.cell(row=sold_last + 3, column=1, value="Table B — Period COGS Reconciliation (M1 headline + identities)").font = FONT_SECTION
    hdr = sold_last + 4
    for c, h in enumerate(["Metric", "Amount CAD", "Notes"], 1):
        ws.cell(row=hdr, column=c, value=h)
    style_header(ws, hdr, 3)

    unalloc_pay = dl["unalloc_payroll_cell"]
    rows = [
        (
            "Sold-product manufacturing cost",
            f'=SUMIFS(F{sold_first}:F{sold_last},I{sold_first}:I{sold_last},"OK",C{sold_first}:C{sold_last},{cal_cell(0)})',
            "Σ approved × forecast cost/sellable (M1)",
        ),
        (
            "Unsold FG disposal",
            f'=SUMIFS(H{sold_first}:H{sold_last},I{sold_first}:I{sold_last},"OK",C{sold_first}:C{sold_last},{cal_cell(0)})',
            "Same-day disposal (M1)",
        ),
        (
            "Unallocated fixed manufacturing OH",
            f"={oh['unalloc_m1_formula']}",
            "FOH incurred − allocated (M1 cost pools once)",
        ),
        (
            "Unabsorbed manufacturing cost (zero sellable)",
            f'=SUMIFS(\'22_UPC Calc\'!M{fmc_first}:M{fmc_last},\'22_UPC Calc\'!O{fmc_first}:O{fmc_last},"OK",'
            f'\'22_UPC Calc\'!G{fmc_first}:G{fmc_last},0,\'22_UPC Calc\'!D{fmc_first}:D{fmc_last},{cal_cell(0)})'
            f'+{unalloc_pay}',
            "UPC unabsorbed + unallocated payroll",
        ),
        (
            "Sale-stage packaging",
            f"={wc['sale_pack_by_month'][MONTHS[0]]}",
            "M1 sale-stage pack only",
        ),
        (
            "Total manufacturing cost incurred",
            f'=SUMIFS(\'22_UPC Calc\'!M{fmc_first}:M{fmc_last},\'22_UPC Calc\'!O{fmc_first}:O{fmc_last},"OK",'
            f'\'22_UPC Calc\'!D{fmc_first}:D{fmc_last},{cal_cell(0)})+{oh["unalloc_m1_formula"]}+{unalloc_pay}',
            "Product allocated mfg + unalloc FOH + unalloc payroll",
        ),
        (
            "Total COGS",
            f'=IF(OR(NOT(ISNUMBER(B{hdr+1})),NOT(ISNUMBER(B{hdr+2})),NOT(ISNUMBER(B{hdr+3})),'
            f'NOT(ISNUMBER(B{hdr+4})),NOT(ISNUMBER(B{hdr+5}))),"",'
            f'B{hdr+1}+B{hdr+2}+B{hdr+3}+B{hdr+4}+B{hdr+5})',
            "Sold + disposal + unalloc FOH + unabsorbed + sale pack",
        ),
        (
            "Draft Revenue",
            f"={rev['draft_cell']}",
            "Active OK sales lines",
        ),
        (
            "Validated Revenue",
            f"={rev['validated_cell']}",
            "Blank if NOT READY",
        ),
        (
            "Gross Profit (validated)",
            f'=IF(OR(NOT(ISNUMBER(B{hdr+9})),NOT(ISNUMBER(B{hdr+7}))),"",B{hdr+9}-B{hdr+7})',
            "Validated revenue − COGS",
        ),
        (
            "M2 Unallocated FOH (period expense)",
            f'={oh["unalloc_by_month"][MONTHS[1]]}',
            "Zero production still recognizes FOH once",
        ),
    ]
    for i, (lab, fml, note) in enumerate(rows):
        r = hdr + 1 + i
        meta(ws, r, 1, lab)
        calc(ws, r, 2, fml)
        meta(ws, r, 3, note)

    id_row = hdr + 1 + len(rows) + 2
    calc(
        ws,
        id_row,
        1,
        f'=IF(ABS((B{hdr+1}+B{hdr+2}+B{hdr+3}+B{hdr+4})-B{hdr+6})<=0.01,"PASS","FAIL")',
    )
    meta(
        ws,
        id_row,
        2,
        "Mfg identity: sold + disposal + unalloc FOH + unabsorbed = incurred",
    )
    calc(
        ws,
        id_row + 1,
        1,
        f'=IF(ABS(SUMIFS(D{sold_first}:D{sold_last},I{sold_first}:I{sold_last},"OK",C{sold_first}:C{sold_last},{cal_cell(0)})+'
        f'SUMIFS(G{sold_first}:G{sold_last},I{sold_first}:I{sold_last},"OK",C{sold_first}:C{sold_last},{cal_cell(0)})-'
        f'SUMIFS(\'22_UPC Calc\'!G{fmc_first}:G{fmc_last},\'22_UPC Calc\'!O{fmc_first}:O{fmc_last},"OK",'
        f'\'22_UPC Calc\'!G{fmc_first}:G{fmc_last},\">0\",\'22_UPC Calc\'!D{fmc_first}:D{fmc_last},{cal_cell(0)}))<=0.01,"PASS","FAIL")',
    )
    meta(ws, id_row + 1, 2, "Qty identity: sold + disposal = sellable (OK rows with sellable>0)")

    # Table B2 — Independent source-side manufacturing cost reconciliation (P0-4)
    # Source ≠ sum of allocated product costs alone; detects omit/duplicate vs disposition.
    src0 = id_row + 3
    ws.cell(
        row=src0,
        column=1,
        value="Table B2 — Independent Source-Side Manufacturing Cost Reconciliation",
    ).font = FONT_SECTION
    meta(ws, src0 + 1, 1, "Source: ingredient consume value")
    calc(ws, src0 + 1, 2, f"={wc['source_ingredient_cell']}")
    meta(ws, src0 + 2, 1, "Source: production packaging consume value")
    calc(ws, src0 + 2, 2, f"={wc['source_prod_pack_cell']}")
    meta(ws, src0 + 3, 1, "Source: incurred manufacturing payroll")
    calc(ws, src0 + 3, 2, f"={dl['payroll_total']}")
    meta(ws, src0 + 4, 1, "Source: incurred manufacturing OH (VOH+FOH)")
    calc(ws, src0 + 4, 2, f"={oh['total_oh_formula']}")
    meta(ws, src0 + 5, 1, "Source total incurred mfg")
    calc(
        ws,
        src0 + 5,
        2,
        f'=IF(OR(NOT(ISNUMBER(B{src0+1})),NOT(ISNUMBER(B{src0+2})),NOT(ISNUMBER(B{src0+3})),'
        f'NOT(ISNUMBER(B{src0+4}))),"",B{src0+1}+B{src0+2}+B{src0+3}+B{src0+4})',
    )
    meta(ws, src0 + 6, 1, "Disposition: sold + disposal + unalloc/unabsorbed + FG close (all months)")
    # FG close = 0 in Stage 2 MTO fixture; identity still holds
    calc(
        ws,
        src0 + 6,
        2,
        f'=SUMIFS(F{sold_first}:F{sold_last},I{sold_first}:I{sold_last},"OK")+'
        f'SUMIFS(H{sold_first}:H{sold_last},I{sold_first}:I{sold_last},"OK")+'
        f'SUMIFS(\'21_OH Calc\'!L{oh["oh_first"]}:L{oh["oh_last"]},\'21_OH Calc\'!N{oh["oh_first"]}:N{oh["oh_last"]},"OK")+'
        f'SUMIFS(\'21_OH Calc\'!M{oh["oh_first"]}:M{oh["oh_last"]},\'21_OH Calc\'!N{oh["oh_first"]}:N{oh["oh_last"]},"OK")+'
        f'SUMIFS(\'22_UPC Calc\'!M{fmc_first}:M{fmc_last},\'22_UPC Calc\'!O{fmc_first}:O{fmc_last},"OK",'
        f'\'22_UPC Calc\'!G{fmc_first}:G{fmc_last},0)+'
        f'{dl["unalloc_payroll_cell"]}+0',
    )
    meta(ws, src0 + 7, 1, "Independent source vs disposition recon")
    calc(
        ws,
        src0 + 7,
        2,
        f'=IF(OR(NOT(ISNUMBER(B{src0+5})),NOT(ISNUMBER(B{src0+6}))),"INVALID",'
        f'IF(ABS(B{src0+5}-B{src0+6})<=0.01,"PASS","FAIL"))',
    )
    meta(ws, src0 + 8, 1, "Allocated-path incurred (must not be sole definition; cross-check)")
    calc(
        ws,
        src0 + 8,
        2,
        f'=SUMIFS(\'22_UPC Calc\'!M{fmc_first}:M{fmc_last},\'22_UPC Calc\'!O{fmc_first}:O{fmc_last},"OK")+'
        f'SUMIFS(\'21_OH Calc\'!L{oh["oh_first"]}:L{oh["oh_last"]},\'21_OH Calc\'!N{oh["oh_first"]}:N{oh["oh_last"]},"OK")+'
        f'SUMIFS(\'21_OH Calc\'!M{oh["oh_first"]}:M{oh["oh_last"]},\'21_OH Calc\'!N{oh["oh_first"]}:N{oh["oh_last"]},"OK")+'
        f'{dl["unalloc_payroll_cell"]}',
    )
    meta(ws, src0 + 9, 1, "Source vs allocated-path (omit/duplicate detector)")
    calc(
        ws,
        src0 + 9,
        2,
        f'=IF(OR(NOT(ISNUMBER(B{src0+5})),NOT(ISNUMBER(B{src0+8}))),"INVALID",'
        f'IF(ABS(B{src0+5}-B{src0+8})<=0.01,"PASS","FAIL"))',
    )

    # Table C — Generic monthly COGS schedule (identical formulas for every month)
    m0 = src0 + 12
    ws.cell(row=m0, column=1, value="Table C — Monthly COGS Schedule (generic for all MONTHS)").font = FONT_SECTION
    mh = [
        "Forecast Month",
        "Draft Revenue",
        "Validated Revenue",
        "Incurred Mfg",
        "Sold Mfg",
        "Disposal",
        "Unalloc FOH",
        "Unabsorbed",
        "Sale Pack",
        "Total COGS",
        "Validation",
        "Bridge Sold Mfg (OK)",
        "Bridge Sale Pack (OK)",
        "Month Bridge Recon",
    ]
    for c, h in enumerate(mh, 1):
        ws.cell(row=m0 + 1, column=c, value=h)
    style_header(ws, m0 + 1, len(mh))

    # Unallocated payroll is M1 shifts in fixture; attribute to first month only via SUMIFS on shift month
    pay_f, pay_l = dl["pay_first"], dl["pay_last"]
    for i, month in enumerate(MONTHS):
        r = m0 + 2 + i
        link(ws, r, 1, f"={cal_cell(i)}")
        # Draft revenue month-filtered
        calc(
            ws,
            r,
            2,
            f"=XLOOKUP(A{r},'18_Revenue Calc'!A{rev['month_draft_first']}:A{rev['month_draft_first']+MONTH_CAP-1},"
            f"'18_Revenue Calc'!B{rev['month_draft_first']}:B{rev['month_draft_first']+MONTH_CAP-1},0)",
        )
        calc(
            ws,
            r,
            3,
            f'=IF({rev["ready_cell"]}="READY",B{r},"")',
        )
        month_unalloc_pay = (
            f'SUMIFS(\'20_DL Calc\'!T{pay_f}:T{pay_l},\'20_DL Calc\'!B{pay_f}:B{pay_l},A{r},'
            f'\'20_DL Calc\'!U{pay_f}:U{pay_l},"OK")+'
            f'SUMIFS(\'20_DL Calc\'!T{pay_f}:T{pay_l},\'20_DL Calc\'!B{pay_f}:B{pay_l},A{r},'
            f'\'20_DL Calc\'!U{pay_f}:U{pay_l},"INVALID")'
        )
        calc(
            ws,
            r,
            4,
            f'=SUMIFS(\'22_UPC Calc\'!M{fmc_first}:M{fmc_last},\'22_UPC Calc\'!O{fmc_first}:O{fmc_last},"OK",'
            f'\'22_UPC Calc\'!D{fmc_first}:D{fmc_last},A{r})+{oh["unalloc_row_template"].format(criteria="A"+str(r))}+({month_unalloc_pay})',
        )
        calc(
            ws,
            r,
            5,
            f'=SUMIFS(F{sold_first}:F{sold_last},I{sold_first}:I{sold_last},"OK",C{sold_first}:C{sold_last},A{r})',
        )
        calc(
            ws,
            r,
            6,
            f'=SUMIFS(H{sold_first}:H{sold_last},I{sold_first}:I{sold_last},"OK",C{sold_first}:C{sold_last},A{r})',
        )
        calc(ws, r, 7, f'={oh["unalloc_row_template"].format(criteria="A"+str(r))}')
        calc(
            ws,
            r,
            8,
            f'=SUMIFS(\'22_UPC Calc\'!M{fmc_first}:M{fmc_last},\'22_UPC Calc\'!O{fmc_first}:O{fmc_last},"OK",'
            f'\'22_UPC Calc\'!G{fmc_first}:G{fmc_last},0,\'22_UPC Calc\'!D{fmc_first}:D{fmc_last},A{r})'
            f'+({month_unalloc_pay})',
        )
        calc(ws, r, 9, f"={wc['sale_pack_by_month'][month]}")
        calc(
            ws,
            r,
            10,
            f'=IF(OR(NOT(ISNUMBER(E{r})),NOT(ISNUMBER(F{r})),NOT(ISNUMBER(G{r})),'
            f'NOT(ISNUMBER(H{r})),NOT(ISNUMBER(I{r}))),"",E{r}+F{r}+G{r}+H{r}+I{r})',
        )
        calc(
            ws,
            r,
            11,
            f'=IF(OR(NOT(ISNUMBER(D{r})),NOT(ISNUMBER(J{r}))),"INVALID","OK")',
        )

    # -------------------------------------------------------------------------
    # Table D — Sales-level COGS bridge (authoritative; no revenue-share)
    # Grain: Scenario × Forecast Month × Sales Plan ID × SKU Composition Line
    # Forecast UPC from OpKey (22/23) — NEVER Standard UPC.
    # -------------------------------------------------------------------------
    bridge0 = m0 + 2 + len(MONTHS) + 2
    ws.cell(
        row=bridge0,
        column=1,
        value=(
            f"Table D — Sales-Level COGS Bridge "
            f"(Scenario×Month×SalesPlan×Composition; capacity {EXP_CAP}; "
            f"Forecast UPC via OpKey — not Standard UPC; sale pack attributed once)"
        ),
    ).font = FONT_SECTION
    bh = [
        "Sales Plan ID",
        "Scenario ID",
        "Forecast Month",
        "Selling SKU",
        "Physical Product",
        "Composition Qty",
        "Approved Selling Qty",
        "Physical Units Consumed",
        "Supply Pool",
        "Activity ID",
        "Channel ID",
        "Operational Key",
        "Forecast UPC",
        "Sold-Product Mfg Cost",
        "Sale-Stage Pack Attributed",
        "Direct Sales Cost (Mfg+Pack)",
        "Validation",
        "Comp Slot",
        "Sales Line Active",
        "Revenue Line Status",
        "FOH per Sellable (allocated)",
        "Allocated FOH in Sold Mfg",
        "Truly Variable Mfg (excl alloc FOH)",
    ]
    for c, h in enumerate(bh, 1):
        ws.cell(row=bridge0 + 1, column=c, value=h)
    style_header(ws, bridge0 + 1, len(bh))

    COMP_KEY = "'04_Products'!$F$113:$F$152"
    COMP_PRD = "'04_Products'!$C$113:$C$152"
    COMP_QTY = "'04_Products'!$D$113:$D$152"
    COMP_SKU = "'04_Products'!$B$113:$B$152"
    OP_COMP = "'15_Operational Keys'!$F$4:$F$" + str(3 + OP_CAP)
    OP_ID = "'15_Operational Keys'!$A$4:$A$" + str(3 + OP_CAP)
    # Packaging composition on 04_Products starting row 156 (PK-*)
    # Sale pack unit cost = Qty per unit × issue rate from Table E for Sale stage
    re_f, re_l = wc["re_first"], wc["re_last"]

    for i in range(EXP_CAP):
        r = bridge0 + 2 + i
        sales_row = 4 + (i // COMP_SLOTS)
        slot = (i % COMP_SLOTS) + 1
        # Sales Plan ID only when composition slot exists for that SKU
        calc(
            ws,
            r,
            1,
            f'=IF(OR(\'09_Sales Plan\'!A{sales_row}="",\'09_Sales Plan\'!A{sales_row}=0),"",'
            f'IF(XLOOKUP(\'09_Sales Plan\'!G{sales_row}&"|"&{slot},{COMP_KEY},{COMP_SKU},"")'
            f'=\'09_Sales Plan\'!G{sales_row},\'09_Sales Plan\'!A{sales_row},""))',
        )
        calc(
            ws,
            r,
            5,
            f'=IF(A{r}="","",XLOOKUP(D{r}&"|"&{slot},{COMP_KEY},{COMP_PRD},""))',
        )
        calc(
            ws,
            r,
            6,
            f'=IF(A{r}="","",XLOOKUP(D{r}&"|"&{slot},{COMP_KEY},{COMP_QTY},""))',
        )
        calc(
            ws,
            r,
            8,
            f'=IF(OR(NOT(ISNUMBER(F{r})),NOT(ISNUMBER(G{r}))),"",F{r}*G{r})',
        )
        # OpKey = sales-line scenario|Month|Pool|Product with inheritance:
        # if sales scenario has Active OpKeys use them, else Base (not gated by 01!D5).
        _eff_ok_scen_br = (
            f'IF(COUNTIFS(\'15_Operational Keys\'!$B$4:$B${3+OP_CAP},B{r},'
            f'\'15_Operational Keys\'!$G$4:$G${3+OP_CAP},"Active")>0,B{r},"Base")'
        )
        calc(
            ws,
            r,
            12,
            f'=IF(OR(A{r}="",E{r}=""),"",'
            f'XLOOKUP({_eff_ok_scen_br}&"|"&C{r}&"|"&I{r}&"|"&E{r},{OP_COMP},{OP_ID},""))',
        )
        # Forecast UPC from 23 Table A (OpKey grain) — NEVER Standard UPC
        calc(
            ws,
            r,
            13,
            f'=IF(OR(A{r}="",L{r}=""),"",'
            f'XLOOKUP(L{r},A{sold_first}:A{sold_last},E{sold_first}:E{sold_last},""))',
        )
        calc(
            ws,
            r,
            14,
            f'=IF(OR(NOT(ISNUMBER(H{r})),NOT(ISNUMBER(M{r}))),"",H{r}*M{r})',
        )
        # Sale-stage pack attributed once:
        # unit pack rate = Extended/Qty from Table E (Sale stage); × physical units or selling qty.
        # SKU-level packs on slot 1 only; physical-product packs on matching product lines.
        calc(
            ws,
            r,
            15,
            f'=IF(A{r}="","",'
            f'IF(AND(ISNUMBER(H{r}),'
            f'SUMIFS(\'27_WC Calc\'!$F${re_f}:$F${re_l},\'27_WC Calc\'!$B${re_f}:$B${re_l},"Sale",'
            f'\'27_WC Calc\'!$D${re_f}:$D${re_l},E{r},\'27_WC Calc\'!$E${re_f}:$E${re_l},C{r},'
            f'\'27_WC Calc\'!$I${re_f}:$I${re_l},"OK")>0),'
            f'H{r}*SUMIFS(\'27_WC Calc\'!$H${re_f}:$H${re_l},\'27_WC Calc\'!$B${re_f}:$B${re_l},"Sale",'
            f'\'27_WC Calc\'!$D${re_f}:$D${re_l},E{r},\'27_WC Calc\'!$E${re_f}:$E${re_l},C{r},'
            f'\'27_WC Calc\'!$I${re_f}:$I${re_l},"OK")/'
            f'SUMIFS(\'27_WC Calc\'!$F${re_f}:$F${re_l},\'27_WC Calc\'!$B${re_f}:$B${re_l},"Sale",'
            f'\'27_WC Calc\'!$D${re_f}:$D${re_l},E{r},\'27_WC Calc\'!$E${re_f}:$E${re_l},C{r},'
            f'\'27_WC Calc\'!$I${re_f}:$I${re_l},"OK"),0)+'
            f'IF(AND({slot}=1,ISNUMBER(G{r}),'
            f'SUMIFS(\'27_WC Calc\'!$F${re_f}:$F${re_l},\'27_WC Calc\'!$B${re_f}:$B${re_l},"Sale",'
            f'\'27_WC Calc\'!$D${re_f}:$D${re_l},D{r},\'27_WC Calc\'!$E${re_f}:$E${re_l},C{r},'
            f'\'27_WC Calc\'!$I${re_f}:$I${re_l},"OK")>0),'
            f'G{r}*SUMIFS(\'27_WC Calc\'!$H${re_f}:$H${re_l},\'27_WC Calc\'!$B${re_f}:$B${re_l},"Sale",'
            f'\'27_WC Calc\'!$D${re_f}:$D${re_l},D{r},\'27_WC Calc\'!$E${re_f}:$E${re_l},C{r},'
            f'\'27_WC Calc\'!$I${re_f}:$I${re_l},"OK")/'
            f'SUMIFS(\'27_WC Calc\'!$F${re_f}:$F${re_l},\'27_WC Calc\'!$B${re_f}:$B${re_l},"Sale",'
            f'\'27_WC Calc\'!$D${re_f}:$D${re_l},D{r},\'27_WC Calc\'!$E${re_f}:$E${re_l},C{r},'
            f'\'27_WC Calc\'!$I${re_f}:$I${re_l},"OK"),0))',
        )
        calc(
            ws,
            r,
            16,
            f'=IF(OR(NOT(ISNUMBER(N{r})),NOT(ISNUMBER(O{r}))),"",N{r}+O{r})',
        )
        inp(ws, r, 18, slot)
        calc(
            ws,
            r,
            20,
            f'=IF(A{r}="","",XLOOKUP(A{r},\'18_Revenue Calc\'!A{rev["rev_first"]}:A{rev["rev_last"]},'
            f'\'18_Revenue Calc\'!P{rev["rev_first"]}:P{rev["rev_last"]},""))',
        )
        # Company FS Validation: Active Scenario scope only (prevents double-count in 29_P&L)
        calc(
            ws,
            r,
            17,
            f'=IF(A{r}="","",'
            f'IF(OR(LOWER(S{r})<>"active",T{r}="N/A"),"N/A",'
            f'IF(OR(T{r}<>"OK",L{r}="",NOT(ISNUMBER(M{r})),NOT(ISNUMBER(N{r})),'
            f'NOT(ISNUMBER(O{r})),NOT(ISNUMBER(W{r}))),"INVALID","OK")))',
        )
        # Comparison Status: Active sales + numeric costs — independent of 01!D5
        if i == 0:
            ws.cell(row=bridge0 + 1, column=24, value="Comparison Status")
            ws.cell(row=bridge0 + 1, column=24).font = FONT_HEADER
            ws.cell(row=bridge0 + 1, column=24).fill = FILL_HEADER
        calc(
            ws,
            r,
            24,
            f'=IF(A{r}="","",'
            f'IF(LOWER(S{r})<>"active","N/A",'
            f'IF(OR(L{r}="",NOT(ISNUMBER(M{r})),NOT(ISNUMBER(N{r})),'
            f'NOT(ISNUMBER(O{r})),NOT(ISNUMBER(W{r}))),"INVALID","OK")))',
        )
        # Allocated FOH/sellable from 22_UPC (Forecast FOH / sellable) — for CM behaviour
        calc(
            ws,
            r,
            21,
            f'=IF(OR(A{r}="",L{r}=""),"",'
            f'IF(OR(NOT(ISNUMBER(XLOOKUP(L{r},\'22_UPC Calc\'!A{fmc_first}:A{fmc_last},'
            f'\'22_UPC Calc\'!G{fmc_first}:G{fmc_last},""))),'
            f'XLOOKUP(L{r},\'22_UPC Calc\'!A{fmc_first}:A{fmc_last},'
            f'\'22_UPC Calc\'!G{fmc_first}:G{fmc_last},"")<=0),0,'
            f'N(XLOOKUP(L{r},\'22_UPC Calc\'!A{fmc_first}:A{fmc_last},'
            f'\'22_UPC Calc\'!K{fmc_first}:K{fmc_last},0))/'
            f'N(XLOOKUP(L{r},\'22_UPC Calc\'!A{fmc_first}:A{fmc_last},'
            f'\'22_UPC Calc\'!G{fmc_first}:G{fmc_last},0))))',
        )
        calc(
            ws,
            r,
            22,
            f'=IF(OR(NOT(ISNUMBER(H{r})),NOT(ISNUMBER(U{r}))),"",H{r}*U{r})',
        )
        calc(
            ws,
            r,
            23,
            f'=IF(OR(NOT(ISNUMBER(N{r})),NOT(ISNUMBER(V{r}))),"",N{r}-N(V{r}))',
        )

    bridge_first = bridge0 + 2
    bridge_last = bridge0 + 1 + EXP_CAP

    # Bridge recon snaps — M1 + monthly schedule cols + full-horizon + April financial
    # (bridge_first/last known). Month rows = m0+2 .. m0+1+len(MONTHS).
    snap_b = bridge_last + 2
    m_first = m0 + 2
    m_last = m0 + 1 + len(MONTHS)
    # Wire monthly bridge Σ + recon onto Table C cols L/M/N
    for i in range(len(MONTHS)):
        r = m_first + i
        calc(
            ws,
            r,
            12,
            f'=IF(A{r}="","",SUMIFS(N{bridge_first}:N{bridge_last},'
            f'Q{bridge_first}:Q{bridge_last},"OK",C{bridge_first}:C{bridge_last},A{r}))',
        )
        calc(
            ws,
            r,
            13,
            f'=IF(A{r}="","",SUMIFS(O{bridge_first}:O{bridge_last},'
            f'Q{bridge_first}:Q{bridge_last},"OK",C{bridge_first}:C{bridge_last},A{r}))',
        )
        calc(
            ws,
            r,
            14,
            f'=IF(A{r}="","",IF(OR(NOT(ISNUMBER(E{r})),NOT(ISNUMBER(I{r})),'
            f'NOT(ISNUMBER(L{r})),NOT(ISNUMBER(M{r}))),"INVALID",'
            f'IF(AND(ABS(N(L{r})-N(E{r}))<=0.02,ABS(N(M{r})-N(I{r}))<=0.02),"PASS","FAIL")))',
        )

    m1 = "'01_Assumptions'!$G$40"
    apr = "'01_Assumptions'!$G$43"  # month 4 = April when start=2026-01
    meta(ws, snap_b, 1, "Bridge Σ Sold Mfg (OK, M1)")
    calc(
        ws,
        snap_b,
        2,
        f'=SUMIFS(N{bridge_first}:N{bridge_last},Q{bridge_first}:Q{bridge_last},"OK",'
        f'C{bridge_first}:C{bridge_last},{m1})',
    )
    meta(ws, snap_b + 1, 1, "Bridge Σ Sale Pack (OK, M1)")
    calc(
        ws,
        snap_b + 1,
        2,
        f'=SUMIFS(O{bridge_first}:O{bridge_last},Q{bridge_first}:Q{bridge_last},"OK",'
        f'C{bridge_first}:C{bridge_last},{m1})',
    )
    meta(ws, snap_b + 2, 1, "Bridge Σ Direct Sales Cost (OK, M1)")
    calc(
        ws,
        snap_b + 2,
        2,
        f'=SUMIFS(P{bridge_first}:P{bridge_last},Q{bridge_first}:Q{bridge_last},"OK",'
        f'C{bridge_first}:C{bridge_last},{m1})',
    )
    meta(ws, snap_b + 3, 1, "Bridge vs Company Sold Mfg recon (M1)")
    calc(
        ws,
        snap_b + 3,
        2,
        f'=IF(ABS(N(B{snap_b})-N(B{hdr+1}))<=0.02,"PASS","FAIL")',
    )
    meta(ws, snap_b + 4, 1, "Bridge vs Company Sale Pack recon (M1)")
    calc(
        ws,
        snap_b + 4,
        2,
        f'=IF(ABS(N(B{snap_b+1})-N(B{hdr+5}))<=0.02,"PASS","FAIL")',
    )
    meta(ws, snap_b + 5, 1, "Company COGS recon incl unabsorbed (M1)")
    calc(
        ws,
        snap_b + 5,
        2,
        f'=IF(OR(NOT(ISNUMBER(B{hdr+1})),NOT(ISNUMBER(B{hdr+2})),NOT(ISNUMBER(B{hdr+3})),'
        f'NOT(ISNUMBER(B{hdr+4})),NOT(ISNUMBER(B{hdr+5})),NOT(ISNUMBER(B{hdr+7}))),"",'
        f'IF(ABS((B{hdr+1}+B{hdr+2}+B{hdr+3}+B{hdr+4}+B{hdr+5})-B{hdr+7})<=0.02,"PASS","FAIL"))',
    )
    # Full-horizon bridge vs Σ monthly company
    meta(ws, snap_b + 6, 1, "Bridge Σ Sold Mfg (OK, full horizon)")
    calc(
        ws,
        snap_b + 6,
        2,
        f'=SUMIFS(N{bridge_first}:N{bridge_last},Q{bridge_first}:Q{bridge_last},"OK")',
    )
    meta(ws, snap_b + 7, 1, "Company Σ Sold Mfg (monthly schedule)")
    calc(ws, snap_b + 7, 2, f"=SUMIF(A{m_first}:A{m_last},\"<>\",E{m_first}:E{m_last})")
    meta(ws, snap_b + 8, 1, "Bridge vs Company Sold Mfg recon (full horizon)")
    calc(
        ws,
        snap_b + 8,
        2,
        f'=IF(ABS(N(B{snap_b+6})-N(B{snap_b+7}))<=0.02,"PASS","FAIL")',
    )
    meta(ws, snap_b + 9, 1, "Bridge Σ Sale Pack (OK, full horizon)")
    calc(
        ws,
        snap_b + 9,
        2,
        f'=SUMIFS(O{bridge_first}:O{bridge_last},Q{bridge_first}:Q{bridge_last},"OK")',
    )
    meta(ws, snap_b + 10, 1, "Company Σ Sale Pack (monthly schedule)")
    calc(ws, snap_b + 10, 2, f"=SUMIF(A{m_first}:A{m_last},\"<>\",I{m_first}:I{m_last})")
    meta(ws, snap_b + 11, 1, "Bridge vs Company Sale Pack recon (full horizon)")
    calc(
        ws,
        snap_b + 11,
        2,
        f'=IF(ABS(N(B{snap_b+9})-N(B{snap_b+10}))<=0.02,"PASS","FAIL")',
    )
    # April financial recon (month-4 calendar key) — not mere sales presence
    meta(ws, snap_b + 12, 1, "April month bridge recon (financial)")
    calc(
        ws,
        snap_b + 12,
        2,
        f'=IFERROR(INDEX(N{m_first}:N{m_last},MATCH({apr},A{m_first}:A{m_last},0)),"N/A")',
    )
    meta(ws, snap_b + 13, 1, "April company Total COGS (financial)")
    calc(
        ws,
        snap_b + 13,
        2,
        f'=IFERROR(INDEX(J{m_first}:J{m_last},MATCH({apr},A{m_first}:A{m_last},0)),"")',
    )
    meta(ws, snap_b + 14, 1, "April Base sales qty (financial nonzero)")
    calc(
        ws,
        snap_b + 14,
        2,
        "=SUMIFS('09_Sales Plan'!$I$4:$I$803,'09_Sales Plan'!$M$4:$M$803,\"Active\","
        "'09_Sales Plan'!$L$4:$L$803,\"Base\",'09_Sales Plan'!$B$4:$B$803,'01_Assumptions'!$G$43)",
    )
    # Fixture regression only — must NOT feed Production/operational readiness (B4096)
    meta(ws, snap_b + 15, 1, "REGRESSION ONLY: April financial present (not readiness)")
    calc(
        ws,
        snap_b + 15,
        2,
        f'=IF(OR(B{snap_b+12}="N/A",B{snap_b+12}="FAIL",NOT(ISNUMBER(B{snap_b+13})),'
        f'N(B{snap_b+14})<=0),"FAIL","PASS")',
    )
    meta(ws, snap_b + 16, 1, "Any monthly bridge recon FAIL or INVALID")
    calc(
        ws,
        snap_b + 16,
        2,
        f'=IF(OR(COUNTIF(N{m_first}:N{m_last},"FAIL")>0,'
        f'COUNTIF(N{m_first}:N{m_last},"INVALID")>0),"FAIL","PASS")',
    )
    # Analytical readiness = recon failures only (exclude April fixture snap_b+15)
    meta(ws, snap_b + 17, 1, "COGS recon analytical readiness")
    calc(
        ws,
        snap_b + 17,
        2,
        f'=IF(OR(B{snap_b+3}="FAIL",B{snap_b+4}="FAIL",B{snap_b+5}="FAIL",'
        f'B{snap_b+8}="FAIL",B{snap_b+11}="FAIL",'
        f'B{snap_b+16}="FAIL",N(B{snap_b+20})>0),"INVALID","OK")',
    )
    meta(ws, snap_b + 18, 1, "Bridge Σ Truly Variable Mfg (OK, M1)")
    calc(
        ws,
        snap_b + 18,
        2,
        f'=SUMIFS(W{bridge_first}:W{bridge_last},Q{bridge_first}:Q{bridge_last},"OK",'
        f'C{bridge_first}:C{bridge_last},{m1})',
    )
    meta(ws, snap_b + 19, 1, "Bridge Σ Allocated FOH in Sold (OK, M1)")
    calc(
        ws,
        snap_b + 19,
        2,
        f'=SUMIFS(V{bridge_first}:V{bridge_last},Q{bridge_first}:Q{bridge_last},"OK",'
        f'C{bridge_first}:C{bridge_last},{m1})',
    )
    meta(ws, snap_b + 20, 1, "Bridge INVALID in-scope count (M1)")
    calc(
        ws,
        snap_b + 20,
        2,
        f'=COUNTIFS(Q{bridge_first}:Q{bridge_last},"INVALID",'
        f'C{bridge_first}:C{bridge_last},{m1})',
    )


    autosize(ws)
    return {
        "fmc_first": fmc_first,
        "fmc_last": fmc_last,
        "cogs_total_row": hdr + 7,
        "gp_row": hdr + 10,
        "validated_rev_row": hdr + 9,
        "sold_mfg_row": hdr + 1,
        "disposal_row": hdr + 2,
        "unalloc_row": hdr + 3,
        "unabsorbed_row": hdr + 4,
        "sale_pack_row": hdr + 5,
        "incurred_row": hdr + 6,
        "m2_foh_row": hdr + 11,
        "mfg_id_row": id_row,
        "source_recon_cell": f"'23_COGS Calc'!B{src0+7}",
        "source_vs_alloc_cell": f"'23_COGS Calc'!B{src0+9}",
        "source_total_cell": f"'23_COGS Calc'!B{src0+5}",
        "monthly_first": m0 + 2,
        "monthly_last": m0 + 1 + len(MONTHS),
        "bridge_first": bridge_first,
        "bridge_last": bridge_last,
        "bridge_sold_mfg_cell": f"'23_COGS Calc'!B{snap_b}",
        "bridge_sale_pack_cell": f"'23_COGS Calc'!B{snap_b+1}",
        "bridge_direct_cell": f"'23_COGS Calc'!B{snap_b+2}",
        "bridge_sold_recon_cell": f"'23_COGS Calc'!B{snap_b+3}",
        "bridge_pack_recon_cell": f"'23_COGS Calc'!B{snap_b+4}",
        "bridge_var_mfg_cell": f"'23_COGS Calc'!B{snap_b+18}",
        "bridge_alloc_foh_cell": f"'23_COGS Calc'!B{snap_b+19}",
        "bridge_invalid_count_cell": f"'23_COGS Calc'!B{snap_b+20}",
        "cogs_recon_ready_cell": f"'23_COGS Calc'!B{snap_b+17}",
        "april_financial_recon_cell": f"'23_COGS Calc'!B{snap_b+15}",
        "horizon_sold_recon_cell": f"'23_COGS Calc'!B{snap_b+8}",
        "monthly_recon_fail_cell": f"'23_COGS Calc'!B{snap_b+16}",
    }


def extend_model_checks(wb, qty, wc, rev=None, dl=None, cogs=None, fs=None, debt=None, capex=None, openings=None, wcx=None, tax=None, opex=None):
    ws = wb["36_Model Checks"]
    start = ws.max_row + 2
    ws.cell(
        row=start,
        column=1,
        value="Stage 2/3 Coverage / Feasibility / Inventory / Grain / FS Readiness (Stage3 Final v1.3)",
    ).font = FONT_SECTION
    headers = ["Check ID", "Category", "Description", "Result", "Expected", "Status", "Severity", "Month", "Scope"]
    for c, h in enumerate(headers, 1):
        ws.cell(row=start + 1, column=c, value=h)
    style_header(ws, start + 1, len(headers))
    # Scope: OPERATIONAL (forecast gate) | SCHEDULE (fin schedule integrity) | FS (final statements/recons)
    # Month: blank = global (applies to every month); else exact month label

    # Sparse overflow via COUNTIFS text pattern (no brittle SUMPRODUCT/LEN array)
    # Full-range overflow: any Active ID with row index beyond CALC capacity
    sales_last = 3 + DATA_SALES_TARGET
    prod_last = 3 + DATA_PROD_TARGET
    shift_last = 3 + DATA_SHIFT_TARGET
    purch_last = 3 + DATA_PURCH_TARGET
    op_last = 3 + DATA_OPKEY_TARGET
    opex_last = 3 + DATA_OPEX_TARGET
    capex_last = 3 + 100
    loan_last = 3 + 30
    checks = [
        (
            "S2-COV-SALES",
            "Coverage",
            "Sales DATA IDs within CALC capacity (sparse overflow)",
            # COUNTA on ID overflow (formulas 1.3.4 COUNTIFS "?*" false-positives on empty)
            f'=IF(OR(COUNTIFS(\'09_Sales Plan\'!$A$4:$A${sales_last},"<>",\'09_Sales Plan\'!$M$4:$M${sales_last},"Active")>{SALES_CAP},COUNTIFS(\'09_Sales Plan\'!$A${4+SALES_CAP}:$A${sales_last},"<>",\'09_Sales Plan\'!$M${4+SALES_CAP}:$M${sales_last},"Active")>0),"FAIL","PASS")',
            "PASS",
            "CRITICAL",
        ),
        (
            "S5B-COV-SALES-ELIGIBLE",
            "Coverage",
            "Sales expansion capacity covers SALES_CAP×COMP_SLOTS (eligible=processed authority)",
            f'=IF(AND({EXP_CAP}>={SALES_CAP}*{COMP_SLOTS},COUNTIFS(\'09_Sales Plan\'!$A$4:$A${3+SALES_CAP},"<>",\'09_Sales Plan\'!$M$4:$M${3+SALES_CAP},"Active")<={SALES_CAP}),"PASS","FAIL")',
            "PASS",
            "CRITICAL",
        ),
        (
            "S2-COV-PROD",
            "Coverage",
            "Production DATA IDs within CALC capacity (sparse overflow)",
            f'=IF(OR(COUNTIFS(\'10_Production Plan\'!$A$4:$A${prod_last},"<>",\'10_Production Plan\'!$H$4:$H${prod_last},"Active")>{PROD_CAP},COUNTIFS(\'10_Production Plan\'!$A${4+PROD_CAP}:$A${prod_last},"<>",\'10_Production Plan\'!$H${4+PROD_CAP}:$H${prod_last},"Active")>0),"FAIL","PASS")',
            "PASS",
            "CRITICAL",
        ),
        (
            "S2-COV-SHIFT",
            "Coverage",
            "Shift DATA IDs within CALC capacity (sparse overflow)",
            f'=IF(OR(COUNTIFS(\'11_Shift Plan\'!$A$4:$A${shift_last},"<>",\'11_Shift Plan\'!$M$4:$M${shift_last},"Active")>{SHIFT_CAP},COUNTIFS(\'11_Shift Plan\'!$A${4+SHIFT_CAP}:$A${shift_last},"<>",\'11_Shift Plan\'!$M${4+SHIFT_CAP}:$M${shift_last},"Active")>0),"FAIL","PASS")',
            "PASS",
            "CRITICAL",
        ),
        (
            "S2-COV-PURCH",
            "Coverage",
            "Purchase DATA IDs within CALC capacity (sparse overflow)",
            f'=IF(OR(COUNTIFS(\'12_Purchase Plan\'!$A$4:$A${purch_last},"<>",\'12_Purchase Plan\'!$E$4:$E${purch_last},"Active")>{PURCH_CAP},COUNTIFS(\'12_Purchase Plan\'!$A${4+PURCH_CAP}:$A${purch_last},"<>",\'12_Purchase Plan\'!$E${4+PURCH_CAP}:$E${purch_last},"Active")>0),"FAIL","PASS")',
            "PASS",
            "CRITICAL",
        ),
        (
            "S5B-HORIZON-VALID",
            "Horizon",
            "D28/D29 calendar inputs valid",
            '=IF(AND(\'01_Assumptions\'!D33="OK",\'01_Assumptions\'!D34="OK"),"PASS","FAIL")',
            "PASS",
            "CRITICAL",
        ),
        (
            "S5B-OUT-OF-HORIZON-SALES",
            "Horizon",
            "No Active sales plans outside calendar months (full DATA)",
            f'=IF(SUMPRODUCT((\'09_Sales Plan\'!$M$4:$M${sales_last}="Active")*'
            f'(\'09_Sales Plan\'!$B$4:$B${sales_last}<>"")*'
            f'(COUNTIF(\'01_Assumptions\'!$G${CAL_ROW0}:$G${CAL_ROW0+MONTH_CAP-1},'
            f'\'09_Sales Plan\'!$B$4:$B${sales_last})=0))>0,"FAIL","PASS")',
            "PASS",
            "CRITICAL",
        ),
        (
            "S5B-OUT-OF-HORIZON-PROD",
            "Horizon",
            "No Active production plans outside calendar months (full DATA)",
            f'=IF(SUMPRODUCT((\'10_Production Plan\'!$H$4:$H${prod_last}="Active")*'
            f'(\'10_Production Plan\'!$B$4:$B${prod_last}<>"")*'
            f'(COUNTIF(\'01_Assumptions\'!$G${CAL_ROW0}:$G${CAL_ROW0+MONTH_CAP-1},'
            f'\'10_Production Plan\'!$B$4:$B${prod_last})=0))>0,"FAIL","PASS")',
            "PASS",
            "CRITICAL",
        ),
        (
            "S5B-OUT-OF-HORIZON-SHIFT",
            "Horizon",
            "No Active shift plans outside calendar months (full DATA)",
            f'=IF(SUMPRODUCT((\'11_Shift Plan\'!$M$4:$M${shift_last}="Active")*'
            f'(\'11_Shift Plan\'!$B$4:$B${shift_last}<>"")*'
            f'(COUNTIF(\'01_Assumptions\'!$G${CAL_ROW0}:$G${CAL_ROW0+MONTH_CAP-1},'
            f'\'11_Shift Plan\'!$B$4:$B${shift_last})=0))>0,"FAIL","PASS")',
            "PASS",
            "CRITICAL",
        ),
        (
            "S5B-OUT-OF-HORIZON-PURCH",
            "Horizon",
            "No Active purchase plans outside calendar months (full DATA)",
            f'=IF(SUMPRODUCT((\'12_Purchase Plan\'!$E$4:$E${purch_last}="Active")*'
            f'(\'12_Purchase Plan\'!$B$4:$B${purch_last}<>"")*'
            f'(COUNTIF(\'01_Assumptions\'!$G${CAL_ROW0}:$G${CAL_ROW0+MONTH_CAP-1},'
            f'\'12_Purchase Plan\'!$B$4:$B${purch_last})=0))>0,"FAIL","PASS")',
            "PASS",
            "CRITICAL",
        ),
        (
            "S5B-OUT-OF-HORIZON-OPEX",
            "Horizon",
            "No Active OPEX plans outside calendar months (full DATA)",
            f'=IF(SUMPRODUCT((\'13_OPEX Plan\'!$J$4:$J${opex_last}="Active")*'
            f'(\'13_OPEX Plan\'!$D$4:$D${opex_last}<>"")*'
            f'(COUNTIF(\'01_Assumptions\'!$G${CAL_ROW0}:$G${CAL_ROW0+MONTH_CAP-1},'
            f'\'13_OPEX Plan\'!$D$4:$D${opex_last})=0))>0,"FAIL","PASS")',
            "PASS",
            "CRITICAL",
        ),
        (
            "S2-COV-OPKEY",
            "Coverage",
            "Operational key DATA IDs within capacity (sparse overflow)",
            f'=IF(OR(COUNTIFS(\'15_Operational Keys\'!$A$4:$A${op_last},"<>",\'15_Operational Keys\'!$G$4:$G${op_last},"Active")>{OP_CAP},COUNTIFS(\'15_Operational Keys\'!$A${4+OP_CAP}:$A${op_last},"<>",\'15_Operational Keys\'!$G${4+OP_CAP}:$G${op_last},"Active")>0),"FAIL","PASS")',
            "PASS",
            "CRITICAL",
        ),
        (
            "S3-COV-OPEX",
            "Coverage",
            "OPEX Plan IDs within CALC capacity",
            f'=IF(OR(COUNTIFS(\'13_OPEX Plan\'!$A$4:$A${opex_last},"<>",\'13_OPEX Plan\'!$J$4:$J${opex_last},"Active")>{OPEX_PLAN_CAP},COUNTIFS(\'13_OPEX Plan\'!$A${4+OPEX_PLAN_CAP}:$A${opex_last},"<>",\'13_OPEX Plan\'!$J${4+OPEX_PLAN_CAP}:$J${opex_last},"Active")>0),"FAIL","PASS")',
            "PASS",
            "CRITICAL",
        ),
        (
            "S3-COV-CAPEX",
            "Coverage",
            "CAPEX Plan IDs within CALC capacity",
            f'=IF(COUNTIFS(\'14_CAPEX Plan\'!$A$4:$A${capex_last},"<>",\'14_CAPEX Plan\'!$N$4:$N${capex_last},"Active")>{ASSET_CAP},"FAIL","PASS")',
            "PASS",
            "CRITICAL",
        ),
        (
            "S3-COV-LOAN",
            "Coverage",
            "Financing Plan loan IDs within CALC capacity",
            f'=IF(COUNTIFS(\'15F_Financing Plan\'!$A$4:$A${loan_last},"<>",\'15F_Financing Plan\'!$M$4:$M${loan_last},"Active")>{LOAN_CAP},"FAIL","PASS")',
            "PASS",
            "CRITICAL",
        ),
        (
            "S2-COV-DEMAND",
            "Coverage",
            "Demand keys present in operational register",
            f'={qty["demand_cov_cell"]}',
            "PASS",
            "CRITICAL",
        ),
        (
            "S2-COV-COMP",
            "Coverage",
            "Composition slots ≤4 per SKU (overflow FAIL)",
            f'={qty["comp_overflow_cell"]}',
            "PASS",
            "CRITICAL",
        ),
        (
            "S2-DUP-OPKEY",
            "Coverage",
            "No duplicate operational composite keys",
            f'={qty["dup_opkey_cell"]}',
            "PASS",
            "CRITICAL",
        ),
        (
            "S2-FEAS",
            "Feasibility",
            "No FAIL on operational reconciliation",
            f'={qty["feasibility_cell"]}',
            "PASS",
            "CRITICAL",
        ),
        (
            "S5B-RECON-TO-READY",
            "Feasibility",
            "Operational recon FAIL blocks readiness",
            f'={qty["feasibility_cell"]}',
            "PASS",
            "CRITICAL",
        ),
        (
            "S2-RECON-INVALID",
            "Feasibility",
            "No INVALID operational recon rows",
            f'={qty["recon_invalid_cell"]}',
            "PASS",
            "CRITICAL",
        ),
        (
            "S2-INV",
            "Inventory",
            "No material shortage",
            f'={wc["shortage_cell"]}',
            "OK",
            "CRITICAL",
        ),
        (
            "S2-INV-READY",
            "Inventory",
            "Inventory readiness OK (issue rate / purchase txn)",
            f'={wc["readiness_cell"]}',
            "OK",
            "CRITICAL",
        ),
        (
            "S2-PURCH-TXN",
            "Inventory",
            "Purchase transaction valuation OK (no silent MUC)",
            f'={wc["purchase_valid_cell"]}',
            "PASS",
            "CRITICAL",
        ),
    ]
    if rev is not None:
        checks.append(
            (
                "S2-SALES-VALID",
                "Revenue",
                "No INVALID active sales lines",
                f'={rev["sales_invalid_cell"]}',
                "PASS",
                "CRITICAL",
            )
        )
    if dl is not None:
        checks.append(
            (
                "S2-PAYROLL-ALLOC",
                "Payroll",
                "No INVALID/incomplete payroll allocation",
                f'={dl["payroll_invalid_cell"]}',
                "PASS",
                "CRITICAL",
            )
        )
        checks.append(
            (
                "S2-PAYROLL-ID",
                "Payroll",
                "Payroll identity alloc+unalloc = loaded",
                f'={dl["payroll_id_cell"]}',
                "PASS",
                "CRITICAL",
            )
        )
    if cogs is not None:
        checks.append(
            (
                "S2-MFG-ID",
                "Recon",
                "Mfg identity sold+disposal+unalloc+unabsorbed=incurred",
                f"='23_COGS Calc'!A{cogs['mfg_id_row']}",
                "PASS",
                "CRITICAL",
            )
        )
        checks.append(
            (
                "S2-SRC-RECON",
                "Recon",
                "Independent source vs disposition manufacturing recon",
                f"={cogs['source_recon_cell']}",
                "PASS",
                "CRITICAL",
            )
        )
        checks.append(
            (
                "S2-SRC-ALLOC",
                "Recon",
                "Source vs allocated-path omit/duplicate detector",
                f"={cogs['source_vs_alloc_cell']}",
                "PASS",
                "CRITICAL",
            )
        )
    if openings is not None and fs is not None:
        checks.append(
            (
                "S3-OPEN-BS",
                "Opening",
                "Opening balance sheet identity (no equity plug)",
                f'={fs["opening_bs_status_cell"]}',
                "PASS",
                "CRITICAL",
            )
        )
    if fs is not None:
        for i, month in enumerate(MONTHS):
            checks.append(
                (
                    f"S3-BS-BAL-{month}",
                    "Financial",
                    f"Balance sheet balances {month}",
                    f'=IF(ABS(N({fs["bs_diff_by_month"][month]}))<=0.01,"PASS","FAIL")',
                    "PASS",
                    "CRITICAL",
                )
            )
    if debt is not None:
        for i, month in enumerate(MONTHS):
            checks.append(
                (
                    f"S3-DEBT-VALID-{month}",
                    "Debt",
                    f"Debt schedule valid {month} (no negative principal)",
                    f'=IF({debt["debt_valid_by_month"][month]}="OK","PASS","FAIL")',
                    "PASS",
                    "CRITICAL",
                )
            )
    if capex is not None:
        checks.append(
            (
                "S3-CAPEX-VALID",
                "CAPEX",
                "CAPEX validations OK (cost/life/residual/usage)",
                f'=IF(COUNTIF(\'25_CAPEX Calc\'!Y4:Y{capex["detail_last"]},"INVALID")>0,"FAIL","PASS")',
                "PASS",
                "CRITICAL",
            )
        )

    # Normalize checks to 9-tuples: cid, cat, desc, result, expected, sev, month, scope
    # Existing tuples are 6-long → default month="" scope by category
    def _scope_for(cid, cat):
        c = str(cid)
        if c.startswith("S3-BS-") or c.startswith("S3-RECON") or c.startswith("S3-OPEN"):
            return "FS"
        if c.startswith("S3-DEBT") or c.startswith("S3-CAPEX") or c.startswith("S3-OPEX") or c.startswith("S3-AR") or c.startswith("S3-AP") or c.startswith("S3-TAX") or c.startswith("S3-INV-OPEN"):
            return "SCHEDULE"
        return "OPERATIONAL"

    norm = []
    for item in checks:
        if len(item) >= 8:
            norm.append(tuple(item)[:8])
        elif len(item) == 7:
            cid, cat, desc, result, expected, sev, month = item
            norm.append((cid, cat, desc, result, expected, sev, month, _scope_for(cid, cat)))
        else:
            cid, cat, desc, result, expected, sev = item[:6]
            norm.append((cid, cat, desc, result, expected, sev, "", _scope_for(cid, cat)))
    checks = norm

    # Extra schedule/FS checks for v1.3
    if wcx is not None:
        for i, month in enumerate(MONTHS):
            checks.append(
                (
                    f"S3-AR-VALID-{month}",
                    "AR",
                    f"AR settlement valid {month}",
                    f'=IF({wcx["ar_valid_by_month"][month]}="OK","PASS","FAIL")',
                    "PASS",
                    "CRITICAL",
                    month,
                    "SCHEDULE",
                )
            )
            checks.append(
                (
                    f"S3-AP-VALID-{month}",
                    "AP",
                    f"AP settlement valid {month}",
                    f'=IF({wcx["ap_valid_by_month"][month]}="OK","PASS","FAIL")',
                    "PASS",
                    "CRITICAL",
                    month,
                    "SCHEDULE",
                )
            )
    if opex is not None:
        for i, month in enumerate(MONTHS):
            checks.append(
                (
                    f"S3-OPEX-VALID-{month}",
                    "OPEX",
                    f"OPEX validations OK {month}",
                    f'=IF(\'24_OPEX Calc\'!I{opex["opex_first"]+i}="OK","PASS","FAIL")',
                    "PASS",
                    "CRITICAL",
                    month,
                    "SCHEDULE",
                )
            )
    if openings is not None and wcx is not None:
        detail = openings.get("inv_detail_sum_cell", openings.get("inv_open_cell", "0"))
        control = openings.get("inv_control_cell", openings.get("inv_open_cell", "0"))
        checks.append(
            (
                "S3-INV-OPEN-RECON",
                "Opening",
                "Opening inventory OA-INV control reconciles to material opening detail sum",
                f'=IF(OR(NOT(ISNUMBER({detail})),NOT(ISNUMBER({control})),'
                f'ABS(N({control})-N({detail}))>0.01),"FAIL","PASS")',
                "PASS",
                "CRITICAL",
                "",
                "SCHEDULE",
            )
        )
    # Independent monthly recons (beyond BS equality)
    if fs is not None and wcx is not None and debt is not None:
        for i, month in enumerate(MONTHS):
            checks.append(
                (
                    f"S3-RECON-AR-{month}",
                    "Recon",
                    f"AR BS = WC closing AR {month}",
                    f'=IF(ABS(N({fs["bs_ar_by_month"][month]})-N({wcx["ar_close_by_month"][month]}))<=0.01,"PASS","FAIL")',
                    "PASS",
                    "CRITICAL",
                    month,
                    "FS",
                )
            )
            checks.append(
                (
                    f"S3-RECON-CASH-{month}",
                    "Recon",
                    f"Cash BS = CF close {month}",
                    f'=IF(ABS(N({fs["bs_cash_by_month"][month]})-N(\'30_Cash Flow\'!{get_column_letter(2 + i)}20))<=0.01,"PASS","FAIL")',
                    "PASS",
                    "CRITICAL",
                    month,
                    "FS",
                )
            )
            checks.append(
                (
                    f"S3-RECON-DEBT-{month}",
                    "Recon",
                    f"Debt BS = Debt calc close {month}",
                    f'=IF(ABS(N({fs["bs_debt_by_month"][month]})-N({debt["debt_close_by_month"][month]}))<=0.01,"PASS","FAIL")',
                    "PASS",
                    "CRITICAL",
                    month,
                    "FS",
                )
            )

    # Rewrite debt monthly checks already added with month in ID — ensure month field set
    fixed = []
    for item in checks:
        cid, cat, desc, result, expected, sev, month, scope = item
        if not month:
            for m in MONTHS:
                if str(cid).endswith(m):
                    month = m
                    break
        fixed.append((cid, cat, desc, result, expected, sev, month, scope))
    checks = fixed

    # Contiguous by scope so revenue gate never references FS Status (avoids circularity)
    order = {"OPERATIONAL": 0, "SCHEDULE": 1, "FS": 2}
    checks.sort(key=lambda x: (order.get(x[7], 9), x[6] or "", x[0]))

    check_first = start + 2
    for i, (cid, cat, desc, result, expected, sev, month, scope) in enumerate(checks):
        r = start + 2 + i
        meta(ws, r, 1, cid)
        meta(ws, r, 2, cat)
        meta(ws, r, 3, desc)
        calc(ws, r, 4, result)
        meta(ws, r, 5, expected)
        calc(ws, r, 6, f'=IF(D{r}=E{r},"PASS","FAIL")')
        meta(ws, r, 7, sev)
        # Use explicit empty string for global month (not None) for COUNTIFS exact match
        inp(ws, r, 8, month if month else "")
        meta(ws, r, 9, scope)
    check_last = start + 1 + len(checks)

    # Contiguous scope ranges
    op_rows = [check_first + i for i, c in enumerate(checks) if c[7] == "OPERATIONAL"]
    sch_rows = [check_first + i for i, c in enumerate(checks) if c[7] == "SCHEDULE"]
    fs_rows = [check_first + i for i, c in enumerate(checks) if c[7] == "FS"]
    op_first, op_last = (op_rows[0], op_rows[-1]) if op_rows else (check_first, check_first - 1)
    sch_first, sch_last = (sch_rows[0], sch_rows[-1]) if sch_rows else (check_first, check_first - 1)
    # Schedule integrity helper column J: copy Status only for SCHEDULE rows (no FS deps in op gate)
    for i, (cid, cat, desc, result, expected, sev, month, scope) in enumerate(checks):
        r = check_first + i
        if scope == "SCHEDULE":
            calc(ws, r, 10, f"=F{r}")
        else:
            meta(ws, r, 10, "")

    ready_row = check_last + 3
    ws.cell(row=ready_row, column=1, value="Readiness Layers (Stage3 Final v1.3)").font = FONT_SECTION
    # Layer 1 — Operational only (contiguous); gates validated revenue — no FS/SCHEDULE refs
    meta(ws, ready_row + 1, 1, "Overall Readiness")
    if op_rows:
        calc(
            ws,
            ready_row + 1,
            2,
            f'=IF(COUNTIFS(G{op_first}:G{op_last},"CRITICAL",F{op_first}:F{op_last},"FAIL")>0,'
            f'"INVALID","OK")',
        )
    else:
        calc(ws, ready_row + 1, 2, '="OK"')
    # Layer 2 — Schedule integrity (contiguous schedule block only)
    meta(ws, ready_row + 2, 1, "Schedule Integrity")
    if sch_rows:
        calc(
            ws,
            ready_row + 2,
            2,
            f'=IF(COUNTIFS(G{sch_first}:G{sch_last},"CRITICAL",F{sch_first}:F{sch_last},"FAIL")>0,'
            f'"INVALID","OK")',
        )
    else:
        calc(ws, ready_row + 2, 2, '="OK"')
    # Layer 3 — Monthly FS readiness after statements.
    # Global criticals: use helper col K = FAIL if critical fail and month blank (computed without wildcards)
    # Write per-check GlobalFail flag in col K and MonthFail in col L for each month — too wide.
    # Instead: schedule+operational global (blank month) contiguous? Mix months.
    # Practical approach: Overall Financial uses all; Monthly uses SUMPRODUCT exact match.
    for i, month in enumerate(MONTHS):
        meta(ws, ready_row + 3 + i, 1, "Monthly FS Readiness")
        link(ws, ready_row + 3 + i, 3, f"={cal_cell(i)}")
        # Short-circuit on op/schedule so FS #VALUE! (blank validated rev) cannot poison monthly gate
        month_fs = ""
        if fs_rows:
            # Match month-tagged FS checks to calendar key (not hardcoded YYYY-MM)
            month_fs = (
                f'COUNTIFS(G{fs_rows[0]}:G{fs_rows[-1]},"CRITICAL",'
                f'F{fs_rows[0]}:F{fs_rows[-1]},"FAIL",'
                f'H{fs_rows[0]}:H{fs_rows[-1]},{cal_cell(i)})>0'
            )
        # Inactive / out-of-horizon months → blank (do not affect validated summaries)
        if month_fs:
            calc(
                ws,
                ready_row + 3 + i,
                2,
                f'=IF({cal_cell(i)}="","",'
                f'IF(AND(\'01_Assumptions\'!D31="PRODUCTION",'
                f'ISNUMBER(SEARCH("INCOMPLETE",\'01_Assumptions\'!D36&""))),"NOT READY",'
                f'IF(COUNTIFS(G{op_first}:G{op_last},"CRITICAL",F{op_first}:F{op_last},"FAIL")>0,'
                f'"NOT READY",'
                f'IF(COUNTIFS(G{sch_first}:G{sch_last},"CRITICAL",F{sch_first}:F{sch_last},"FAIL")>0,'
                f'"NOT READY",'
                f'IF({month_fs},"NOT READY","READY")))))',
            )
        else:
            calc(
                ws,
                ready_row + 3 + i,
                2,
                f'=IF({cal_cell(i)}="","",'
                f'IF(AND(\'01_Assumptions\'!D31="PRODUCTION",'
                f'ISNUMBER(SEARCH("INCOMPLETE",\'01_Assumptions\'!D36&""))),"NOT READY",'
                f'IF(COUNTIFS(G{op_first}:G{op_last},"CRITICAL",F{op_first}:F{op_last},"FAIL")>0,'
                f'"NOT READY",'
                f'IF(COUNTIFS(G{sch_first}:G{sch_last},"CRITICAL",F{sch_first}:F{sch_last},"FAIL")>0,'
                f'"NOT READY","READY"))))',
            )
    fs_row = ready_row + 3 + len(MONTHS)
    meta(ws, fs_row, 1, "Overall Financial Readiness")
    # D441 mirrors Production completeness (D36); B439 never READY when INCOMPLETE
    meta(ws, fs_row + 2, 1, "Production Completeness Gate (D36)")
    calc(ws, fs_row + 2, 4, "='01_Assumptions'!D36")  # D441 when fs_row≈439
    prod_gate = (
        "IF(AND('01_Assumptions'!D31=\"PRODUCTION\","
        "ISNUMBER(SEARCH(\"INCOMPLETE\",'01_Assumptions'!D36&\"\"))),"
        "\"NOT READY\","
    )
    if fs_rows:
        fs_formula = (
            f'={prod_gate}'
            f'IF(COUNTIFS(G{op_first}:G{op_last},"CRITICAL",F{op_first}:F{op_last},"FAIL")>0,'
            f'"NOT READY",'
            f'IF(COUNTIFS(G{sch_first}:G{sch_last},"CRITICAL",F{sch_first}:F{sch_last},"FAIL")>0,'
            f'"NOT READY",'
            f'IF(COUNTIFS(G{fs_rows[0]}:G{fs_rows[-1]},"CRITICAL",'
            f'F{fs_rows[0]}:F{fs_rows[-1]},"FAIL")>0,'
            f'"NOT READY","READY"))))'
        )
    else:
        fs_formula = (
            f'={prod_gate}'
            f'IF(COUNTIFS(G{op_first}:G{op_last},"CRITICAL",F{op_first}:F{op_last},"FAIL")>0,'
            f'"NOT READY",'
            f'IF(COUNTIFS(G{sch_first}:G{sch_last},"CRITICAL",F{sch_first}:F{sch_last},"FAIL")>0,'
            f'"NOT READY","READY")))'
        )
    calc(ws, fs_row, 2, fs_formula)
    return {
        "readiness_cell": f"'36_Model Checks'!B{ready_row+1}",
        "ready_row": ready_row + 1,
        "schedule_ready_cell": f"'36_Model Checks'!B{ready_row+2}",
        "fs_ready_cell": f"'36_Model Checks'!B{fs_row}",
        "check_first": check_first,
        "check_last": check_last,
        "monthly_fs_ready": {
            m: f"'36_Model Checks'!B{ready_row+3+i}" for i, m in enumerate(MONTHS)
        },
    }



def finalize_readiness(wb, rev, readiness_cell):
    """Patch revenue validated/ready gates to comprehensive readiness."""
    ws = wb["18_Revenue Calc"]
    snap = rev["snap_row"]
    calc(
        ws,
        snap + 2,
        2,
        f'=IF({readiness_cell}="OK",B{snap+1},"")',
    )
    calc(
        ws,
        snap + 4,
        2,
        f'=IF({readiness_cell}="OK","READY","NOT READY")',
    )


def add_tax_assumptions(wb):
    """Configurable tax rates on Assumptions (Fixture A zeros)."""
    ws = wb["01_Assumptions"]
    inp(ws, 20, 1, "ASM-TAX-SALES")
    inp(ws, 20, 2, "Tax")
    inp(ws, 20, 3, "Sales Tax Rate")
    inp(ws, 20, 4, 0)
    inp(ws, 21, 1, "ASM-TAX-INCOME")
    inp(ws, 21, 2, "Tax")
    inp(ws, 21, 3, "Income Tax Rate")
    inp(ws, 21, 4, 0)
    inp(ws, 22, 1, "ASM-TAX-REMIT")
    inp(ws, 22, 2, "Tax")
    inp(ws, 22, 3, "Sales Tax Remittance Lag Months")
    inp(ws, 22, 4, 0)
    inp(ws, 23, 1, "ASM-TAX-PURCH")
    inp(ws, 23, 2, "Tax")
    inp(ws, 23, 3, "Purchase Tax Rate")
    inp(ws, 23, 4, 0)
    inp(ws, 24, 1, "ASM-TAX-PURCH-REC")
    inp(ws, 24, 2, "Tax")
    inp(ws, 24, 3, "Purchase Tax Recoverable Share")
    inp(ws, 24, 4, 1)
    inp(ws, 25, 1, "ASM-TAX-INCOME-PAY-LAG")
    inp(ws, 25, 2, "Tax")
    inp(ws, 25, 3, "Income Tax Payment Lag Months")
    inp(ws, 25, 4, 0)
    inp(ws, 26, 1, "ASM-TAX-BASIS")
    inp(ws, 26, 2, "Tax")
    inp(ws, 26, 3, "Default Price Tax Basis")
    inp(ws, 26, 4, "Tax Exclusive")
    inp(ws, 27, 1, "ASM-MIN-CASH")
    inp(ws, 27, 2, "Liquidity")
    inp(ws, 27, 3, "Minimum Desired Cash")
    inp(ws, 27, 4, 500)
    inp(ws, 28, 1, "ASM-FORECAST-START")
    inp(ws, 28, 2, "Horizon")
    inp(ws, 28, 3, "Forecast Start Month")
    inp(ws, 28, 4, FORECAST_START)
    inp(ws, 29, 1, "ASM-HORIZON")
    inp(ws, 29, 2, "Horizon")
    inp(ws, 29, 3, "Forecast Horizon Months")
    inp(ws, 29, 4, HORIZON_MONTHS)
    inp(ws, 30, 1, "ASM-FYE")
    inp(ws, 30, 2, "Horizon")
    inp(ws, 30, 3, "Fiscal Year End Month")
    inp(ws, 30, 4, 12)
    inp(ws, 31, 1, "ASM-BUILD-MODE")
    inp(ws, 31, 2, "Classification")
    inp(ws, 31, 3, "Workbook Build Mode")
    inp(ws, 31, 4, BUILD_MODE)
    write_forecast_calendar(ws)
    # Confirmation gates for unverified DEMO defaults (D8 burden, D9 yield) — not silent OK
    inp(ws, 37, 1, "ASM-BURDEN-CONFIRM")
    inp(ws, 37, 2, "Labour")
    inp(ws, 37, 3, "Default Employer Burden Confirmed (Y/N)")
    inp(ws, 37, 4, "Y")  # DEMO fixture explicitly confirms ASM-005
    inp(ws, 38, 1, "ASM-YIELD-CONFIRM")
    inp(ws, 38, 2, "Yield")
    inp(ws, 38, 3, "Default Production Yield Confirmed (Y/N)")
    inp(ws, 38, 4, "Y")  # DEMO fixture explicitly confirms ASM-006
    meta(wb["01_Assumptions"], 36, 1, "Completeness (active-record + burden/yield confirm)")
    # Active-record checks only — no fixture-specific tax/min-cash cells in D36
    calc(
        wb["01_Assumptions"],
        36,
        4,
        f'=IF(OR('
        f'D37<>"Y",D38<>"Y",'
        f'COUNTIFS(\'10_Production Plan\'!$H$4:$H${3+PROD_CAP},"Active")=0,'
        f'COUNTIFS(\'09_Sales Plan\'!$M$4:$M${3+SALES_CAP},"Active")=0,'
        f'COUNTIFS(\'15_Operational Keys\'!$G$4:$G${3+OP_CAP},"Active")=0,'
        f'COUNTIFS(\'05_Labour\'!$E$4:$E$50,"Active")=0),'
        f'"INCOMPLETE","OK")',
    )
    # Active Scenario already at D5 (ASM-002); drives selected-scenario FS filters


def update_guide(wb):
    ws = wb["00_Guide"]
    ws["A1"] = (
        f"Atelier Mochi Reference Model V2 — Stage 5B {BUILD_MODE} v1.5.4 "
        "(Selected Scenario; 36-Month Horizon)"
    )
    ws["A1"].font = FONT_TITLE
    lines = [
        "",
        f"Workbook Version: Stage5B_{BUILD_MODE}_v1.5.4",
        "Prior: Stage5A_Final_v1.3. Simultaneous multi-scenario comparison DEFERRED to web (owner).",
        "35S_Scenario Engine DISABLED. One scenario via Active Scenario 01!D5 only.",
        "Shared masters + scenario overrides/inheritance retained (D-109).",
        "Horizon: Forecast Start + Horizon Months (default 36). FS months horizontal.",
        "Generic formulas use builder MONTHS list — not hardcoded Jan/Feb/Mar only.",
        "",
        "How to use:",
        "1. Set Active Scenario on 01_Assumptions!D5 (Base / Upside / Downside).",
        "2. Edit masters (02–08) and plans (09–15F).",
        "3. Check 36_Model Checks, then 29–31 FS and 32–34 analysis.",
        "4. Append DATA within capacity; Model Checks FAIL on exhaustion/sparse overflow.",
        "5. Edit 01!D28 (start YYYY-MM) and 01!D29 (1..36). Calendar G40:G75 is formula-driven — no Python rebuild. Dated plan rows do NOT auto-shift; out-of-horizon Active rows → Model Checks FAIL.",
        "",
        "Colour legend: INPUT #0000FF | LINK #008000 | CALC #000000",
        "Layers: DATA → CALC (17–28) → OUTPUT (29–36). No macros/circular/plugs.",
        f"Capacities: Sales/Prod/Shift/Purch {SALES_CAP}/{PROD_CAP}/{SHIFT_CAP}/{PURCH_CAP}; "
        f"OpKeys {OP_CAP}; Mat {MAT_CAP}; Assets {ASSET_CAP}; Loans {LOAN_CAP}; "
        f"OPEX {OPEX_PLAN_CAP}; Overflow {OVERFLOW_PAD}; Months {MONTH_CAP}.",
        "Debt maturity: contractual schedule → current/noncurrent; else N/A/INCOMPLETE.",
        "No dashboard. Do not merge to main without owner approval.",
    ]
    for i, line in enumerate(lines, start=2):
        ws.cell(row=i, column=1, value=line)
    for r in range(2 + len(lines), 45):
        ws.cell(row=r, column=1, value=None)

def build():
    import sys

    this = sys.modules[__name__]
    s3fs.attach(this)

    wb = load_workbook(SRC)
    patch_stage1_carryforward(wb)
    extend_masters_for_fixture_a(wb)
    add_tax_assumptions(wb)
    s3fs.add_cost_opex_master(wb)
    add_trading_terms(wb)
    s3fs.add_month_index_helper(wb)
    add_activities(wb)
    add_sales_plan(wb)
    add_production_plan(wb)
    add_shift_plan(wb)
    add_purchase_plan(wb)
    s3fs.add_opex_plan(wb)
    s3fs.add_capex_plan(wb)
    s3fs.add_financing_plan(wb)
    add_operational_keys(wb)
    openings = add_opening_balances(wb)
    qty = add_quantity_calc(wb)
    capex = s3fs.replace_capex_calc(wb, openings)
    dl = extend_dl_forecast(wb, qty)
    oh = extend_oh_forecast(wb, qty)
    s3fs.patch_oh_mfg_dep(wb, capex)
    wc = add_wc_and_packaging(wb, qty)
    rev = add_revenue_calc(wb, qty, wc["readiness_cell"])
    cogs = extend_forecast_upc_and_cogs(wb, qty, rev, dl, oh, wc)
    opex = s3fs.add_opex_calc(wb, capex, dl=dl)
    debt = s3fs.add_debt_calc(wb, openings)
    wcx = s3fs.extend_wc_ar_ap(wb, rev, openings, wc)
    tax = s3fs.add_tax_calc(wb, rev=rev, openings=openings, wcx=wcx)
    fs = s3fs.add_financial_statements(
        wb, cogs, opex, capex, debt, wcx, openings, dl, oh, tax=tax
    )
    ready = extend_model_checks(
        wb,
        qty,
        wc,
        rev=rev,
        dl=dl,
        cogs=cogs,
        fs=fs,
        debt=debt,
        capex=capex,
        openings=openings,
        wcx=wcx,
        tax=tax,
        opex=opex,
    )
    finalize_readiness(wb, rev, ready["readiness_cell"])
    rev["ready_cell"] = f"'18_Revenue Calc'!B{rev['ready_row']}"
    rev["validated_cell"] = f"'18_Revenue Calc'!B{rev['validated_row']}"
    s4an.attach(sys.modules[__name__])
    analysis = s4an.add_analysis_sheets(
        wb,
        cogs=cogs,
        rev=rev,
        opex=opex,
        debt=debt,
        wcx=wcx,
        fs=fs,
        tax=tax,
        dl=dl,
        ready=ready,
    )
    update_guide(wb)
    recolor_cross_sheet_links(wb)
    wire_dynamic_month_keys(wb)
    finalize_usability(wb)

    out_paths = [
        Path(
            "/agent/repos/mochi/reference-model/"
            "Atelier_Mochi_Reference_Model_V2_Stage5B_DEMO_v1.5.4.xlsx"
        ),
        Path(
            "/cursor/stores/bc-3c8878e9-fc31-40e3-a0a6-f0e1b3d92244/reference-model/"
            "Atelier_Mochi_Reference_Model_V2_Stage5B_DEMO_v1.5.4.xlsx"
        ),
        Path(
            "/cursor/stores/bc-3c8878e9-fc31-40e3-a0a6-f0e1b3d92244/artifacts/"
            "Atelier_Mochi_Reference_Model_V2_Stage5B_DEMO_v1.5.4.xlsx"
        ),
    ]
    primary = out_paths[0]
    primary.parent.mkdir(parents=True, exist_ok=True)
    wb.save(primary)
    print("Wrote", primary)
    for p in out_paths[1:]:
        p.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(primary, p)
        print("Wrote", p)
    return primary, cogs, qty, rev, dl, oh, wc, ready, capex, debt, wcx, fs, openings, tax, analysis



def make_production_workbook(demo_path: Path) -> Path:
    """Clone DEMO architecture; strip unconfirmed DEMO numeric assumptions/plans."""
    from copy import copy

    wb = load_workbook(demo_path)
    ws = wb["01_Assumptions"]
    ws["D31"] = "PRODUCTION"
    ws["D31"].font = FONT_INPUT
    # ASM-003 Classification must not remain DEMO — Production confirmed classification
    ws["D6"] = "PRODUCTION"
    ws["D6"].font = FONT_INPUT
    # Missing liquidity/tax assumptions → blank (INCOMPLETE), not silent DEMO zeros
    for addr in ("D20", "D21", "D22", "D23", "D24", "D25", "D27"):
        ws[addr] = None
        ws[addr].font = FONT_INPUT
    # Opening cash/capital — clear DEMO amounts (search by Account ID)
    w16 = wb["16_Opening Balances"]
    cash_cell = equity_cell = None
    for r in range(1, w16.max_row + 1):
        aid = w16.cell(r, 1).value
        if aid in ("OA-CASH", "OA-EQUITY"):
            w16.cell(r, 3).value = None
            w16.cell(r, 3).font = FONT_INPUT
            w16.cell(r, 6).value = "PRODUCTION — enter confirmed opening (was DEMO)"
            if aid == "OA-CASH":
                cash_cell = f"'16_Opening Balances'!C{r}"
            else:
                equity_cell = f"'16_Opening Balances'!C{r}"
    # Unverified DEMO defaults must be re-confirmed in Production
    for addr in ("D37", "D38"):
        ws[addr] = None
        ws[addr].font = FONT_INPUT
    ws["D8"] = None  # employer burden — missing ≠ confirmed zero
    ws["D8"].font = FONT_INPUT
    ws["D9"] = None  # production yield — missing ≠ confirmed default
    ws["D9"].font = FONT_INPUT
    meta(ws, 36, 1, "Completeness (burden/yield + tax/min cash; zero-sales/pre-opening OK)")
    # Keep burden/yield confirms; validate tax + min cash (missing≠confirmed zero).
    # Allow valid pre-opening and zero-sales forecasts (no Active sales/production required).
    calc(
        ws,
        36,
        4,
        f'=IF(OR(D37<>"Y",D38<>"Y",D8="",D9="",'
        f'D20="",D21="",D22="",D23="",D24="",D25="",D27=""),'
        f'"INCOMPLETE — confirm burden/yield + tax rates + min cash",'
        f'"OK")',
    )

    # Operating cost DEMO rates
    w6 = wb["06_Operating Costs"]
    for r in range(4, 20):
        cid = w6.cell(r, 1).value
        if cid in ("COST-FOH-KIT", "COST-OPEX", "COST-VOH-VAR"):
            w6.cell(r, 8).value = None  # Rate or Fixed Amount
            w6.cell(r, 8).font = FONT_INPUT
            if w6.cell(r, 10).value is not None or True:
                # Status column if present — leave Active structure but blank rate
                pass

    # Channel prices — clear DEMO unit prices / inactivate DEMO price rows
    if "04_Products" in wb.sheetnames:
        w4 = wb["04_Products"]
        # Heuristic: clear numeric price-like columns on rows tagged DEMO / Fixture
        for r in range(1, min(w4.max_row, 200) + 1):
            row_vals = [w4.cell(r, c).value for c in range(1, min(20, w4.max_column) + 1)]
            joined = " ".join(str(v) for v in row_vals if v is not None)
            if "DEMO" in joined or "Fixture" in joined or "Upside" in joined or "Downside" in joined:
                for c, v in enumerate(row_vals, 1):
                    if isinstance(v, (int, float)) and not isinstance(v, bool):
                        w4.cell(r, c).value = None
                        w4.cell(r, c).font = FONT_INPUT
                # Status → Inactive when column looks like Active
                for c, v in enumerate(row_vals, 1):
                    if v == "Active":
                        w4.cell(r, c).value = "Inactive"
                        w4.cell(r, c).font = FONT_INPUT

    # Labour wages — clear DEMO wage amounts
    if "05_Labour" in wb.sheetnames:
        w5 = wb["05_Labour"]
        for r in range(1, min(w5.max_row, 120) + 1):
            for c in range(1, min(12, w5.max_column) + 1):
                v = w5.cell(r, c).value
                if isinstance(v, (int, float)) and v not in (0, 1) and c > 2:
                    # only clear likely wage rate cells on DEMO-ish rows
                    row_txt = " ".join(
                        str(w5.cell(r, cc).value)
                        for cc in range(1, 8)
                        if w5.cell(r, cc).value is not None
                    )
                    if "DEMO" in row_txt or "LAB-" in row_txt or "Wage" in row_txt:
                        if isinstance(v, float) or (isinstance(v, int) and v >= 5):
                            w5.cell(r, c).value = None
                            w5.cell(r, c).font = FONT_INPUT

    # Materials — clear DEMO purchase / standard prices (missing ≠ zero)
    if "02_Materials" in wb.sheetnames:
        w2 = wb["02_Materials"]
        for r in range(4, min(w2.max_row, 200) + 1):
            if not w2.cell(r, 1).value:
                continue
            for c in range(1, min(w2.max_column, 20) + 1):
                v = w2.cell(r, c).value
                if isinstance(v, (int, float)) and not isinstance(v, bool) and c > 2:
                    w2.cell(r, c).value = None
                    w2.cell(r, c).font = FONT_INPUT
            for c in range(1, min(w2.max_column, 20) + 1):
                if w2.cell(r, c).value == "Active":
                    w2.cell(r, c).value = "Inactive"
                    w2.cell(r, c).font = FONT_INPUT

    # Recipes yields / qtys — keep structure; clear numeric DEMO quantities on fixture rows
    if "03_Recipes" in wb.sheetnames:
        w3 = wb["03_Recipes"]
        for r in range(1, min(w3.max_row, 200) + 1):
            row_txt = " ".join(
                str(w3.cell(r, c).value)
                for c in range(1, 10)
                if w3.cell(r, c).value is not None
            )
            if "DEMO" in row_txt or "Fixture" in row_txt or "RCP-" in row_txt or "PRD-" in row_txt:
                for c in range(1, min(15, w3.max_column) + 1):
                    v = w3.cell(r, c).value
                    if isinstance(v, (int, float)) and not isinstance(v, bool):
                        w3.cell(r, c).value = None
                        w3.cell(r, c).font = FONT_INPUT

    # Trading terms / tax / payment lags — blank DEMO numerics; inactivate DEMO rows
    if "07_Trading Terms" in wb.sheetnames:
        w7 = wb["07_Trading Terms"]
        for r in range(1, min(w7.max_row, 120) + 1):
            row_txt = " ".join(
                str(w7.cell(r, c).value)
                for c in range(1, min(12, w7.max_column) + 1)
                if w7.cell(r, c).value is not None
            )
            a = w7.cell(r, 1).value
            demoish = (
                (a and str(a).startswith("TAX-DEMO"))
                or "DEMO" in row_txt
                or "Fixture" in row_txt
                or (a and str(a).startswith(("TERM-", "PAY-", "AR-", "AP-")))
            )
            if not demoish:
                continue
            for c in range(1, min(12, w7.max_column) + 1):
                v = w7.cell(r, c).value
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    w7.cell(r, c).value = None
                    w7.cell(r, c).font = FONT_INPUT
                if v == "Active":
                    w7.cell(r, c).value = "Inactive"
                    w7.cell(r, c).font = FONT_INPUT

    # Clear DEMO production yields / normal capacity before inactivating plans
    if "10_Production Plan" in wb.sheetnames:
        wp = wb["10_Production Plan"]
        for r in range(4, min(wp.max_row, 4 + PROD_CAP) + 1):
            if wp.cell(r, 1).value:
                for c in (6, 7):  # gross qty / yield
                    if isinstance(wp.cell(r, c).value, (int, float)):
                        wp.cell(r, c).value = None
                        wp.cell(r, c).font = FONT_INPUT
    if "06_Operating Costs" in wb.sheetnames:
        w6 = wb["06_Operating Costs"]
        for r in range(4, min(w6.max_row, 100) + 1):
            # Normal capacity / burden-like numerics on DEMO cost rows
            for c in range(1, min(w6.max_column, 15) + 1):
                hdr = str(w6.cell(3, c).value or "").lower()
                if any(k in hdr for k in ("capacity", "burden", "normal", "yield")):
                    if isinstance(w6.cell(r, c).value, (int, float)):
                        w6.cell(r, c).value = None
                        w6.cell(r, c).font = FONT_INPUT

    # Inactivate all operational plans (keep rows for structure)
    plan_status_cols = {
        "08_Activities": None,  # discover
        "09_Sales Plan": 13,
        "10_Production Plan": 8,
        "11_Shift Plan": 13,
        "12_Purchase Plan": 5,
        "13_OPEX Plan": 10,
        "14_CAPEX Plan": 10,
        "15F_Financing Plan": 13,
        "15_Operational Keys": 6,
    }
    for sheet, scol in plan_status_cols.items():
        if sheet not in wb.sheetnames:
            continue
        ws = wb[sheet]
        if scol is None:
            # activities — find Active Status header
            for c in range(1, 15):
                if ws.cell(3, c).value and "Active" in str(ws.cell(3, c).value):
                    scol = c
                    break
            if scol is None:
                continue
        for r in range(4, ws.max_row + 1):
            if ws.cell(r, 1).value and ws.cell(r, scol).value == "Active":
                ws.cell(r, scol).value = "Inactive"
                ws.cell(r, scol).font = FONT_INPUT

    # Clear DEMO financing principal / rates
    if "15F_Financing Plan" in wb.sheetnames:
        wf = wb["15F_Financing Plan"]
        for r in range(4, 4 + LOAN_CAP):
            if wf.cell(r, 1).value:
                for c in (3, 5, 6, 10, 14):  # principal, rate, term, fees, opening
                    if isinstance(wf.cell(r, c).value, (int, float)):
                        wf.cell(r, c).value = None
                        wf.cell(r, c).font = FONT_INPUT
                wf.cell(r, 13).value = "Inactive"
                wf.cell(r, 13).font = FONT_INPUT

    # Inactivate DEMO masters (products/recipes/labour/activities) — classification retained
    for sheet in ("03_Recipes", "04_Products", "05_Labour", "08_Activities"):
        if sheet not in wb.sheetnames:
            continue
        ws = wb[sheet]
        for r in range(1, min(ws.max_row, 250) + 1):
            row_txt = " ".join(
                str(ws.cell(r, c).value)
                for c in range(1, min(12, ws.max_column) + 1)
                if ws.cell(r, c).value is not None
            )
            if "DEMO" not in row_txt and "Fixture" not in row_txt and "PRC-" not in row_txt:
                continue
            for c in range(1, min(20, ws.max_column) + 1):
                if ws.cell(r, c).value == "Active":
                    ws.cell(r, c).value = "Inactive"
                    ws.cell(r, c).font = FONT_INPUT

    # Guide banner
    recolor_cross_sheet_links(wb)
    if "00_Guide" in wb.sheetnames:
        g = wb["00_Guide"]
        g["A1"] = (
            "Atelier Mochi Reference Model V2 — Stage 5B PRODUCTION v1.5.4 "
            "(Selected Scenario; 36-Month Horizon; NOT lender-ready)"
        )
        g["A3"] = "Workbook Version: Stage5B_PRODUCTION_v1.5.4"
        g["A4"] = (
            "PRODUCTION shell: DEMO numeric assumptions/plans removed or inactivated. "
            "Enter confirmed business data. Missing assumptions → INCOMPLETE/NOT READY."
        )

    # Model Checks note for production incompleteness
    if "36_Model Checks" in wb.sheetnames:
        wmc = wb["36_Model Checks"]
        # append rows
        r = wmc.max_row + 2
        wmc.cell(r, 1, value="S5B-PROD-ASSUMPTIONS")
        wmc.cell(r, 2, value="Production")
        wmc.cell(r, 3, value="Critical assumptions present (not DEMO blanks)")
        calc(
            wmc,
            r,
            4,
            "=IF('01_Assumptions'!D36=\"OK\",\"PASS\",\"FAIL\")",
        )
        wmc.cell(r, 5, value="CRITICAL")

    out = Path(
        "/agent/repos/mochi/reference-model/"
        "Atelier_Mochi_Reference_Model_V2_Stage5B_Production_v1.5.4.xlsx"
    )
    wb.save(out)
    store = Path(
        "/cursor/stores/bc-3c8878e9-fc31-40e3-a0a6-f0e1b3d92244/docs/"
        "Atelier_Mochi_Reference_Model_V2_Stage5B_Production_v1.5.4.xlsx"
    )
    store.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(out, store)
    print("Wrote", out)
    return out


def build_all():
    primary, *rest = build()
    make_production_workbook(primary)
    return primary


if __name__ == "__main__":
    build_all()
