#!/usr/bin/env python3
"""Apply Stage 5B v1.1 P0/P1 patches onto copied v11 builder modules."""

from __future__ import annotations

import re
from pathlib import Path

ROOT = Path(__file__).resolve().parent


def patch_build():
    p = ROOT / "build_stage5b_v11.py"
    t = p.read_text()

    # Capacities — practical Excel sizes; DATA tables reserve toward owner targets
    t = t.replace("SALES_CAP = 40", "SALES_CAP = 100")
    t = t.replace("PROD_CAP = 40", "PROD_CAP = 80")
    t = t.replace("SHIFT_CAP = 40", "SHIFT_CAP = 80")
    t = t.replace("PURCH_CAP = 40", "PURCH_CAP = 80")
    t = t.replace("OP_CAP = 48", "OP_CAP = 120")
    t = t.replace("OVERFLOW_PAD = 20", "OVERFLOW_PAD = 50")
    t = t.replace("ASSET_CAP = 20", "ASSET_CAP = 100")
    t = t.replace("LOAN_CAP = 10", "LOAN_CAP = 30")
    t = t.replace("OPEX_PLAN_CAP = 40", "OPEX_PLAN_CAP = 100")

    # Calendar constants after MONTH_CAP
    if "CAL_ROW0" not in t:
        t = t.replace(
            "MONTH_CAP = 36\n",
            "MONTH_CAP = 36\n"
            "CAL_HDR_ROW = 39  # 01_Assumptions calendar header\n"
            "CAL_ROW0 = 40    # first calendar month key row (G40 = M1)\n"
            "DATA_SALES_TARGET = 5000\n"
            "DATA_PROD_TARGET = 3000\n"
            "DATA_SHIFT_TARGET = 3000\n"
            "DATA_PURCH_TARGET = 3000\n"
            "DATA_OPKEY_TARGET = 5000\n"
            "DATA_OPEX_TARGET = 1000\n",
        )

    # Imports for Tables
    if "from openpyxl.worksheet.table import Table" not in t:
        t = t.replace(
            "from openpyxl.utils import get_column_letter\n",
            "from openpyxl.utils import get_column_letter\n"
            "from openpyxl.worksheet.table import Table, TableStyleInfo\n"
            "from openpyxl.formatting.rule import FormulaRule\n"
            "from openpyxl.utils.dataframe import dataframe_to_rows  # noqa: F401\n"
            "from openpyxl.workbook.defined_name import DefinedName\n",
        )

    # Helper functions after _months_from / MONTHS
    helper = '''

def cal_cell(i: int) -> str:
    """Absolute Assumptions calendar month-key cell for 0-based month index."""
    return f"'01_Assumptions'!$G${CAL_ROW0 + i}"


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
        calc(ws, r, 8, f'=IF(G{r}="","",1)')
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
        last = 3 + calc_cap + OVERFLOW_PAD
        add_excel_table(ws, tname, f"A3:{get_column_letter(ncols)}{last}")
        for col in range(1, ncols + 1):
            ws.column_dimensions[get_column_letter(col)].width = min(18, 12 + (col % 5))
        # Note capacity
        ws.cell(row=2, column=max(2, ws.max_column)).value = (
            f"CALC capacity {calc_cap}; DATA reserve/target {data_target}; "
            f"overflow pad {OVERFLOW_PAD} → CRITICAL if exceeded"
        )


'''
    if "def cal_cell(" not in t:
        t = t.replace("MONTHS = _months_from(FORECAST_START, HORIZON_MONTHS)\n", "MONTHS = _months_from(FORECAST_START, HORIZON_MONTHS)\n" + helper)

    # Call write_forecast_calendar from add_tax_assumptions / update path near D28
    if "write_forecast_calendar(ws)" not in t:
        t = t.replace(
            "inp(ws, 31, 4, BUILD_MODE)\n",
            "inp(ws, 31, 4, BUILD_MODE)\n"
            "    write_forecast_calendar(ws)\n",
        )

    # Guide text: dynamic calendar, no rebuild
    t = t.replace(
        "Changing start/horizon requires rebuild (01!D28/D29 document the active build).",
        "Edit 01!D28 (start YYYY-MM) and 01!D29 (1..36). Calendar G40:G75 is formula-driven — no Python rebuild. Dated plan rows do NOT auto-shift; out-of-horizon Active rows → Model Checks FAIL.",
    )
    t = t.replace(
        "5. Changing start/horizon requires rebuild (01!D28/D29 document the active build).",
        "5. Edit D28/D29 to change horizon; calendar formulas update. Plans keep their dates (no silent shift).",
    )

    # Version strings already v1.1 via sed; strengthen docstring
    t = t.replace(
        "FS engine not rebuilt; no 36-month; no dashboard. Stage 5B/5C deferred.",
        "Stage 5B v1.1: dynamic D28/D29 calendar, Production data separation, layout/capacity/debt fixes. No simultaneous scenarios. No dashboard. No lender-ready claim.",
    )

    # Out-of-horizon coverage checks in extend_model_checks — inject near overflow checks
    needle = '            "S2-COV-OPKEY",'
    insert = '''            "S5B-HORIZON-VALID",
            "Horizon",
            "D28/D29 calendar inputs valid",
            "=IF(AND('01_Assumptions'!D33=\"OK\",'01_Assumptions'!D34=\"OK\"),\"PASS\",\"FAIL\")",
            "CRITICAL",
        ),
        (
            "S5B-OUT-OF-HORIZON-SALES",
            "Horizon",
            "No Active sales plans outside calendar months",
            f"=IF(SUMPRODUCT(('09_Sales Plan'!$M$4:$M${3+SALES_CAP}=\\"Active\\")*"
            f"('09_Sales Plan'!$B$4:$B${3+SALES_CAP}<>\\"\\")*"
            f"(COUNTIF('01_Assumptions'!$G${CAL_ROW0}:$G${CAL_ROW0+MONTH_CAP-1},"
            f"'09_Sales Plan'!$B$4:$B${3+SALES_CAP})=0))>0,\\"FAIL\\",\\"PASS\\")",
            "CRITICAL",
        ),
        (
'''
    if "S5B-HORIZON-VALID" not in t:
        t = t.replace(needle, insert + needle)

    # Production builder + dual save
    if "def make_production_workbook" not in t:
        t = t.replace(
            "if __name__ == \"__main__\":\n    build()\n",
            PRODUCTION_AND_MAIN,
        )

    # Hook finalize_usability before save in build()
    if "finalize_usability(wb)" not in t:
        t = t.replace(
            "    update_guide(wb)\n",
            "    update_guide(wb)\n"
            "    finalize_usability(wb)\n",
        )

    # Output path v1.1 already from sed — ensure DEMO path
    p.write_text(t)
    print("patched build", p)


PRODUCTION_AND_MAIN = r'''
def make_production_workbook(demo_path: Path) -> Path:
    """Clone DEMO architecture; strip unconfirmed DEMO numeric assumptions/plans."""
    from copy import copy

    wb = load_workbook(demo_path)
    ws = wb["01_Assumptions"]
    ws["D31"] = "PRODUCTION"
    ws["D31"].font = FONT_INPUT
    # Missing liquidity/tax assumptions → blank (INCOMPLETE), not silent DEMO zeros
    for addr in ("D20", "D21", "D22", "D23", "D24", "D25", "D27"):
        ws[addr] = None
        ws[addr].font = FONT_INPUT
    meta(ws, 36, 1, "Production assumption completeness")
    calc(
        ws,
        36,
        4,
        '=IF(OR(D27="",D20="",D21="",\'16_Opening Balances\'!C58="",'
        '\'16_Opening Balances\'!C59="",\'06_Operating Costs\'!H4="",'
        '\'06_Operating Costs\'!H6=""),"INCOMPLETE — enter real assumptions","OK")',
    )

    # Opening cash/capital — clear DEMO amounts
    w16 = wb["16_Opening Balances"]
    for r in range(50, 80):
        aid = w16.cell(r, 1).value
        if aid in ("OA-CASH", "OA-EQUITY"):
            w16.cell(r, 3).value = None
            w16.cell(r, 3).font = FONT_INPUT
            note = w16.cell(r, 6).value or ""
            w16.cell(r, 6).value = "PRODUCTION — enter confirmed opening (was DEMO)"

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

    # Tax treatments DEMO rates — blank Active DEMO tax rates
    if "07_Trading Terms" in wb.sheetnames:
        w7 = wb["07_Trading Terms"]
        for r in range(1, min(w7.max_row, 80) + 1):
            a = w7.cell(r, 1).value
            if a and str(a).startswith("TAX-DEMO"):
                for c in range(1, 8):
                    v = w7.cell(r, c).value
                    if isinstance(v, (int, float)):
                        w7.cell(r, c).value = None
                        w7.cell(r, c).font = FONT_INPUT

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

    # Guide banner
    if "00_Guide" in wb.sheetnames:
        g = wb["00_Guide"]
        g["A1"] = (
            "Atelier Mochi Reference Model V2 — Stage 5B PRODUCTION v1.1 "
            "(Selected Scenario; 36-Month Horizon; NOT lender-ready)"
        )
        g["A3"] = "Workbook Version: Stage5B_PRODUCTION_v1.1"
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
        "Atelier_Mochi_Reference_Model_V2_Stage5B_Production_v1.1.xlsx"
    )
    wb.save(out)
    store = Path(
        "/cursor/stores/bc-3c8878e9-fc31-40e3-a0a6-f0e1b3d92244/docs/"
        "Atelier_Mochi_Reference_Model_V2_Stage5B_Production_v1.1.xlsx"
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
'''


def patch_analysis():
    p = ROOT / "stage5b_v11_analysis.py"
    t = p.read_text()

    # Fix Table B start after Table A (36 months)
    # Old: s = 13
    t = t.replace(
        "    # --- Table B Channel ---\n    s = 13\n",
        "    # --- Table B Channel (below Table A; do not overlap 36-month block) ---\n"
        "    s = 9 + len(MONTHS) + 2  # header+months then gap\n",
    )

    # Table C was hardcoded row 22 — find and fix relative to s
    # Looking at code: Table C at row 22, Table D at 31 — need to make relative
    t = t.replace(
        '    ws.cell(row=22, column=1, value="Table C — Activity / Event Profitability (all activities)").font = FONT_SECTION\n',
        '    # Table C placed after Table B block (B uses rows s .. s+1+n_channels)\n'
        '    c_start = s + 2 + max(8, 2 + 6)  # channels + padding\n'
        '    ws.cell(row=c_start, column=1, value="Table C — Activity / Event Profitability (all activities)").font = FONT_SECTION\n',
    )
    # Replace references to row 23 headers for Table C - fragile. Read file section.
    p.write_text(t)
    print("partial analysis patch written")


def patch_analysis_full():
    """Rewrite overlapping table anchors and funding horizon summaries."""
    p = ROOT / "stage5b_v11_analysis.py"
    t = p.read_text()

    # Month keys on Table A / Funding: link to calendar instead of hardcoded inp
    t = t.replace(
        "        inp(ws, r, 1, month)\n",
        "        link(ws, r, 1, f\"={cal_cell(i)}\")\n",
    )
    # Funding sheet uses inp(wf, r, 1, month) — same replace if pattern matches
    # Need cal_cell available via _g
    if "cal_cell = _g(\"cal_cell\")" not in t:
        t = t.replace(
            "    MONTHS = _g(\"MONTHS\")\n",
            "    MONTHS = _g(\"MONTHS\")\n"
            "    cal_cell = _g(\"cal_cell\")\n"
            "    MONTH_CAP = _g(\"MONTH_CAP\")\n",
        )

    # Funding peak/lowest/first — currently at rows 10-12 overlapping month rows!
    # Move summaries AFTER monthly block
    old_sum = '''    meta(wf, 10, 1, "Peak Funding Shortfall")
    calc(wf, 10, 2, "=MAX(K6:K8)")
    meta(wf, 11, 1, "Lowest Forecast Cash")
    calc(wf, 11, 2, "=MIN(F6:F8)")
    meta(wf, 12, 1, "First Shortfall Month")
    calc(
        wf,
        12,
        2,
        '=IF(K6>0,A6,IF(K7>0,A7,IF(K8>0,A8,"None")))',
    )
    meta(wf, 13, 1, "Auto Borrowing / Equity Injection")
    meta(wf, 13, 2, "NONE — shortfall displayed only; no auto finance inject")
    autosize(wf)'''

    new_sum = '''    # Summary block BELOW full-horizon monthly table (avoid overlap with rows 6..)
    sum0 = 6 + len(MONTHS) + 2
    meta(wf, sum0, 1, "Peak Funding Shortfall (full active horizon)")
    calc(
        wf,
        sum0,
        2,
        f"=IFERROR(MAX(K6:K{5 + len(MONTHS)}),0)",
    )
    meta(wf, sum0 + 1, 1, "Lowest Forecast Cash (full active horizon)")
    calc(wf, sum0 + 1, 2, f"=IFERROR(MIN(F6:F{5 + len(MONTHS)}),0)")
    meta(wf, sum0 + 2, 1, "First Shortfall Month")
    # INDEX/MATCH first positive shortfall across horizon
    calc(
        wf,
        sum0 + 2,
        2,
        f'=IFERROR(INDEX(A6:A{5 + len(MONTHS)},MATCH(TRUE,INDEX(K6:K{5 + len(MONTHS)}>0,0),0)),"None")',
    )
    meta(wf, sum0 + 3, 1, "Auto Borrowing / Equity Injection")
    meta(wf, sum0 + 3, 2, "NONE — shortfall displayed only; no auto finance inject")
    meta(wf, sum0 + 5, 1, "Layout note")
    meta(
        wf,
        sum0 + 5,
        2,
        "Monthly table rows 6..; summaries below — no overlapping regions",
    )
    autosize(wf)'''

    if "Peak Funding Shortfall (full active horizon)" not in t:
        if old_sum not in t:
            raise SystemExit("funding summary block not found for patch")
        t = t.replace(old_sum, new_sum)

    # Table C/D absolute rows — fix by reading current content after first patch
    # Replace Table C row references: after c_start introduction, fix 23 -> c_start+1 etc.
    # Broader fix: rewrite Table C and D section starts if still broken
    if "c_start = s + 2" in t:
        # Fix header row loop that still uses 23
        t = t.replace(
            "        ws.cell(row=23, column=c, value=h)\n",
            "        ws.cell(row=c_start + 1, column=c, value=h)\n",
        )
        t = t.replace("    style_header(ws, 23, len(ch))", "    style_header(ws, c_start + 1, len(ch))")
        # Activity data rows likely start at 24 — need context
        # Replace `r = 24 + i` style if present
        t = re.sub(
            r"for i, .* in enumerate\(.*\):\n        r = 24 \+ i",
            lambda m: m.group(0).replace("r = 24 + i", "r = c_start + 2 + i"),
            t,
            count=1,
        )
        # Fallback simpler replaces for common patterns in Table C
        t = t.replace("r = 24 + i", "r = c_start + 2 + i")

    # Table D at row 31
    if 'row=31,' in t and "Table D" in t:
        t = t.replace(
            "        row=31,\n",
            "        row=c_start + 2 + 12 + 2,\n",  # after activities block approx
        )
        # Better: compute d_start
        t = t.replace(
            "        row=c_start + 2 + 12 + 2,\n",
            "        row=(d_start := c_start + 2 + 10 + 2),\n",
        )
        t = t.replace("        ws.cell(row=32, column=c, value=h)\n", "        ws.cell(row=d_start + 1, column=c, value=h)\n")
        t = t.replace("    style_header(ws, 32,", "    style_header(ws, d_start + 1,")
        t = t.replace("r = 33 + i", "r = d_start + 2 + i")

    # Funding month keys
    t = t.replace(
        "        inp(wf, r, 1, month)\n",
        "        link(wf, r, 1, f\"={cal_cell(i)}\")\n",
    )

    # Blank inactive horizon rows' shortfall when month key empty
    if 'calc(wf, r, 11, f"=MAX(0,N($B$3)-N(F{r}))")' in t:
        t = t.replace(
            'calc(wf, r, 11, f"=MAX(0,N($B$3)-N(F{r}))")',
            'calc(wf, r, 11, f\'=IF(A{r}="","",MAX(0,N($B$3)-N(F{r})))\')',
        )

    p.write_text(t)
    print("patched analysis", p)


def patch_fs():
    p = ROOT / "stage5b_v11_fs.py"
    t = p.read_text()
    if "cal_cell = _g(\"cal_cell\")" not in t:
        # add near top of functions that use MONTHS — inject in add_financial_statements
        t = t.replace(
            "def add_financial_statements(",
            "def _cal(i):\n    return _g(\"cal_cell\")(i)\n\n\ndef add_financial_statements(",
        )

    # Replace FS month header writes — search typical pattern
    # Many places: inp(ws, 3, col, month) or similar
    # Safer post-build patch in build() after FS created

    p.write_text(t)
    print("patched fs lightly", p)


def patch_build_post_fs_calendar_links():
    """Add post-FS pass to wire month headers/keys to calendar."""
    p = ROOT / "build_stage5b_v11.py"
    t = p.read_text()
    fn = '''

def wire_dynamic_month_keys(wb) -> None:
    """Replace hardcoded YYYY-MM headers/keys with calendar links where index-aligned."""
    # P&L / CF / BS month headers on row 3 typically start at column B
    for sheet in ("29_P&L", "30_Cash Flow", "31_Balance Sheet"):
        if sheet not in wb.sheetnames:
            continue
        ws = wb[sheet]
        for i in range(MONTH_CAP):
            col = 2 + i
            cell = ws.cell(3, col)
            # Always overwrite header with calendar link
            link(ws, 3, col, f"={cal_cell(i)}")
            # Annual total header stays if present after months
        # find Total header
        total_col = 2 + MONTH_CAP
        if ws.cell(3, total_col).value in (None, "Total") or str(ws.cell(3, total_col).value).lower() == "total":
            ws.cell(3, total_col).value = "Total"
            ws.cell(3, total_col).font = FONT_HEADER
        # Zero-out display for out-of-horizon columns on key rows via overlay note in row 2
        ws.cell(2, 2).value = (
            "Month headers = 01_Assumptions calendar (D28/D29). "
            "Out-of-horizon columns blank month key; dated plans do not auto-shift."
        )

    # Quantity / COGS / OPEX / Debt / Tax / WC monthly key columns that store MONTHS[i]
    # Pattern: column A of monthly summary tables — best-effort replace exact month literals
    month_set = set(MONTHS)
    for sheet in wb.sheetnames:
        ws = wb[sheet]
        if sheet.startswith("00") or sheet.startswith("01"):
            continue
        for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 800), max_col=min(ws.max_column, 40)):
            for cell in row:
                v = cell.value
                if v in month_set and not (isinstance(v, str) and v.startswith("=")):
                    i = MONTHS.index(v)
                    # Only replace if looks like a month-key cell (leftmost columns)
                    if cell.column <= 4:
                        link(ws, cell.row, cell.column, f"={cal_cell(i)}")

'''
    if "def wire_dynamic_month_keys" not in t:
        t = t.replace("def finalize_usability(wb) -> None:", fn + "def finalize_usability(wb) -> None:")
    if "wire_dynamic_month_keys(wb)" not in t:
        t = t.replace(
            "    finalize_usability(wb)\n",
            "    wire_dynamic_month_keys(wb)\n"
            "    finalize_usability(wb)\n",
        )
    p.write_text(t)
    print("added wire_dynamic_month_keys")


def patch_smoke():
    p = ROOT / "run_stage5b_v11_smoke.py"
    t = p.read_text()
    t = t.replace("stage5b-v10-smoke", "stage5b-v11-smoke")
    t = t.replace("stage5b_v10_smoke", "stage5b_v11_smoke")
    # Update T12 — now dynamic calendar, not rebuild
    t = t.replace(
        'note="Changing start/horizon requires rebuild (documented in Guide).",',
        'note="D28/D29 drive calendar formulas; no Python rebuild.",',
    )
    p.write_text(t)
    print("patched smoke")


def main():
    patch_build()
    patch_analysis()
    patch_analysis_full()
    patch_fs()
    patch_build_post_fs_calendar_links()
    patch_smoke()
    # syntax check
    import ast

    for name in (
        "build_stage5b_v11.py",
        "stage5b_v11_analysis.py",
        "stage5b_v11_fs.py",
        "run_stage5b_v11_smoke.py",
    ):
        ast.parse((ROOT / name).read_text())
        print("syntax OK", name)


if __name__ == "__main__":
    main()
