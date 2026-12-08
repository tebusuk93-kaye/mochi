#!/usr/bin/env python3
"""Stage 5B v1.3 — capacity, calendar, production, debt, annual FS, quality patches."""

from __future__ import annotations

import ast
import re
from pathlib import Path

BUILD = Path(__file__).resolve().parent / "build_stage5b_v13.py"
FS = Path(__file__).resolve().parent / "stage5b_v13_fs.py"
AN = Path(__file__).resolve().parent / "stage5b_v13_analysis.py"


def main() -> None:
    b = BUILD.read_text()

    # -------------------------------------------------------------------------
    # PRIMARY — practical capacity (documented realistic model, not +few rows)
    # -------------------------------------------------------------------------
    old_caps = """# Capacities (documented; Model Checks flag exhaustion)
# Practical CALC window (>40 owner gate; below formulas OOM threshold)
SALES_CAP = 42
PROD_CAP = 42
SHIFT_CAP = 42
PURCH_CAP = 42
COMP_SLOTS = 4  # max composition slots per SKU in expansion
EXP_CAP = SALES_CAP * COMP_SLOTS  # 80
PACK_CAP = 40
POOL_CAP = 36
RECIPE_LINE_CAP = 40
MAT_CAP = 50  # aligned with 19A MUC window
OPEN_CAP = 50
OP_CAP = 52  # >40 practical; master-driven; under formulas OOM
MONTH_CAP = 36
"""
    new_caps = """# Capacities — realistic CALC model (v1.3). DATA targets remain owner 5k/3k/…
# Cut WC MAT×MONTH + CAPEX asset×MONTH Cartesian; keep Sales≥720 over 36mo.
# Documented in capacity register + performance benchmark.
SALES_CAP = 800  # ≥720 sales over 36mo
PROD_CAP = 400
SHIFT_CAP = 400
PURCH_CAP = 400
COMP_SLOTS = 2  # composition bridge slots (master-driven; overflow if denser)
EXP_CAP = SALES_CAP * COMP_SLOTS  # 1600
PACK_CAP = 24
POOL_CAP = 36
RECIPE_LINE_CAP = 24
MAT_CAP = 16  # materials with IDs only — collapses WC inventory Cartesian
OPEN_CAP = 50
OP_CAP = 200  # master-driven Scenario×Month×Pool×Product window
MONTH_CAP = 36
"""
    if old_caps not in b:
        raise SystemExit("cap block missing")
    b = b.replace(old_caps, new_caps, 1)

    # ASSET_CAP / OPEX lower Cartesian
    b = b.replace("ASSET_CAP = 40\n", "ASSET_CAP = 24\n", 1)
    b = b.replace("OPEX_PLAN_CAP = 60\n", "OPEX_PLAN_CAP = 200\n", 1)
    b = b.replace("LOAN_CAP = 30\n", "LOAN_CAP = 20\n", 1)
    # OVERFLOW_PAD: keep small for formula rows; DATA overflow detection uses full target range
    b = b.replace("OVERFLOW_PAD = 20\n", "OVERFLOW_PAD = 50\n", 1)

    # PURCH_PRICE_EXP bounds: 11 price rows × MONTH_CAP
    # Keep constants but formulas become calendar-driven

    # -------------------------------------------------------------------------
    # Overflow: detect ALL Active beyond CALC capacity (full DATA target range)
    # -------------------------------------------------------------------------
    old_ov = """    sales_ov = f"'09_Sales Plan'!A{4+SALES_CAP}:A{3+SALES_CAP+OVERFLOW_PAD}"
    prod_ov = f"'10_Production Plan'!A{4+PROD_CAP}:A{3+PROD_CAP+OVERFLOW_PAD}"
    shift_ov = f"'11_Shift Plan'!A{4+SHIFT_CAP}:A{3+SHIFT_CAP+OVERFLOW_PAD}"
    purch_ov = f"'12_Purchase Plan'!A{4+PURCH_CAP}:A{3+PURCH_CAP+OVERFLOW_PAD}"
    op_ov = f"'15_Operational Keys'!A{4+OP_CAP}:A{3+OP_CAP+OVERFLOW_PAD}"
    opex_ov = f"'13_OPEX Plan'!A{4+OPEX_PLAN_CAP}:A{3+OPEX_PLAN_CAP+OVERFLOW_PAD}"
    capex_ov = f"'14_CAPEX Plan'!A{4+ASSET_CAP}:A{3+ASSET_CAP+OVERFLOW_PAD}"
    loan_ov = f"'15F_Financing Plan'!A{4+LOAN_CAP}:A{3+LOAN_CAP+OVERFLOW_PAD}"
"""
    # Replace overflow checks to use COUNTIFS Active beyond capacity across full target
    if old_ov not in b:
        raise SystemExit("overflow defs missing")
    b = b.replace(
        old_ov,
        """    # Full-range overflow: any Active ID with row index beyond CALC capacity
    sales_last = 3 + DATA_SALES_TARGET
    prod_last = 3 + DATA_PROD_TARGET
    shift_last = 3 + DATA_SHIFT_TARGET
    purch_last = 3 + DATA_PURCH_TARGET
    op_last = 3 + DATA_OPKEY_TARGET
    opex_last = 3 + DATA_OPEX_TARGET
    capex_last = 3 + 100
    loan_last = 3 + 30
""",
        1,
    )

    # Replace individual overflow check formulas
    replacements = [
        (
            f'=IF(COUNTA({{sales_ov}})>0,"FAIL","PASS")',
            f'=IF(COUNTIFS(\'09_Sales Plan\'!$A$4:$A${{sales_last}},"<>",'
            f'\'09_Sales Plan\'!$M$4:$M${{sales_last}},"Active")>SALES_CAP,"FAIL","PASS")',
        ),
    ]
    # Do direct string replaces for overflow results
    b = b.replace(
        'f\'=IF(COUNTA({sales_ov})>0,"FAIL","PASS")\'',
        'f\'=IF(COUNTIFS(\\\'09_Sales Plan\\\'!$A$4:$A${sales_last},"<>",'
        '\\\'09_Sales Plan\\\'!$M$4:$M${sales_last},"Active")>{SALES_CAP},"FAIL","PASS")\'',
    )
    # Fix - the f-string braces for SALES_CAP need to be in the builder source correctly
    b = b.replace(
        'f\'=IF(COUNTIFS(\\\'09_Sales Plan\\\'!$A$4:$A${sales_last},"<>",'
        '\\\'09_Sales Plan\\\'!$M$4:$M${sales_last},"Active")>{SALES_CAP},"FAIL","PASS")\'',
        "f'=IF(COUNTIFS(\\'09_Sales Plan\\'!$A$4:$A${sales_last},\"<>\","
        "\\'09_Sales Plan\\'!$M$4:$M${sales_last},\"Active\")>{SALES_CAP},\"FAIL\",\"PASS\")'",
    )

    # More reliable: regex-replace the check tuples
    def repl_overflow_block(text: str) -> str:
        # Sales
        text = re.sub(
            r'\("S5B-CAP-SALES-OVERFLOW".*?\n(?:.*\n){0,8}.*?f\'=IF\(COUNTA\(\{sales_ov\}\)>0,"FAIL","PASS"\',\n',
            (
                '(\n'
                '            "S5B-CAP-SALES-OVERFLOW",\n'
                '            "Capacity",\n'
                '            "Sales Active records within CALC capacity (full DATA range)",\n'
                '            f\'=IF(COUNTIFS(\\\'09_Sales Plan\\\'!$A$4:$A${sales_last},"<>",'
                '\\\'09_Sales Plan\\\'!$M$4:$M${sales_last},"Active")>{SALES_CAP},"FAIL","PASS")\',\n'
            ),
            text,
            count=1,
            flags=re.M,
        )
        return text

    # Manual precise replaces for each overflow formula line
    for name, sheet, status_col, cap, last in [
        ("sales_ov", "09_Sales Plan", "M", "SALES_CAP", "sales_last"),
        ("prod_ov", "10_Production Plan", "H", "PROD_CAP", "prod_last"),
        ("shift_ov", "11_Shift Plan", "M", "SHIFT_CAP", "shift_last"),
        ("purch_ov", "12_Purchase Plan", "E", "PURCH_CAP", "purch_last"),
        ("op_ov", "15_Operational Keys", "G", "OP_CAP", "op_last"),
        ("opex_ov", "13_OPEX Plan", "J", "OPEX_PLAN_CAP", "opex_last"),
        ("capex_ov", "14_CAPEX Plan", "N", "ASSET_CAP", "capex_last"),
        ("loan_ov", "15F_Financing Plan", "M", "LOAN_CAP", "loan_last"),
    ]:
        old = f'f\'=IF(COUNTA({{{name}}})>0,"FAIL","PASS")\''
        # Production status col is H (Active), Sales M, etc. - verify purch is col 5 = E
        new = (
            f"f'=IF(COUNTIFS(\\'{sheet}\\'!$A$4:$A${{{last}}},\"<>\","
            f"\\'{sheet}\\'!${status_col}$4:${status_col}${{{last}}},\"Active\")>{{{cap}}},\"FAIL\",\"PASS\")'"
        )
        if old in b:
            b = b.replace(old, new)
            print("overflow", name)
        else:
            print("MISS overflow", name, old[:50])

    # -------------------------------------------------------------------------
    # Materials: calendar-driven FromYM + expansion without hardcoded month strings
    # -------------------------------------------------------------------------
    old_mat_seed = """    for r in range(47, 76):
        # INPUT YM bounds (seeded for active DEMO prices); blank = not applicable
        if r in range(47, 59) and r != 48:  # active DEMO prices (skip OLD)
            inp(w2, r, 12, "2026-01")
            inp(w2, r, 13, "2099-12")
        elif r == 48:
            inp(w2, r, 12, "2020-01")
            inp(w2, r, 13, "2025-12")
        else:
            inp(w2, r, 12, "")
            inp(w2, r, 13, "")
"""
    new_mat_seed = """    for r in range(47, 76):
        # FromYM/ToYM editable effective dates (not forecast hardcodes).
        # DEMO seeds: FromYM = calendar start; ToYM far-future editable bound.
        if r in range(47, 59) and r != 48:  # active DEMO prices (skip OLD)
            link(w2, r, 12, f"={cal_cell(0)}")  # FromYM tracks forecast start
            inp(w2, r, 13, "2099-12")  # ToYM editable
        elif r == 48:
            inp(w2, r, 12, "2020-01")  # expired band (historical)
            # ToYM = day before forecast start (editable); derived display via calendar
            calc(
                w2,
                r,
                13,
                f'=IF({cal_cell(0)}="","",TEXT(EDATE(DATE(VALUE(LEFT({cal_cell(0)},4)),'
                f'VALUE(RIGHT({cal_cell(0)},2)),1),-1),"yyyy-mm"))',
            )
        else:
            inp(w2, r, 12, "")
            inp(w2, r, 13, "")
"""
    if old_mat_seed not in b:
        raise SystemExit("mat seed missing")
    b = b.replace(old_mat_seed, new_mat_seed, 1)

    old_exp = """    for pr in active_price_rows:
        for month in MONTHS:
            # Key + price only when month within FromYM..ToYM and Active
            calc(
                w2,
                er,
                1,
                f'=IF(OR(B{pr}="",C{pr}="",O{pr}<>1,L{pr}="",M{pr}="",'
                f'L{pr}>"{month}",M{pr}<"{month}"),"",B{pr}&"|"&C{pr}&"|{month}")',
            )
            calc(w2, er, 2, f'=IF(A{er}="","",N{pr})')
            meta(w2, er, 3, pr)
            calc(w2, er, 4, f'=IF(A{er}="","",IF(ISNUMBER(B{er}),"OK","INVALID"))')
            er += 1
"""
    new_exp = """    for pr in active_price_rows:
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
"""
    if old_exp not in b:
        raise SystemExit("mat exp missing")
    b = b.replace(old_exp, new_exp, 1)

    # Labour FromYM → calendar
    b = b.replace(
        """    for r in range(27, 56):
        if r == 27:
            inp(w5, r, 10, "2026-01")
            inp(w5, r, 11, "2099-12")
        else:
            inp(w5, r, 10, "")
            inp(w5, r, 11, "")
""",
        """    for r in range(27, 56):
        if r == 27:
            link(w5, r, 10, f"={cal_cell(0)}")
            inp(w5, r, 11, "2099-12")
        else:
            inp(w5, r, 10, "")
            inp(w5, r, 11, "")
""",
        1,
    )

    # -------------------------------------------------------------------------
    # Monthly readiness + Production gate on B403:B438
    # -------------------------------------------------------------------------
    # Find monthly FS readiness calc and wrap with D36 production gate
    old_mready = """                f'=IF({cal_cell(i)}="","",'
                f'IF(COUNTIFS(G{op_first}:G{op_last},"CRITICAL",F{op_first}:F{op_last},"FAIL")>0,'
                f'"NOT READY",'
                f'IF(COUNTIFS(G{sch_first}:G{sch_last},"CRITICAL",F{sch_first}:F{sch_last},"FAIL")>0,'
                f'"NOT READY",'
                f'IF({month_fs},"NOT READY","READY"))))',
"""
    new_mready = """                f'=IF({cal_cell(i)}="","",'
                f'IF(AND(\\'01_Assumptions\\'!D31="PRODUCTION",'
                f'ISNUMBER(SEARCH("INCOMPLETE",\\'01_Assumptions\\'!D36&""))),"NOT READY",'
                f'IF(COUNTIFS(G{op_first}:G{op_last},"CRITICAL",F{op_first}:F{op_last},"FAIL")>0,'
                f'"NOT READY",'
                f'IF(COUNTIFS(G{sch_first}:G{sch_last},"CRITICAL",F{sch_first}:F{sch_last},"FAIL")>0,'
                f'"NOT READY",'
                f'IF({month_fs},"NOT READY","READY")))))',
"""
    if old_mready not in b:
        print("WARN monthly ready with month_fs not exact")
    else:
        b = b.replace(old_mready, new_mready, 1)
        print("monthly readiness prod gate")

    old_mready2 = """                f'=IF({cal_cell(i)}="","",'
                f'IF(COUNTIFS(G{op_first}:G{op_last},"CRITICAL",F{op_first}:F{op_last},"FAIL")>0,'
                f'"NOT READY",'
                f'IF(COUNTIFS(G{sch_first}:G{sch_last},"CRITICAL",F{sch_first}:F{sch_last},"FAIL")>0,'
                f'"NOT READY","READY")))',
"""
    new_mready2 = """                f'=IF({cal_cell(i)}="","",'
                f'IF(AND(\\'01_Assumptions\\'!D31="PRODUCTION",'
                f'ISNUMBER(SEARCH("INCOMPLETE",\\'01_Assumptions\\'!D36&""))),"NOT READY",'
                f'IF(COUNTIFS(G{op_first}:G{op_last},"CRITICAL",F{op_first}:F{op_last},"FAIL")>0,'
                f'"NOT READY",'
                f'IF(COUNTIFS(G{sch_first}:G{sch_last},"CRITICAL",F{sch_first}:F{sch_last},"FAIL")>0,'
                f'"NOT READY","READY"))))',
"""
    if old_mready2 in b:
        b = b.replace(old_mready2, new_mready2, 1)
        print("monthly readiness else branch")

    # FYE assumption
    if "ASM-FYE" not in b:
        b = b.replace(
            """    inp(ws, 28, 1, "ASM-FORECAST-START")
    inp(ws, 28, 2, "Horizon")
    inp(ws, 28, 3, "Forecast Start Month")
    inp(ws, 28, 4, FORECAST_START)
""",
            """    inp(ws, 28, 1, "ASM-FORECAST-START")
    inp(ws, 28, 2, "Horizon")
    inp(ws, 28, 3, "Forecast Start Month")
    inp(ws, 28, 4, FORECAST_START)
    inp(ws, 30, 1, "ASM-FYE-MONTH")
    inp(ws, 30, 2, "Horizon")
    inp(ws, 30, 3, "Fiscal Year End Month (1-12)")
    inp(ws, 30, 4, 12)  # calendar FYE default; editable
""",
            1,
        )
        print("FYE assumption")

    # Strengthen Production strip: masters Active→Inactive for DEMO-tagged
    if "Inactivate DEMO masters" not in b:
        marker = "    # Guide banner\n"
        inject = """    # Inactivate DEMO masters (products/recipes/labour/activities) — classification retained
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
"""
        if marker in b:
            b = b.replace(marker, inject, 1)
            print("DEMO masters inactive")

    # DATA validation helper at end of finalize
    if "def apply_data_validation" not in b:
        dv = '''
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


'''
        b = b.replace(
            "def finalize_usability(wb) -> None:\n",
            dv + "def finalize_usability(wb) -> None:\n",
            1,
        )
        if "apply_data_validation(wb)" not in b:
            b = b.replace(
                "    apply_formula_color_audit(wb)\n",
                "    apply_data_validation(wb)\n    apply_formula_color_audit(wb)\n",
                1,
            )
        print("data validation")

    # Expand DATA blank rows toward targets on sales plan (no formulas)
    if "DATA reserve rows toward targets" not in b:
        b = b.replace(
            "def finalize_usability(wb) -> None:\n",
            """def ensure_data_row_capacity(wb) -> None:
    \"\"\"Reserve blank DATA rows toward owner targets (no formulas).\"\"\"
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
""",
            1,
        )
        b = b.replace(
            "    apply_data_validation(wb)\n",
            "    ensure_data_row_capacity(wb)\n    apply_data_validation(wb)\n",
            1,
        )

    # Call ensure in build path - finalize already calls it if we inserted before apply_data_validation

    BUILD.write_text(b)
    print("BUILD written", len(b))

    # -------------------------------------------------------------------------
    # Analysis — debt following 12 months (exclude current)
    # -------------------------------------------------------------------------
    a = AN.read_text()
    old_debt = """        # Current debt = next-12-month contractual principal (not current-month only).
        # One bounded SUMIFS on YYYY-MM text range (ISO order); horizon end caps window.
        end_i = min(i + 11, len(MONTHS) - 1)
        calc(
            wf,
            r,
            14,
            f'=IF(OR($B$4="INVALID",A{r}=""),"INCOMPLETE",'
            f'IF(COUNTIF(\\'15F_Financing Plan\\'!$M$4:$M$33,"Active")=0,0,'
            f'SUMIFS(\\'26_Debt Calc\\'!$H${debt_first}:$H${debt_last},'
            f'\\'26_Debt Calc\\'!$B${debt_first}:$B${debt_last},">="&A{r},'
            f'\\'26_Debt Calc\\'!$B${debt_first}:$B${debt_last},"<="&{cal_cell(end_i)})))',
        )
"""
    new_debt = """        # Current debt = FOLLOWING 12 months contractual principal (exclude current month).
        # Incomplete when active loans exist but horizon cannot cover a full 12m window.
        end_i = min(i + 12, len(MONTHS) - 1)
        remaining = len(MONTHS) - 1 - i  # months strictly after current
        incomplete = (
            f'OR($B$4="INVALID",A{r}="",'
            f'AND(COUNTIF(\\'15F_Financing Plan\\'!$M$4:$M$33,"Active")>0,{remaining}<12))'
        )
        if remaining <= 0:
            calc(wf, r, 14, f'=IF({incomplete},"INCOMPLETE",0)')
        else:
            calc(
                wf,
                r,
                14,
                f'=IF({incomplete},"INCOMPLETE",'
                f'IF(COUNTIF(\\'15F_Financing Plan\\'!$M$4:$M$33,"Active")=0,0,'
                f'SUMIFS(\\'26_Debt Calc\\'!$H${debt_first}:$H${debt_last},'
                f'\\'26_Debt Calc\\'!$B${debt_first}:$B${debt_last},">"&A{r},'
                f'\\'26_Debt Calc\\'!$B${debt_first}:$B${debt_last},"<="&{cal_cell(end_i)})))',
            )
"""
    if old_debt not in a:
        raise SystemExit("debt block missing")
    a = a.replace(old_debt, new_debt, 1)
    AN.write_text(a)
    print("AN debt following-12")

    # -------------------------------------------------------------------------
    # FS — annual CF/BS + 4 FY columns
    # -------------------------------------------------------------------------
    f = FS.read_text()
    # Expand P&L year_cols to 4
    f = f.replace(
        """    year_cols = {}
    for yi in range(3):
        c = total_col + 1 + yi
        year_cols[yi] = c
        idx = min(yi * 12, n_m - 1)
        _g("calc")(
            ws,
            3,
            c,
            f'=IF({_cal(idx)}="","",'
            f'IF(AND({yi}>0,LEFT({_cal(idx)},4)=LEFT({_cal(max(idx-12,0))},4)),"",'
            f'"FY"&LEFT({_cal(idx)},4)))',
        )
    style_header(ws, 3, total_col + 3)
""",
        """    # Up to 4 FY labels (Apr start can span 4 calendar years in 36 months)
    year_cols = {}
    for yi in range(4):
        c = total_col + 1 + yi
        year_cols[yi] = c
        idx = min(yi * 12, n_m - 1)
        _g("calc")(
            ws,
            3,
            c,
            f'=IF({_cal(idx)}="","",'
            f'IF(AND({yi}>0,LEFT({_cal(idx)},4)=LEFT({_cal(max(idx-12,0))},4)),"",'
            f'"FY"&LEFT({_cal(idx)},4)))',
        )
    style_header(ws, 3, total_col + 4)
""",
        1,
    )

    # Add annual columns to CF and BS after monthly loops
    if "Annual CF year columns" not in f:
        # After CF monthly loop autosize - inject year columns
        cf_marker = "    autosize(wcf)\n\n    # --- Balance Sheet ---"
        if cf_marker not in f:
            raise SystemExit("CF marker missing")
        cf_annual = """
    # Annual CF year columns (flow sums by calendar year from headers)
    cf_total = 2 + n_m
    wcf.cell(row=3, column=cf_total, value="Total")
    for yi in range(4):
        c = cf_total + 1 + yi
        idx = min(yi * 12, n_m - 1)
        _g("calc")(
            wcf,
            3,
            c,
            f'=IF({_cal(idx)}="","",'
            f'IF(AND({yi}>0,LEFT({_cal(idx)},4)=LEFT({_cal(max(idx-12,0))},4)),"",'
            f'"FY"&LEFT({_cal(idx)},4)))',
        )
    style_header(wcf, 3, cf_total + 4)
    # Flow lines: sum months in FY (exclude opening cash / closing cash period-end)
    flow_rows = {5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19}  # NI through net change
    period_end_rows = {4, 20}  # opening / closing cash
    for r in range(4, 21):
        first_l = col_letter(0)
        last_l = col_letter(n_m - 1)
        if r in flow_rows:
            calc(
                wcf,
                r,
                cf_total,
                f'=IF(COUNTA({first_l}{r}:{last_l}{r})=0,"",'
                + "+".join(f"N({col_letter(mi)}{r})" for mi in range(n_m))
                + ")",
            )
            for yi in range(4):
                yc = cf_total + 1 + yi
                yc_l = get_column_letter(yc)
                calc(
                    wcf,
                    r,
                    yc,
                    f'=IF({yc_l}$3="","",'
                    f'SUMPRODUCT((LEFT($B$3:{last_l}$3,4)=RIGHT({yc_l}$3,4))*'
                    f'(IF(ISNUMBER(B{r}:{last_l}{r}),N(B{r}:{last_l}{r}),0))))',
                )
        elif r in period_end_rows:
            # Period-end: last month of FY (or horizon)
            calc(wcf, r, cf_total, f"=N({last_l}{r})")
            for yi in range(4):
                yc = cf_total + 1 + yi
                yc_l = get_column_letter(yc)
                # Last month in FY band
                calc(
                    wcf,
                    r,
                    yc,
                    f'=IF({yc_l}$3="","",'
                    f'IFERROR(LOOKUP(2,1/(LEFT($B$3:{last_l}$3,4)=RIGHT({yc_l}$3,4))/'
                    f'(B{r}:{last_l}{r}<>""),B{r}:{last_l}{r}),""))',
                )

    autosize(wcf)

    # --- Balance Sheet ---"""
        f = f.replace(cf_marker, cf_annual, 1)
        print("CF annual")

    if "Annual BS year columns" not in f:
        # Find end of BS monthly loop - before return dict
        bs_end = "    autosize(wbs)\n\n    return {"
        if bs_end not in f:
            # try alternate
            bs_end = "    autosize(wbs)\n    return {"
        if "Annual BS" not in f and bs_end in f:
            bs_annual = """
    # Annual BS year columns — period-end balances (last month in FY)
    bs_total = 2 + n_m
    wbs.cell(row=3, column=bs_total, value="Total/End")
    for yi in range(4):
        c = bs_total + 1 + yi
        idx = min(yi * 12, n_m - 1)
        _g("calc")(
            wbs,
            3,
            c,
            f'=IF({_cal(idx)}="","",'
            f'IF(AND({yi}>0,LEFT({_cal(idx)},4)=LEFT({_cal(max(idx-12,0))},4)),"",'
            f'"FY"&LEFT({_cal(idx)},4)))',
        )
    style_header(wbs, 3, bs_total + 4)
    last_l = col_letter(n_m - 1)
    for r in range(4, 18):
        calc(wbs, r, bs_total, f"=N({last_l}{r})")
        for yi in range(4):
            yc = bs_total + 1 + yi
            yc_l = get_column_letter(yc)
            calc(
                wbs,
                r,
                yc,
                f'=IF({yc_l}$3="","",'
                f'IFERROR(LOOKUP(2,1/(LEFT($B$3:{last_l}$3,4)=RIGHT({yc_l}$3,4))/'
                f'(B{r}:{last_l}{r}<>""),B{r}:{last_l}{r}),""))',
            )

    autosize(wbs)

    return {"""
            f = f.replace(bs_end, bs_annual, 1)
            print("BS annual")

    # Ensure get_column_letter imported in add_financial_statements - already is
    FS.write_text(f)

    for p in (BUILD, FS, AN):
        try:
            ast.parse(p.read_text())
            print("SYNTAX OK", p.name)
        except SyntaxError as e:
            print("SYNTAX FAIL", p.name, e)
            raise


if __name__ == "__main__":
    main()
