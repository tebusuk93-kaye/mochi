#!/usr/bin/env python3
"""One-shot patcher: Stage5A Final v1.2 sources → Stage 5B builders."""
from __future__ import annotations

import ast
import re
import shutil
from pathlib import Path

ROOT = Path(__file__).resolve().parent


def months_from(start: str, n: int) -> tuple[str, ...]:
    y, m = map(int, start.split("-"))
    out = []
    for _ in range(n):
        out.append(f"{y:04d}-{m:02d}")
        m += 1
        if m > 12:
            m = 1
            y += 1
    return tuple(out)


def patch_build():
    src = (ROOT / "build_stage5a_final_v12.py").read_text()
    t = src
    t = t.replace(
        "import stage5a_final_v12_fs as s3fs", "import stage5b_v10_fs as s3fs"
    )
    t = t.replace(
        "import stage5a_final_v12_analysis as s4an",
        "import stage5b_v10_analysis as s4an",
    )
    t = t.replace(
        "Atelier_Mochi_Reference_Model_V2_Stage5A_Final_v1.2.xlsx",
        "Atelier_Mochi_Reference_Model_V2_Stage5B_DEMO_v1.0.xlsx",
    )
    t = re.sub(
        r'^"""Build Atelier_Mochi_Reference_Model_V2_Stage5A_Final_v1\.2\.xlsx.*?"""',
        '"""Build Stage 5B DEMO/Production Excel from Stage1 Final v1.4 + Stage5A paths.\n\n'
        "Stage 5B: 36-month horizon, expanded capacities, selected-scenario only\n"
        "(simultaneous 35S deferred to web). Same architecture for DEMO and Production.\n"
        '"""',
        t,
        count=1,
        flags=re.S | re.M,
    )
    caps = {
        "SALES_CAP = 20": "SALES_CAP = 120",
        "PROD_CAP = 15": "PROD_CAP = 120",
        "SHIFT_CAP = 15": "SHIFT_CAP = 120",
        "PURCH_CAP = 25": "PURCH_CAP = 120",
        "PACK_CAP = 15": "PACK_CAP = 40",
        "POOL_CAP = 6": "POOL_CAP = 36",
        "RECIPE_LINE_CAP = 40": "RECIPE_LINE_CAP = 80",
        "MAT_CAP = 20  # aligned with 19A MUC window": "MAT_CAP = 50  # aligned with 19A MUC window",
        "OPEN_CAP = 20": "OPEN_CAP = 50",
        "OP_CAP = 18  # operational keys Scenario×Month×Pool×Product (Base+Upside+Downside M1)": (
            "OP_CAP = 120  # operational keys Scenario×Month×Pool×Product"
        ),
        "MONTH_CAP = 3": "MONTH_CAP = 36",
        "COST_POOL_CAP = 6": "COST_POOL_CAP = 12",
        "OVERFLOW_PAD = 10": "OVERFLOW_PAD = 20",
        "ASSET_CAP = 5": "ASSET_CAP = 20",
        "LOAN_CAP = 3": "LOAN_CAP = 10",
        "OPEX_PLAN_CAP = 10": "OPEX_PLAN_CAP = 40",
        "OPEN_ACCT_CAP = 10": "OPEN_ACCT_CAP = 20",
    }
    for a, b in caps.items():
        if a not in t:
            raise SystemExit(f"missing cap: {a}")
        t = t.replace(a, b, 1)

    old_m = 'MONTHS = ("2026-01", "2026-02", "2026-03")\n'
    new_m = (
        'FORECAST_START = "2026-01"\n'
        "HORIZON_MONTHS = 36\n"
        'BUILD_MODE = "DEMO"\n'
        "\n"
        "\n"
        "def _months_from(start: str, n: int) -> tuple[str, ...]:\n"
        '    y, m = map(int, start.split("-"))\n'
        "    out_m = []\n"
        "    for _ in range(n):\n"
        '        out_m.append(f"{y:04d}-{m:02d}")\n'
        "        m += 1\n"
        "        if m > 12:\n"
        "            m = 1\n"
        "            y += 1\n"
        "    return tuple(out_m)\n"
        "\n"
        "\n"
        "MONTHS = _months_from(FORECAST_START, HORIZON_MONTHS)\n"
    )
    if old_m not in t:
        raise SystemExit("MONTHS missing")
    t = t.replace(old_m, new_m, 1)

    old_a = (
        "    inp(ws, 27, 4, 500)\n"
        "    # Active Scenario already at D5 (ASM-002); drives OPEX/scenario filters\n"
    )
    new_a = (
        "    inp(ws, 27, 4, 500)\n"
        '    inp(ws, 28, 1, "ASM-FORECAST-START")\n'
        '    inp(ws, 28, 2, "Horizon")\n'
        '    inp(ws, 28, 3, "Forecast Start Month")\n'
        "    inp(ws, 28, 4, FORECAST_START)\n"
        '    inp(ws, 29, 1, "ASM-HORIZON")\n'
        '    inp(ws, 29, 2, "Horizon")\n'
        '    inp(ws, 29, 3, "Forecast Horizon Months")\n'
        "    inp(ws, 29, 4, HORIZON_MONTHS)\n"
        '    inp(ws, 30, 1, "ASM-FYE")\n'
        '    inp(ws, 30, 2, "Horizon")\n'
        '    inp(ws, 30, 3, "Fiscal Year End Month")\n'
        "    inp(ws, 30, 4, 12)\n"
        '    inp(ws, 31, 1, "ASM-BUILD-MODE")\n'
        '    inp(ws, 31, 2, "Classification")\n'
        '    inp(ws, 31, 3, "Workbook Build Mode")\n'
        "    inp(ws, 31, 4, BUILD_MODE)\n"
        "    # Active Scenario already at D5 (ASM-002); drives selected-scenario FS filters\n"
    )
    if old_a not in t:
        raise SystemExit("assumptions missing")
    t = t.replace(old_a, new_a, 1)

    start = t.find("def update_guide(wb):")
    end = t.find("\ndef build():")
    if start < 0 or end < 0:
        raise SystemExit(f"guide bounds {start},{end}")
    new_guide = '''def update_guide(wb):
    ws = wb["00_Guide"]
    ws["A1"] = (
        f"Atelier Mochi Reference Model V2 — Stage 5B {BUILD_MODE} v1.0 "
        "(Selected Scenario; 36-Month Horizon)"
    )
    ws["A1"].font = FONT_TITLE
    lines = [
        "",
        f"Workbook Version: Stage5B_{BUILD_MODE}_v1.0",
        "Prior: Stage5A_Final_v1.2. Simultaneous multi-scenario comparison DEFERRED to web (owner).",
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
        "5. Changing start/horizon requires rebuild (01!D28/D29 document the active build).",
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

'''
    t = t[:start] + new_guide + t[end + 1 :]
    out = ROOT / "build_stage5b_v10.py"
    out.write_text(t)
    ast.parse(t)
    print("patched", out)


def patch_fs():
    """Make P&L/CF/BS fully dynamic for N months using get_column_letter."""
    src = (ROOT / "stage5a_final_v12_fs.py").read_text()
    t = src
    # Ensure get_column_letter import available via _g from builder (already imports in builder)
    # Replace add_financial_statements function entirely.
    start = t.find("def add_financial_statements(")
    if start < 0:
        raise SystemExit("add_financial_statements missing")
    # function goes to end of file essentially — find next top-level def after it, or EOF
    rest = t[start + 1 :]
    nxt = re.search(r"\n\ndef ", rest)
    # add_financial_statements is last major function — take to EOF
    end = len(t)

    new_fn = r'''def add_financial_statements(wb, cogs, opex, capex, debt, wcx, openings, dl, oh, tax=None):
    """29_P&L, 30_Cash Flow, 31_Balance Sheet — linked; no plugs; N-month horizon."""
    from openpyxl.utils import get_column_letter

    title, inp, calc, meta, style_header, autosize, FONT_SECTION = (
        _g("title"),
        _g("inp"),
        _g("calc"),
        _g("meta"),
        _g("style_header"),
        _g("autosize"),
        _g("FONT_SECTION"),
    )
    MONTHS = _g("MONTHS")
    n_m = len(MONTHS)
    total_col = 2 + n_m
    mfirst = cogs["monthly_first"]
    tax = tax or {}
    tax_first = tax.get("tax_first", 10)

    def col_letter(mi: int) -> str:
        return get_column_letter(2 + mi)

    # --- P&L ---
    ws = wb.create_sheet("29_P&L")
    title(ws, "29_P&L — OUTPUT (monthly income statement; selected Active Scenario)")
    ws["A2"] = (
        "Links revenue/COGS/OPEX/Dep/Interest/Fees for the Active Scenario. "
        f"Horizon {n_m} months. No plugs. Annual totals by calendar year to the right."
    )
    ws["A2"].font = FONT_SECTION
    lines = [
        "Revenue",
        "COGS",
        "Gross Profit",
        "OPEX excl. Dep",
        "Non-Mfg Depreciation",
        "Total OPEX",
        "EBIT",
        "EBITDA",
        "Interest Expense",
        "Financing Fee Expense",
        "EBT",
        "Income Tax",
        "Net Income",
    ]
    ws.cell(row=3, column=1, value="Line Item")
    for i, m in enumerate(MONTHS):
        ws.cell(row=3, column=2 + i, value=m)
    ws.cell(row=3, column=total_col, value="Total")
    # Annual year columns
    years = sorted({int(m[:4]) for m in MONTHS})
    year_cols = {}
    for yi, y in enumerate(years):
        c = total_col + 1 + yi
        year_cols[y] = c
        ws.cell(row=3, column=c, value=f"FY{y}")
    style_header(ws, 3, total_col + len(years))

    for li, lab in enumerate(lines):
        r = 4 + li
        meta(ws, r, 1, lab)
        for mi, month in enumerate(MONTHS):
            c = 2 + mi
            mr = mfirst + mi
            if lab == "Revenue":
                calc(ws, r, c, f"='23_COGS Calc'!C{mr}")
            elif lab == "COGS":
                calc(ws, r, c, f"='23_COGS Calc'!J{mr}")
            elif lab == "OPEX excl. Dep":
                calc(ws, r, c, f"=N({opex['excl_by_month'][month]})")
            elif lab == "Non-Mfg Depreciation":
                calc(ws, r, c, f"=N({opex['nonmfg_by_month'][month]})")
            elif lab == "Total OPEX":
                calc(ws, r, c, f"=N({opex['total_by_month'][month]})")
            elif lab == "Interest Expense":
                calc(ws, r, c, f"=N({debt['interest_by_month'][month]})")
            elif lab == "Financing Fee Expense":
                calc(ws, r, c, f"=N({debt['fee_by_month'][month]})")
            elif lab == "Income Tax":
                calc(ws, r, c, f"='28_Tax Calc'!J{tax_first+mi}")
        # Horizon total
        first_l = col_letter(0)
        last_l = col_letter(n_m - 1)
        calc(
            ws,
            r,
            total_col,
            f'=IF(COUNTA({first_l}{r}:{last_l}{r})=0,"",'
            + "+".join(f"N({col_letter(mi)}{r})" for mi in range(n_m))
            + ")",
        )
        for y, yc in year_cols.items():
            idxs = [mi for mi, m in enumerate(MONTHS) if int(m[:4]) == y]
            if not idxs:
                calc(ws, r, yc, '=""')
            else:
                calc(
                    ws,
                    r,
                    yc,
                    "=" + "+".join(f"N({col_letter(mi)}{r})" for mi in idxs),
                )

    for mi in range(n_m):
        cl = col_letter(mi)
        calc(
            ws,
            6,
            mi + 2,
            f'=IF(OR(NOT(ISNUMBER({cl}4)),NOT(ISNUMBER({cl}5))),"",N({cl}4)-N({cl}5))',
        )
        calc(
            ws,
            10,
            mi + 2,
            f'=IF(OR(NOT(ISNUMBER({cl}6)),NOT(ISNUMBER({cl}9))),"",N({cl}6)-N({cl}9))',
        )
        calc(
            ws,
            11,
            mi + 2,
            f'=IF(NOT(ISNUMBER({cl}10)),"",N({cl}10)+N({cl}8)+N({capex["mfg_dep_by_month"][MONTHS[mi]]}))',
        )
        calc(
            ws,
            14,
            mi + 2,
            f'=IF(NOT(ISNUMBER({cl}10)),"",N({cl}10)-N({cl}12)-N({cl}13))',
        )
        calc(
            ws,
            16,
            mi + 2,
            f'=IF(OR(NOT(ISNUMBER({cl}14)),NOT(ISNUMBER({cl}15))),"",N({cl}14)-N({cl}15))',
        )
    autosize(ws)

    # --- Cash Flow ---
    wcf = wb.create_sheet("30_Cash Flow")
    title(wcf, "30_Cash Flow — OUTPUT (indirect method; selected Active Scenario)")
    wcf["A2"] = (
        "Opening cash from 16; CFO = NI + total dep add-back + WC; "
        f"CFI CAPEX; CFF draws/principal. Horizon {n_m} months."
    )
    wcf["A2"].font = FONT_SECTION
    cf_lines = [
        "Opening Cash",
        "Net Income",
        "Add: Depreciation (mfg+non-mfg)",
        "Add: Financing Fee (noncash if any)",
        "Change in AR (decrease +)",
        "Change in AP (increase +)",
        "Change in Inventory (decrease +)",
        "Change in Tax Payable (increase +)",
        "CFO",
        "CAPEX Payments",
        "CFI",
        "Loan Drawdowns",
        "Principal Repayments",
        "Owner Contributions",
        "CFF",
        "Net Cash Change",
        "Closing Cash",
    ]
    wcf.cell(row=3, column=1, value="Line Item")
    for i, m in enumerate(MONTHS):
        wcf.cell(row=3, column=2 + i, value=m)
    style_header(wcf, 3, 1 + n_m)
    for li, lab in enumerate(cf_lines):
        meta(wcf, 4 + li, 1, lab)

    tax_liab = tax.get("total_tax_liab_by_month") or {
        m: f"'28_Tax Calc'!M{tax_first+i}" for i, m in enumerate(MONTHS)
    }
    for mi, month in enumerate(MONTHS):
        col = mi + 2
        col_l = col_letter(mi)
        prev_l = col_letter(mi - 1) if mi else None
        if mi == 0:
            calc(wcf, 4, col, f"=N({openings['cash_open_cell']})")
        else:
            calc(wcf, 4, col, f"=N({prev_l}20)")
        calc(wcf, 5, col, f"='29_P&L'!{col_l}16")
        calc(wcf, 6, col, f"=N({capex['total_dep_by_month'][month]})")
        calc(wcf, 7, col, "=0")
        calc(
            wcf,
            8,
            col,
            f"=N({wcx['ar_open_by_month'][month]})-N({wcx['ar_close_by_month'][month]})",
        )
        calc(
            wcf,
            9,
            col,
            f"=N({wcx['ap_close_by_month'][month]})-N({wcx['ap_open_by_month'][month]})",
        )
        calc(
            wcf,
            10,
            col,
            f"=N({wcx['inv_open_by_month'][month]})-N({wcx['inv_by_month'][month]})",
        )
        if mi == 0:
            calc(
                wcf,
                11,
                col,
                f"=N({tax_liab[month]})-N({openings.get('tax_open_cell', '0')})",
            )
        else:
            prev_m = MONTHS[mi - 1]
            calc(wcf, 11, col, f"=N({tax_liab[month]})-N({tax_liab[prev_m]})")
        calc(
            wcf,
            12,
            col,
            f"=N({col_l}5)+N({col_l}6)+N({col_l}7)+N({col_l}8)+N({col_l}9)+N({col_l}10)+N({col_l}11)",
        )
        calc(wcf, 13, col, f"=N({capex['capex_cash_by_month'][month]})")
        calc(wcf, 14, col, f"=-N({col_l}13)")
        calc(wcf, 15, col, f"=N({debt['draw_by_month'][month]})")
        calc(wcf, 16, col, f"=N({debt['principal_by_month'][month]})")
        calc(wcf, 17, col, f"=N({debt['owner_contrib_by_month'][month]})")
        calc(wcf, 18, col, f"=N({col_l}15)-N({col_l}16)+N({col_l}17)")
        calc(wcf, 19, col, f"=N({col_l}12)+N({col_l}14)+N({col_l}18)")
        calc(wcf, 20, col, f"=N({col_l}4)+N({col_l}19)")
    autosize(wcf)

    # --- Balance Sheet ---
    wbs = wb.create_sheet("31_Balance Sheet")
    title(wbs, "31_Balance Sheet — OUTPUT (monthly; no equity plugs)")
    wbs["A2"] = (
        "Assets = L+E check. Equity = opening capital + opening RE + cumulative NI + owner contrib. "
        f"Cash from CF close. Horizon {n_m} months."
    )
    wbs["A2"].font = FONT_SECTION
    bs_lines = [
        "Cash",
        "AR",
        "Inventory",
        "Net Fixed Assets",
        "Total Assets",
        "AP",
        "Debt",
        "Tax Payable",
        "Total Liabilities",
        "Contributed Capital",
        "Retained Earnings",
        "Total Equity",
        "Total Liabilities & Equity",
        "BS Difference (Assets − L−E)",
    ]
    wbs.cell(row=3, column=1, value="Line Item")
    for i, m in enumerate(MONTHS):
        wbs.cell(row=3, column=2 + i, value=m)
    style_header(wbs, 3, 1 + n_m)
    for li, lab in enumerate(bs_lines):
        meta(wbs, 4 + li, 1, lab)
    re_open = openings.get("re_open_cell", "0")
    for mi, month in enumerate(MONTHS):
        col = mi + 2
        cl = col_letter(mi)
        prev_l = col_letter(mi - 1) if mi else None
        calc(wbs, 4, col, f"='30_Cash Flow'!{cl}20")
        calc(wbs, 5, col, f"=N({wcx['ar_close_by_month'][month]})")
        calc(wbs, 6, col, f"=N({wcx['inv_by_month'][month]})")
        calc(wbs, 7, col, f"=N({capex['net_fa_by_month'][month]})")
        calc(wbs, 8, col, f"=N({cl}4)+N({cl}5)+N({cl}6)+N({cl}7)")
        calc(wbs, 9, col, f"=N({wcx['ap_close_by_month'][month]})")
        calc(wbs, 10, col, f"=N({debt['debt_close_by_month'][month]})")
        calc(wbs, 11, col, f"=N({tax_liab[month]})")
        calc(wbs, 12, col, f"=N({cl}9)+N({cl}10)+N({cl}11)")
        if mi == 0:
            calc(
                wbs,
                13,
                col,
                f"=N({openings['equity_open_cell']})+N({debt['owner_contrib_by_month'][month]})",
            )
            calc(wbs, 14, col, f"=N({re_open})+'29_P&L'!{cl}16")
        else:
            calc(
                wbs,
                13,
                col,
                f"=N({prev_l}13)+N({debt['owner_contrib_by_month'][month]})",
            )
            calc(wbs, 14, col, f"=N({prev_l}14)+'29_P&L'!{cl}16")
        calc(wbs, 15, col, f"=N({cl}13)+N({cl}14)")
        calc(wbs, 16, col, f"=N({cl}12)+N({cl}15)")
        calc(wbs, 17, col, f"=N({cl}8)-N({cl}16)")

    obr = 20
    wbs.cell(row=obr, column=1, value="Opening BS Validation").font = FONT_SECTION
    meta(wbs, obr + 1, 1, "Opening Assets (Cash+AR+Inv+FA−AD)")
    calc(
        wbs,
        obr + 1,
        2,
        f"=N({openings['cash_open_cell']})+N({openings.get('ar_open_cell',0)})+"
        f"N({openings.get('inv_open_cell',0)})+N({openings.get('fa_gross_open_cell',0)})-"
        f"N({openings.get('fa_ad_open_cell',0)})",
    )
    meta(wbs, obr + 2, 1, "Opening L+E (AP+Debt+Tax+Capital+RE)")
    calc(
        wbs,
        obr + 2,
        2,
        f"=N({openings.get('ap_open_cell',0)})+N({openings.get('debt_open_cell',0)})+"
        f"N({openings.get('tax_open_cell',0)})+N({openings['equity_open_cell']})+"
        f"N({openings.get('re_open_cell',0)})",
    )
    meta(wbs, obr + 3, 1, "Opening BS Difference")
    calc(wbs, obr + 3, 2, f"=N(B{obr+1})-N(B{obr+2})")
    meta(wbs, obr + 4, 1, "Opening BS Status")
    calc(wbs, obr + 4, 2, f'=IF(ABS(B{obr+3})<=0.01,"PASS","FAIL")')
    autosize(wbs)

    return {
        "pl_ni_row": 16,
        "cf_close_row": 20,
        "bs_diff_row": 17,
        "bs_assets_row": 8,
        "bs_equity_row": 15,
        "opening_bs_status_cell": f"'31_Balance Sheet'!B{obr+4}",
        "bs_diff_by_month": {
            m: f"'31_Balance Sheet'!{col_letter(i)}17" for i, m in enumerate(MONTHS)
        },
        "bs_ar_by_month": {
            m: f"'31_Balance Sheet'!{col_letter(i)}5" for i, m in enumerate(MONTHS)
        },
        "bs_cash_by_month": {
            m: f"'31_Balance Sheet'!{col_letter(i)}4" for i, m in enumerate(MONTHS)
        },
        "bs_inv_by_month": {
            m: f"'31_Balance Sheet'!{col_letter(i)}6" for i, m in enumerate(MONTHS)
        },
        "bs_debt_by_month": {
            m: f"'31_Balance Sheet'!{col_letter(i)}10" for i, m in enumerate(MONTHS)
        },
        "bs_tax_by_month": {
            m: f"'31_Balance Sheet'!{col_letter(i)}11" for i, m in enumerate(MONTHS)
        },
        "bs_re_by_month": {
            m: f"'31_Balance Sheet'!{col_letter(i)}14" for i, m in enumerate(MONTHS)
        },
        "n_months": n_m,
        "years": years,
    }

'''
    t = t[:start] + new_fn
    out = ROOT / "stage5b_v10_fs.py"
    out.write_text(t)
    ast.parse(t)
    print("patched", out)


def patch_analysis():
    """Disable 35S simultaneous engine; selected-scenario 35 only."""
    src = (ROOT / "stage5a_final_v12_analysis.py").read_text()
    t = src

    # Find 35S section through return of add_analysis_sheets
    start = t.find("    # 35S_Scenario Engine")
    if start < 0:
        start = t.find('wb.create_sheet("35S_Scenario Engine")')
        # back up to comment
        start = t.rfind("\n", 0, start)
    end = t.find("\n    return {", start)
    if start < 0 or end < 0:
        raise SystemExit(f"analysis bounds {start},{end}")

    new_block = r'''
    # -------------------------------------------------------------------------
    # 35S_Scenario Engine — DISABLED (owner scope revision: defer to web app)
    # -------------------------------------------------------------------------
    wse = wb.create_sheet("35S_Scenario Engine")
    title(
        wse,
        "35S_Scenario Engine — DISABLED (simultaneous comparison deferred to web)",
    )
    wse["A2"] = (
        "Stage 5B owner decision: simultaneous multi-scenario comparison is deferred "
        "to the web application. Do not use this sheet for lender-ready analysis. "
        "Selected-scenario path = Active Scenario (01!D5) through company FS 29–31 "
        "and analysis 32–34. D-109 shared masters + overrides retained."
    )
    wse["A2"].font = FONT_SECTION
    meta(wse, 4, 1, "Engine Status")
    calc(wse, 4, 2, '="DISABLED — deferred to web app"')
    meta(wse, 5, 1, "Authoritative engine")
    calc(wse, 5, 2, '="Selected Active Scenario via 01_Assumptions!D5 → sheets 17–34"')
    meta(wse, 6, 1, "Do not repair")
    calc(wse, 6, 2, '="Owner authorized: stop simultaneous 35S work"')
    autosize(wse)

    # -------------------------------------------------------------------------
    # 35_Scenarios — selected-scenario presentation only (no simultaneous P&L)
    # -------------------------------------------------------------------------
    wsc = wb.create_sheet("35_Scenarios")
    title(wsc, "35_Scenarios — OUTPUT (selected scenario only; simultaneous deferred)")
    wsc["A2"] = (
        "Stage 5B: one scenario at a time. Change 01!D5 to switch Base/Upside/Downside. "
        "Simultaneous comparison deferred to web. Inheritance/overrides remain on plan sheets."
    )
    wsc["A2"].font = FONT_SECTION
    meta(wsc, 3, 1, "Selected Active Scenario")
    link(wsc, 3, 2, "='01_Assumptions'!D5")
    meta(wsc, 4, 1, "Active Scenario Recognized")
    calc(
        wsc,
        4,
        2,
        '=IF(OR(B3="",AND(B3<>"Base",B3<>"Upside",B3<>"Downside")),"REJECT","OK")',
    )
    meta(wsc, 5, 1, "Selected FS Revenue M1")
    link(wsc, 5, 2, "='29_P&L'!B4")
    meta(wsc, 6, 1, "Selected FS COGS M1")
    link(wsc, 6, 2, "='29_P&L'!B5")
    meta(wsc, 7, 1, "Selected FS NI M1")
    link(wsc, 7, 2, "='29_P&L'!B16")
    meta(wsc, 8, 1, "Selected Closing Cash M1")
    link(wsc, 8, 2, "='30_Cash Flow'!B20")
    meta(wsc, 9, 1, "Horizon Months")
    calc(wsc, 9, 2, f"={len(_g('MONTHS'))}")
    meta(wsc, 10, 1, "Simultaneous Comparison")
    calc(wsc, 10, 2, '="DEFERRED — web application phase (not in Excel Stage 5B)"')

    wsc.cell(row=12, column=1, value="Scenario plan presence (inputs/overrides)").font = FONT_SECTION
    headers = [
        "Scenario ID",
        "Inheritance Rule",
        "Sales Rows Active",
        "Production Rows Active",
        "Shift Rows Active",
        "Purchase Rows Active",
        "OPEX Rows Active",
        "CAPEX Rows Active",
        "Financing Rows Active",
        "Is Selected?",
        "Selected FS Rev M1",
        "Selected FS COGS M1",
        "Selected FS NI M1",
        "Status",
    ]
    for c, h in enumerate(headers, 1):
        wsc.cell(row=13, column=c, value=h)
    style_header(wsc, 13, len(headers))
    rules = {
        "Base": "Authoritative fixture / default inheritance source",
        "Upside": "Sales/shifts/purchases/OPEX override; PP/OpKeys inherit Base",
        "Downside": "Sales/shifts/OPEX/CAPEX/Fin override; PP/purchases inherit Base",
    }
    SALES_CAP = _g("SALES_CAP")
    SHIFT_CAP = _g("SHIFT_CAP")
    for i, sid in enumerate(("Base", "Upside", "Downside")):
        r = 14 + i
        inp(wsc, r, 1, sid)
        inp(wsc, r, 2, rules[sid])
        calc(
            wsc,
            r,
            3,
            f"=COUNTIFS('09_Sales Plan'!$L$4:$L${3+SALES_CAP},A{r},"
            f"'09_Sales Plan'!$M$4:$M${3+SALES_CAP},\"Active\")",
        )
        calc(
            wsc,
            r,
            4,
            f"=COUNTIFS('10_Production Plan'!$L$4:$L${3+_g('PROD_CAP')},A{r},"
            f"'10_Production Plan'!$K$4:$K${3+_g('PROD_CAP')},\"Active\")",
        )
        calc(
            wsc,
            r,
            5,
            f"=COUNTIFS('11_Shift Plan'!$O$4:$O${3+SHIFT_CAP},A{r},"
            f"'11_Shift Plan'!$M$4:$M${3+SHIFT_CAP},\"Active\")",
        )
        calc(
            wsc,
            r,
            6,
            f"=COUNTIFS('12_Purchase Plan'!$K$4:$K$40,A{r},"
            f"'12_Purchase Plan'!$E$4:$E$40,\"Active\")",
        )
        calc(
            wsc,
            r,
            7,
            f"=COUNTIFS('13_OPEX Plan'!$B$4:$B${3+_g('OPEX_PLAN_CAP')},A{r},"
            f"'13_OPEX Plan'!$J$4:$J${3+_g('OPEX_PLAN_CAP')},\"Active\")",
        )
        calc(
            wsc,
            r,
            8,
            f"=COUNTIFS('14_CAPEX Plan'!$M$4:$M$20,A{r},"
            f"'14_CAPEX Plan'!$N$4:$N$20,\"Active\")",
        )
        calc(
            wsc,
            r,
            9,
            f"=COUNTIFS('15F_Financing Plan'!$L$4:$L$10,A{r},"
            f"'15F_Financing Plan'!$M$4:$M$10,\"Active\")",
        )
        calc(wsc, r, 10, f'=IF(A{r}=\'01_Assumptions\'!D5,1,0)')
        calc(wsc, r, 11, f'=IF(J{r}=1,N(\'29_P&L\'!B4),"")')
        calc(wsc, r, 12, f'=IF(J{r}=1,N(\'29_P&L\'!B5),"")')
        calc(wsc, r, 13, f'=IF(J{r}=1,N(\'29_P&L\'!B16),"")')
        calc(
            wsc,
            r,
            14,
            f'=IF(J{r}<>1,"",IF(AND(ISNUMBER(K{r}),ISNUMBER(L{r}),ISNUMBER(M{r})),"OK","INCOMPLETE"))',
        )

    meta(wsc, 18, 1, "Simultaneous comparison status")
    calc(wsc, 18, 2, '="DEFERRED — not evaluated in Excel Stage 5B"')
    meta(wsc, 19, 1, "Selected-scenario path status")
    calc(
        wsc,
        19,
        2,
        '=IF(AND(B4="OK",OR(N14="OK",N15="OK",N16="OK")),'
        '"PASS — selected scenario FS linked",'
        '"FAIL — selected scenario incomplete")',
    )
    autosize(wsc)

'''
    t = t[:start] + new_block + t[end:]
    out = ROOT / "stage5b_v10_analysis.py"
    out.write_text(t)
    ast.parse(t)
    print("patched", out)


def main():
    shutil.copy2(ROOT / "build_stage5a_final_v12.py", ROOT / "build_stage5b_v10.py")
    patch_build()
    patch_fs()
    patch_analysis()
    print("MONTHS sample", months_from("2026-01", 36)[0], "...", months_from("2026-01", 36)[-1])


if __name__ == "__main__":
    main()
