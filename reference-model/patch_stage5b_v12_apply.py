#!/usr/bin/env python3
"""Stage 5B v1.2 — apply workstreams A→E patches to v12 builder modules."""

from __future__ import annotations

from pathlib import Path

ROOT = Path(__file__).resolve().parent
BUILD = ROOT / "build_stage5b_v12.py"
FS = ROOT / "stage5b_v12_fs.py"
AN = ROOT / "stage5b_v12_analysis.py"


def repl(path: Path, old: str, new: str, *, required: bool = True) -> None:
    text = path.read_text()
    if old not in text:
        if required:
            raise SystemExit(f"MISSING in {path.name}:\n{old[:180]!r}")
        print(f"skip missing in {path.name}: {old[:60]!r}")
        return
    path.write_text(text.replace(old, new, 1))
    print(f"patched {path.name}: {old[:50]!r}…")


def repl_all(path: Path, old: str, new: str) -> int:
    text = path.read_text()
    n = text.count(old)
    if n:
        path.write_text(text.replace(old, new))
        print(f"patched {path.name} x{n}: {old[:50]!r}")
    return n


def main() -> None:
    # -------------------------------------------------------------------------
    # B — practical CALC capacity (master-driven; avoid Cartesian)
    # -------------------------------------------------------------------------
    repl(
        BUILD,
        "SALES_CAP = 40\nPROD_CAP = 40\nSHIFT_CAP = 40\nPURCH_CAP = 40\n",
        "SALES_CAP = 80\nPROD_CAP = 60\nSHIFT_CAP = 60\nPURCH_CAP = 60\n",
    )
    repl(BUILD, "OP_CAP = 48  # operational keys Scenario×Month×Pool×Product\n", "OP_CAP = 96  # practical CALC window; master-driven SKU/channel/activity\n")
    repl(BUILD, "OPEX_PLAN_CAP = 40\n", "OPEX_PLAN_CAP = 60\n")

    # -------------------------------------------------------------------------
    # A — wire_dynamic_month_keys: full CALC + OUTPUT month-key dependency chain
    # -------------------------------------------------------------------------
    old_wire = '''def wire_dynamic_month_keys(wb) -> None:
    """Wire FS month headers to D28/D29 calendar (index-aligned columns).

    DATA plan/master sheets keep literal dates — changing D28 must NOT silently
    shift dated transactions (owner P0). Analysis Table A/Funding month keys are
    already calendar-linked at build time. Avoid mass-rewriting every CALC month
    literal (OOM / dependency explosion).
    """
    for sheet in ("29_P&L", "30_Cash Flow", "31_Balance Sheet"):
        if sheet not in wb.sheetnames:
            continue
        ws = wb[sheet]
        for i in range(MONTH_CAP):
            link(ws, 3, 2 + i, f"={cal_cell(i)}")
        total_col = 2 + MONTH_CAP
        if ws.cell(3, total_col).value in (None, "Total") or str(ws.cell(3, total_col).value).lower() == "total":
            ws.cell(3, total_col).value = "Total"
            ws.cell(3, total_col).font = FONT_HEADER
        ws.cell(2, 2).value = (
            "Month headers = 01_Assumptions calendar (D28/D29). "
            "Out-of-horizon columns blank month key; dated DATA plans do not auto-shift. "
            "Active plans outside calendar → Model Checks FAIL."
        )
'''
    new_wire = '''def wire_dynamic_month_keys(wb) -> None:
    """Wire ENTIRE month-key dependency chain to D28/D29 calendar.

    Build-time cal_cell(i) already seeds most CALC keys. This pass:
      1) FS headers + annual FY labels from calendar
      2) Remaining literal YYYY-MM month keys on CALC/OUTPUT sheets → calendar links
      3) Leaves DATA plan/master literal dates untouched (no silent tx shift)
    """
    # --- OUTPUT FS month headers ---
    for sheet in ("29_P&L", "30_Cash Flow", "31_Balance Sheet"):
        if sheet not in wb.sheetnames:
            continue
        ws = wb[sheet]
        for i in range(MONTH_CAP):
            link(ws, 3, 2 + i, f"={cal_cell(i)}")
        total_col = 2 + MONTH_CAP
        if ws.cell(3, total_col).value in (None, "Total") or str(ws.cell(3, total_col).value).lower() == "total":
            ws.cell(3, total_col).value = "Total"
            ws.cell(3, total_col).font = FONT_HEADER
        # Annual FY headers: formula from calendar years (not hardcoded FY2026–28)
        for yi in range(3):
            c = total_col + 1 + yi
            idx = min(yi * 12, MONTH_CAP - 1)
            calc(
                ws,
                3,
                c,
                f'=IF({cal_cell(idx)}="","",'
                f'IF(AND({yi}>0,LEFT({cal_cell(idx)},4)=LEFT({cal_cell(max(idx-12,0))},4)),"",'
                f'"FY"&LEFT({cal_cell(idx)},4)))',
            )
        ws.cell(2, 2).value = (
            "Month headers + FY labels = 01_Assumptions calendar (D28/D29). "
            "Out-of-horizon columns blank; dated DATA plans do not auto-shift. "
            "Active plans outside calendar → Model Checks FAIL."
        )

    # --- Remaining hardcoded month keys on CALC/OUTPUT (not DATA) ---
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
    # Map month string → calendar index
    idx_of = {m: i for i, m in enumerate(MONTHS)}
    for sheet in wb.sheetnames:
        if sheet in skip_sheets:
            continue
        ws = wb[sheet]
        for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row or 1, 5000), max_col=min(ws.max_column or 1, 40)):
            for cell in row:
                v = cell.value
                if isinstance(v, str) and v in month_set and not str(cell.value).startswith("="):
                    # Only convert blue INPUT month keys / unstyled literals used as keys
                    rgb = None
                    try:
                        if cell.font and cell.font.color and cell.font.color.rgb:
                            rgb = str(cell.font.color.rgb)[-6:].upper()
                    except Exception:
                        rgb = None
                    # Convert blue inputs and plain/black literals that are month keys
                    if rgb in (None, "0000FF", "000000", "FF0000FF"):
                        i = idx_of[v]
                        cell.value = f"={cal_cell(i)}"
                        cell.font = FONT_LINK
'''
    repl(BUILD, old_wire, new_wire)

    # OH / COGS / WC month keys at build time
    repl_all(BUILD, "            inp(ws, r, 2, month)\n", "            link(ws, r, 2, f\"={cal_cell(mi)}\")\n")
    # COGS monthly schedule (col A)
    repl(
        BUILD,
        "    for i, month in enumerate(MONTHS):\n        r = m0 + 2 + i\n        inp(ws, r, 1, month)\n",
        "    for i, month in enumerate(MONTHS):\n        r = m0 + 2 + i\n        link(ws, r, 1, f\"={cal_cell(i)}\")\n",
    )

    # unalloc_by_month → calendar cell criteria (not hardcoded "2026-01")
    old_unalloc = '''    unalloc_by_month = {
        m: (
            f"SUMIFS('21_OH Calc'!L{oh_first}:L{oh_last},"
            f"'21_OH Calc'!B{oh_first}:B{oh_last},\\"{m}\\","
            f"'21_OH Calc'!N{oh_first}:N{oh_last},\\"OK\\")+"
            f"SUMIFS('21_OH Calc'!M{oh_first}:M{oh_last},"
            f"'21_OH Calc'!B{oh_first}:B{oh_last},\\"{m}\\","
            f"'21_OH Calc'!N{oh_first}:N{oh_last},\\"OK\\")"
        )
        for m in MONTHS
    }'''
    new_unalloc = '''    unalloc_by_month = {
        m: (
            f"SUMIFS('21_OH Calc'!L{oh_first}:L{oh_last},"
            f"'21_OH Calc'!B{oh_first}:B{oh_last},{cal_cell(i)},"
            f"'21_OH Calc'!N{oh_first}:N{oh_last},\\"OK\\")+"
            f"SUMIFS('21_OH Calc'!M{oh_first}:M{oh_last},"
            f"'21_OH Calc'!B{oh_first}:B{oh_last},{cal_cell(i)},"
            f"'21_OH Calc'!N{oh_first}:N{oh_last},\\"OK\\")"
        )
        for i, m in enumerate(MONTHS)
    }
    # Prefer row-local criteria when caller already has calendar-linked A{r}
    unalloc_by_row = (
        f"SUMIFS('21_OH Calc'!L{oh_first}:L{oh_last},"
        f"'21_OH Calc'!B{oh_first}:B{oh_last},{{criteria}},"
        f"'21_OH Calc'!N{oh_first}:N{oh_last},\\"OK\\")+"
        f"SUMIFS('21_OH Calc'!M{oh_first}:M{oh_last},"
        f"'21_OH Calc'!B{oh_first}:B{oh_last},{{criteria}},"
        f"'21_OH Calc'!N{oh_first}:N{oh_last},\\"OK\\")"
    )'''
    # Read actual file content for exact match
    text = BUILD.read_text()
    start = text.find("    unalloc_by_month = {")
    end = text.find("    # Total incurred mfg OH", start)
    if start < 0 or end < 0:
        raise SystemExit("unalloc_by_month block not found")
    new_block = '''    unalloc_by_month = {
        m: (
            f"SUMIFS('21_OH Calc'!L{oh_first}:L{oh_last},"
            f"'21_OH Calc'!B{oh_first}:B{oh_last},{cal_cell(i)},"
            f"'21_OH Calc'!N{oh_first}:N{oh_last},\\"OK\\")+"
            f"SUMIFS('21_OH Calc'!M{oh_first}:M{oh_last},"
            f"'21_OH Calc'!B{oh_first}:B{oh_last},{cal_cell(i)},"
            f"'21_OH Calc'!N{oh_first}:N{oh_last},\\"OK\\")"
        )
        for i, m in enumerate(MONTHS)
    }
    unalloc_row_template = (
        f"SUMIFS('21_OH Calc'!L{oh_first}:L{oh_last},"
        f"'21_OH Calc'!B{oh_first}:B{oh_last},{{criteria}},"
        f"'21_OH Calc'!N{oh_first}:N{oh_last},\\"OK\\")+"
        f"SUMIFS('21_OH Calc'!M{oh_first}:M{oh_last},"
        f"'21_OH Calc'!B{oh_first}:B{oh_last},{{criteria}},"
        f"'21_OH Calc'!N{oh_first}:N{oh_last},\\"OK\\")"
    )
'''
    BUILD.write_text(text[:start] + new_block + text[end:])
    print("patched unalloc_by_month")

    # Return unalloc_row_template
    repl(
        BUILD,
        '        "unalloc_by_month": unalloc_by_month,\n',
        '        "unalloc_by_month": unalloc_by_month,\n'
        '        "unalloc_row_template": unalloc_row_template,\n',
    )

    # COGS monthly D/G use A{r} criteria via template
    text = BUILD.read_text()
    # Replace uses of oh["unalloc_by_month"][month] in COGS monthly block with row template
    text2 = text.replace(
        'f\'\\\'22_UPC Calc\\\'!D{fmc_first}:D{fmc_last},A{r})+{oh["unalloc_by_month"][month]}+({month_unalloc_pay})\',',
        'f\'\\\'22_UPC Calc\\\'!D{fmc_first}:D{fmc_last},A{r})+\' + oh["unalloc_row_template"].format(criteria=f"A{r}") + f\'+({month_unalloc_pay})\',',
    )
    # Actually the f-string structure is tricky — use simpler replace of the lookup
    text2 = text.replace(
        '{oh["unalloc_by_month"][month]}',
        '{oh["unalloc_row_template"].format(criteria="A"+str(r))}',
    )
    if text2.count('{oh["unalloc_row_template"].format(criteria="A"+str(r))}') < 1:
        # try alternate
        text2 = text.replace(
            "oh[\"unalloc_by_month\"][month]",
            "oh[\"unalloc_row_template\"].format(criteria=f\"A{r}\")",
        )
    BUILD.write_text(text2)
    print("patched COGS unalloc row criteria")

    # Model Checks: monthly readiness + Overall Financial wires D36 via D441
    old_ready = '''    for i, month in enumerate(MONTHS):
        meta(ws, ready_row + 3 + i, 1, f"Monthly FS Readiness {month}")
        # Short-circuit on op/schedule so FS #VALUE! (blank validated rev) cannot poison monthly gate
        month_fs = ""
        if fs_rows:
            # Only month-tagged FS checks for this month (exact Month match; no blank wildcards)
            month_fs = (
                f'COUNTIFS(G{fs_rows[0]}:G{fs_rows[-1]},"CRITICAL",'
                f'F{fs_rows[0]}:F{fs_rows[-1]},"FAIL",'
                f'H{fs_rows[0]}:H{fs_rows[-1]},"{month}")>0'
            )
        # Nested IF short-circuits: do not evaluate FS Status when op/schedule already failed
        if month_fs:
            calc(
                ws,
                ready_row + 3 + i,
                2,
                f'=IF(COUNTIFS(G{op_first}:G{op_last},"CRITICAL",F{op_first}:F{op_last},"FAIL")>0,'
                f'"NOT READY",'
                f'IF(COUNTIFS(G{sch_first}:G{sch_last},"CRITICAL",F{sch_first}:F{sch_last},"FAIL")>0,'
                f'"NOT READY",'
                f'IF({month_fs},"NOT READY","READY")))',
            )
        else:
            calc(
                ws,
                ready_row + 3 + i,
                2,
                f'=IF(COUNTIFS(G{op_first}:G{op_last},"CRITICAL",F{op_first}:F{op_last},"FAIL")>0,'
                f'"NOT READY",'
                f'IF(COUNTIFS(G{sch_first}:G{sch_last},"CRITICAL",F{sch_first}:F{sch_last},"FAIL")>0,'
                f'"NOT READY","READY"))',
            )
    fs_row = ready_row + 3 + len(MONTHS)
    meta(ws, fs_row, 1, "Overall Financial Readiness")
    # Final gate — short-circuit op/schedule before FS Status (no feed into validated revenue)
    if fs_rows:
        fs_formula = (
            f'=IF(COUNTIFS(G{op_first}:G{op_last},"CRITICAL",F{op_first}:F{op_last},"FAIL")>0,'
            f'"NOT READY",'
            f'IF(COUNTIFS(G{sch_first}:G{sch_last},"CRITICAL",F{sch_first}:F{sch_last},"FAIL")>0,'
            f'"NOT READY",'
            f'IF(COUNTIFS(G{fs_rows[0]}:G{fs_rows[-1]},"CRITICAL",'
            f'F{fs_rows[0]}:F{fs_rows[-1]},"FAIL")>0,'
            f'"NOT READY","READY")))'
        )
    else:
        fs_formula = (
            f'=IF(COUNTIFS(G{op_first}:G{op_last},"CRITICAL",F{op_first}:F{op_last},"FAIL")>0,'
            f'"NOT READY",'
            f'IF(COUNTIFS(G{sch_first}:G{sch_last},"CRITICAL",F{sch_first}:F{sch_last},"FAIL")>0,'
            f'"NOT READY","READY"))'
        )
    calc(ws, fs_row, 2, fs_formula)
'''
    new_ready = '''    for i, month in enumerate(MONTHS):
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
                f'IF(COUNTIFS(G{op_first}:G{op_last},"CRITICAL",F{op_first}:F{op_last},"FAIL")>0,'
                f'"NOT READY",'
                f'IF(COUNTIFS(G{sch_first}:G{sch_last},"CRITICAL",F{sch_first}:F{sch_last},"FAIL")>0,'
                f'"NOT READY",'
                f'IF({month_fs},"NOT READY","READY"))))',
            )
        else:
            calc(
                ws,
                ready_row + 3 + i,
                2,
                f'=IF({cal_cell(i)}="","",'
                f'IF(COUNTIFS(G{op_first}:G{op_last},"CRITICAL",F{op_first}:F{op_last},"FAIL")>0,'
                f'"NOT READY",'
                f'IF(COUNTIFS(G{sch_first}:G{sch_last},"CRITICAL",F{sch_first}:F{sch_last},"FAIL")>0,'
                f'"NOT READY","READY")))',
            )
    fs_row = ready_row + 3 + len(MONTHS)
    meta(ws, fs_row, 1, "Overall Financial Readiness")
    # D441 mirrors Production completeness (D36); B439 never READY when INCOMPLETE
    meta(ws, fs_row + 2, 1, "Production Completeness Gate (D36)")
    calc(ws, fs_row + 2, 4, "='01_Assumptions'!D36")  # D441 when fs_row≈439
    prod_gate = (
        'IF(AND(\'01_Assumptions\'!D31="PRODUCTION",'
        'ISNUMBER(SEARCH("INCOMPLETE",\'01_Assumptions\'!D36&""))),'
        '"NOT READY",'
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
'''
    repl(BUILD, old_ready, new_ready)

    # DEMO D36 OK marker + guide version bump
    text = BUILD.read_text()
    if 'meta(ws, 36, 1, "Production assumption completeness")' not in text.split("def make_production")[0]:
        # Insert DEMO D36 after write_forecast_calendar call site — patch make_production only is ok;
        # also set in build() after assumptions
        pass

    # Enhance make_production: materials prices, burden, trading terms, masters
    old_prod_mat = '''    # Recipes yields / qtys — keep structure; clear numeric DEMO quantities on fixture rows
    if "03_Recipes" in wb.sheetnames:
'''
    new_prod_mat = '''    # Materials — clear DEMO purchase / standard prices (missing ≠ zero)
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
'''
    repl(BUILD, old_prod_mat, new_prod_mat)

    old_tax = '''    # Tax treatments DEMO rates — blank Active DEMO tax rates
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
'''
    new_tax = '''    # Trading terms / tax / payment lags — blank DEMO numerics; inactivate DEMO rows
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
'''
    repl(BUILD, old_tax, new_tax)

    # Clear production plan yields / normal capacity numerics when inactivating
    old_plans = '''    # Inactivate all operational plans (keep rows for structure)
    plan_status_cols = {
'''
    new_plans = '''    # Clear DEMO production yields / normal capacity before inactivating plans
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
'''
    repl(BUILD, old_plans, new_plans)

    # Strengthen D36 completeness (list required blanks)
    old_d36 = '''    meta(ws, 36, 1, "Production assumption completeness")
    calc(
        ws,
        36,
        4,
        f'=IF(OR(D27="",D20="",D21="",{cash_cell}="",{equity_cell}="",'
        f'\\\'06_Operating Costs\\\'!H4="",\\\'06_Operating Costs\\\'!H6=""),'
        f'"INCOMPLETE — enter real assumptions","OK")',
    )
'''
    # Exact from file
    text = BUILD.read_text()
    d36_old = '''    meta(ws, 36, 1, "Production assumption completeness")
    calc(
        ws,
        36,
        4,
        f'=IF(OR(D27="",D20="",D21="",{cash_cell}="",{equity_cell}="",'
        f'\\'06_Operating Costs\\'!H4="",'\\'06_Operating Costs\\'!H6=""),'
        f'"INCOMPLETE — enter real assumptions","OK")',
    )
'''
    d36_new = '''    meta(ws, 36, 1, "Production assumption completeness")
    # Missing ≠ explicit zero: blanks required for tax/liquidity/openings/FOH/OPEX
    calc(
        ws,
        36,
        4,
        f'=IF(OR(D27="",D20="",D21="",D22="",D23="",D24="",D25="",'
        f'{cash_cell}="",{equity_cell}="",'
        f'\\'06_Operating Costs\\'!H4="",'\\'06_Operating Costs\\'!H6=""),'
        f'"INCOMPLETE — missing required: min cash / tax rates / openings / FOH-OPEX rates",'
        f'"OK")',
    )
'''
    if d36_old not in text:
        # try without double escapes
        d36_old = (
            "    meta(ws, 36, 1, \"Production assumption completeness\")\n"
            "    calc(\n"
            "        ws,\n"
            "        36,\n"
            "        4,\n"
            "        f'=IF(OR(D27=\"\",D20=\"\",D21=\"\",{cash_cell}=\"\",{equity_cell}=\"\",\n"
            "        f'\\'06_Operating Costs\\'!H4=\"\",'\\'06_Operating Costs\\'!H6=\"\"),\n"
            "        f'\"INCOMPLETE — enter real assumptions\",\"OK\"),\n"
            "    )\n"
        )
    repl(BUILD, d36_old, d36_new)

    # -------------------------------------------------------------------------
    # A/D — FS module: calendar month keys + annual FY + inactive blanking
    # -------------------------------------------------------------------------
    # Month index helper
    repl(
        FS,
        """    for i, month in enumerate(MONTHS):
        r = r0 + 3 + i
        inp(ws, r, 1, month)
        inp(ws, r, 2, i + 1)
        # Store as date serial via formula DATE() — derived from month key YYYY-MM
        y_s, m_s = month.split("-")
        _g("calc")(ws, r, 3, f"=DATE({int(y_s)},{int(m_s)},1)")
""",
        """    for i, month in enumerate(MONTHS):
        r = r0 + 3 + i
        link = _g("link")
        link(ws, r, 1, f"={_cal(i)}")
        _g("calc")(ws, r, 2, f'=IF(A{r}="","",{i + 1})')
        # Date serial from calendar key (not hardcoded year/month)
        _g("calc")(
            ws,
            r,
            3,
            f'=IF(A{r}="","",DATE(VALUE(LEFT(A{r},4)),VALUE(RIGHT(A{r},2)),1))',
        )
""",
    )

    # Replace remaining FS inp month keys
    repl_all(FS, "            inp(ws, r, 2, month)\n", "            _g(\"link\")(ws, r, 2, f\"={_cal(mi)}\")\n")
    # mi may be named differently — check loops using `for mi, month` vs `for i, month`
    text = FS.read_text()
    # Fix cases where loop var is `i` not `mi`
    import re as _re
    # Pattern: for i, month in enumerate(MONTHS): ... inp/link with wrong var
    # Safer: replace link with cal_cell(i) where loop uses i
    text = text.replace(
        'inp(ws, r, 1, month)\n',
        ' _g("link")(ws, r, 1, f"={_cal(i)}")\n',
    )
    # Fix accidental leading space variants
    text = text.replace(
        ' _g("link")(ws, r, 1, f"={_cal(i)}")\n',
        '_g("link")(ws, r, 1, f"={_cal(i)}")\n',
    )
    FS.write_text(text)
    print("patched FS month keys")

    # Fix loops that use `for mi, month` — _cal(mi) already from repl_all for col2
    # For col1 with loop `for i, month` using _cal(i) is correct
    # For debt `for mi, month` with col2 → _cal(mi) correct

    # Annual FY in add_financial_statements
    old_fy = '''    ws.cell(row=3, column=1, value="Line Item")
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
'''
    new_fy = '''    ws.cell(row=3, column=1, value="Line Item")
    for i, m in enumerate(MONTHS):
        _g("link")(ws, 3, 2 + i, f"={_cal(i)}")
    ws.cell(row=3, column=total_col, value="Total")
    # Annual year columns — formula-driven from calendar (not hardcoded FY2026–28)
    year_cols = {}  # yi -> col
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
'''
    repl(FS, old_fy, new_fy)

    # Annual sum formulas — year_cols was y->c, now yi->c; use SUMPRODUCT by FY label
    old_annual = '''        for y, yc in year_cols.items():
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
'''
    new_annual = '''        for yi, yc in year_cols.items():
            # Flow lines: sum months whose header year matches FY label
            last_m = col_letter(n_m - 1)
            calc(
                ws,
                r,
                yc,
                f'=IF({get_column_letter(yc)}$3="","",'
                f'SUMPRODUCT((LEFT($B$3:{last_m}$3,4)=RIGHT({get_column_letter(yc)}$3,4))*'
                f'(IF(ISNUMBER(B{r}:{last_m}{r}),N(B{r}:{last_m}{r}),0))))',
            )
'''
    # Need get_column_letter in scope — already imported in function
    if old_annual not in FS.read_text():
        print("WARN: annual sum block not exact — searching")
        t = FS.read_text()
        idx = t.find("for y, yc in year_cols.items():")
        print("found at", idx, t[idx:idx+300] if idx>=0 else "NO")
    else:
        repl(FS, old_annual, new_annual)

    # Blank inactive months on P&L numeric lines — wrap first calc pattern
    # Add after month loop starts for Revenue etc.
    old_rev = '''            if lab == "Revenue":
                calc(ws, r, c, f"='23_COGS Calc'!C{mr}")
            elif lab == "COGS":
                calc(ws, r, c, f"='23_COGS Calc'!J{mr}")
'''
    new_rev = '''            if lab == "Revenue":
                calc(ws, r, c, f'=IF({_cal(mi)}="","","\'23_COGS Calc\'!C{mr}")'.replace(
                    '""\'', "\"\"&'").replace("!C{mr}\")", f"!C{mr}\")") if False else
                    f'=IF({_cal(mi)}="","",N(\'23_COGS Calc\'!C{mr}))')
            elif lab == "COGS":
                calc(ws, r, c, f'=IF({_cal(mi)}="","",N(\'23_COGS Calc\'!J{mr}))')
'''
    # Cleaner write:
    new_rev = '''            if lab == "Revenue":
                calc(ws, r, c, f"=IF({_cal(mi)}=\\"\\",\\"\\",N('23_COGS Calc'!C{mr}))")
            elif lab == "COGS":
                calc(ws, r, c, f"=IF({_cal(mi)}=\\"\\",\\"\\",N('23_COGS Calc'!J{mr}))")
'''
    # Use actual Python string content matching file
    new_rev = (
        "            if lab == \"Revenue\":\n"
        "                calc(ws, r, c, f'=IF({_cal(mi)}=\"\",\"\",N(\\'23_COGS Calc\\'!C{mr}))')\n"
        "            elif lab == \"COGS\":\n"
        "                calc(ws, r, c, f'=IF({_cal(mi)}=\"\",\"\",N(\\'23_COGS Calc\\'!J{mr}))')\n"
    )
    old_rev = (
        "            if lab == \"Revenue\":\n"
        "                calc(ws, r, c, f\"='23_COGS Calc'!C{mr}\")\n"
        "            elif lab == \"COGS\":\n"
        "                calc(ws, r, c, f\"='23_COGS Calc'!J{mr}\")\n"
    )
    repl(FS, old_rev, new_rev)

    # Wrap other P&L month calcs similarly
    for lab_pat, fml in [
        (
            '            elif lab == "OPEX excl. Dep":\n'
            '                calc(ws, r, c, f"=N({opex[\'excl_by_month\'][month]})")\n',
            '            elif lab == "OPEX excl. Dep":\n'
            '                calc(ws, r, c, f\'=IF({_cal(mi)}="","",N({opex["excl_by_month"][month]}))\')\n',
        ),
        (
            '            elif lab == "Non-Mfg Depreciation":\n'
            '                calc(ws, r, c, f"=N({opex[\'nonmfg_by_month\'][month]})")\n',
            '            elif lab == "Non-Mfg Depreciation":\n'
            '                calc(ws, r, c, f\'=IF({_cal(mi)}="","",N({opex["nonmfg_by_month"][month]}))\')\n',
        ),
        (
            '            elif lab == "Total OPEX":\n'
            '                calc(ws, r, c, f"=N({opex[\'total_by_month\'][month]})")\n',
            '            elif lab == "Total OPEX":\n'
            '                calc(ws, r, c, f\'=IF({_cal(mi)}="","",N({opex["total_by_month"][month]}))\')\n',
        ),
        (
            '            elif lab == "Interest Expense":\n'
            '                calc(ws, r, c, f"=N({debt[\'interest_by_month\'][month]})")\n',
            '            elif lab == "Interest Expense":\n'
            '                calc(ws, r, c, f\'=IF({_cal(mi)}="","",N({debt["interest_by_month"][month]}))\')\n',
        ),
        (
            '            elif lab == "Financing Fee Expense":\n'
            '                calc(ws, r, c, f"=N({debt[\'fee_by_month\'][month]})")\n',
            '            elif lab == "Financing Fee Expense":\n'
            '                calc(ws, r, c, f\'=IF({_cal(mi)}="","",N({debt["fee_by_month"][month]}))\')\n',
        ),
        (
            '            elif lab == "Income Tax":\n'
            '                calc(ws, r, c, f"=\'28_Tax Calc\'!J{tax_first+mi}")\n',
            '            elif lab == "Income Tax":\n'
            '                calc(ws, r, c, f\'=IF({_cal(mi)}="","",N(\\\'28_Tax Calc\\\'!J{tax_first+mi}))\')\n',
        ),
    ]:
        # Read exact snippets from file
        pass

    t = FS.read_text()
    replacements = [
        (
            'calc(ws, r, c, f"=N({opex[\'excl_by_month\'][month]})")',
            'calc(ws, r, c, f\'=IF({_cal(mi)}="","",N({opex["excl_by_month"][month]}))\')',
        ),
        (
            'calc(ws, r, c, f"=N({opex[\'nonmfg_by_month\'][month]})")',
            'calc(ws, r, c, f\'=IF({_cal(mi)}="","",N({opex["nonmfg_by_month"][month]}))\')',
        ),
        (
            'calc(ws, r, c, f"=N({opex[\'total_by_month\'][month]})")',
            'calc(ws, r, c, f\'=IF({_cal(mi)}="","",N({opex["total_by_month"][month]}))\')',
        ),
        (
            'calc(ws, r, c, f"=N({debt[\'interest_by_month\'][month]})")',
            'calc(ws, r, c, f\'=IF({_cal(mi)}="","",N({debt["interest_by_month"][month]}))\')',
        ),
        (
            'calc(ws, r, c, f"=N({debt[\'fee_by_month\'][month]})")',
            'calc(ws, r, c, f\'=IF({_cal(mi)}="","",N({debt["fee_by_month"][month]}))\')',
        ),
        (
            'calc(ws, r, c, f"=\'28_Tax Calc\'!J{tax_first+mi}")',
            'calc(ws, r, c, f\'=IF({_cal(mi)}="","",N(\\\'28_Tax Calc\\\'!J{tax_first+mi}))\')',
        ),
    ]
    # File uses double-quoted f-strings with single quotes inside — check exact
    for a, b in [
        (
            'f"=N({opex[\'excl_by_month\'][month]})"',
            'f\'=IF({_cal(mi)}="","",N({opex["excl_by_month"][month]}))\'',
        ),
        (
            'f"=N({opex[\'nonmfg_by_month\'][month]})"',
            'f\'=IF({_cal(mi)}="","",N({opex["nonmfg_by_month"][month]}))\'',
        ),
        (
            'f"=N({opex[\'total_by_month\'][month]})"',
            'f\'=IF({_cal(mi)}="","",N({opex["total_by_month"][month]}))\'',
        ),
        (
            'f"=N({debt[\'interest_by_month\'][month]})"',
            'f\'=IF({_cal(mi)}="","",N({debt["interest_by_month"][month]}))\'',
        ),
        (
            'f"=N({debt[\'fee_by_month\'][month]})"',
            'f\'=IF({_cal(mi)}="","",N({debt["fee_by_month"][month]}))\'',
        ),
        (
            'f"=\'28_Tax Calc\'!J{tax_first+mi}"',
            'f\'=IF({_cal(mi)}="","",N(\\\'28_Tax Calc\\\'!J{tax_first+mi}))\'',
        ),
    ]:
        if a in t:
            t = t.replace(a, b)
            print("wrapped", a[:40])
        else:
            # show nearby
            key = a[3:20]
            print("missing wrap", a[:50])
    FS.write_text(t)

    # Fix annual sum if still old
    t = FS.read_text()
    if "for y, yc in year_cols.items():" in t:
        old = '''        for y, yc in year_cols.items():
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
'''
        new = '''        for yi, yc in year_cols.items():
            last_m = col_letter(n_m - 1)
            yc_l = get_column_letter(yc)
            calc(
                ws,
                r,
                yc,
                f'=IF({yc_l}$3="","",'
                f'SUMPRODUCT((LEFT($B$3:{last_m}$3,4)=RIGHT({yc_l}$3,4))*'
                f'(IF(ISNUMBER(B{r}:{last_m}{r}),N(B{r}:{last_m}{r}),0))))',
            )
'''
        if old in t:
            FS.write_text(t.replace(old, new, 1))
            print("patched annual sum")
        else:
            print("annual sum block mismatch")

    # Similar annual blocks may exist for CF/BS — patch year header writes
    t = FS.read_text()
    n = t.count('value=f"FY{y}"')
    if n:
        print(f"remaining FY{{y}} hardcoded headers: {n}")

    # -------------------------------------------------------------------------
    # D — Funding next-12-month current portion
    # -------------------------------------------------------------------------
    old_cur = '''        # Current debt = contractual principal due within next 12 months from debt schedule (col H)
        # Horizon <12m: sum remaining scheduled principal in model months only — do not invent repayments.
        # Contractual maturity uses financing custom principal schedule; incomplete → N/A/INCOMPLETE.
        calc(
            wf,
            r,
            14,
            f"=SUMIFS('26_Debt Calc'!$H${debt_first}:$H${debt_last},"
            f"'26_Debt Calc'!$B${debt_first}:$B${debt_last},A{r})",
        )
'''
    # Build sum of next 12 calendar months from index i
    new_cur = '''        # Current debt = next-12-month contractual principal (not current-month only)
        # Horizon <12m: sum remaining scheduled principal in-horizon only — no invented repayments.
        # Incomplete contractual schedule → INCOMPLETE (liquidity ratios N/A).
        nxt = "+".join(
            f"SUMIFS('26_Debt Calc'!$H${debt_first}:$H${debt_last},"
            f"'26_Debt Calc'!$B${debt_first}:$B${debt_last},{_g('cal_cell')(j)})"
            for j in range(i, min(i + 12, len(MONTHS)))
        ) or "0"
        calc(
            wf,
            r,
            14,
            f'=IF(OR($B$4="INVALID",A{r}=""),"INCOMPLETE",'
            f'IF(COUNTIF(\'15F_Financing Plan\'!$M$4:$M$33,"Active")=0,0,{nxt}))',
        )
'''
    repl(AN, old_cur, new_cur)

    # Blank funding month outputs when calendar blank
    repl(
        AN,
        '        link(wf, r, 1, f"={cal_cell(i)}")\n',
        '        link(wf, r, 1, f"={cal_cell(i)}")\n'
        '        # Out-of-horizon months left blank via calendar key\n',
        required=False,
    )

    # -------------------------------------------------------------------------
    # E — color audit: dedicated retrieval (green link) then local (black calc)
    # Also ensure FONT conventions documented in finalize
    # -------------------------------------------------------------------------
    old_fin = '''def finalize_usability(wb) -> None:
    """Freeze panes, widths, filters/tables on key DATA sheets."""
'''
    new_fin = '''def apply_formula_color_audit(wb) -> None:
    """Enforce blue inputs / green cross-sheet retrieval / black local calc.

    Dedicated retrieval columns use FONT_LINK (green); subsequent local math FONT_CALC (black).
    Cross-sheet formulas wrongly marked black are corrected to green.
    """
    import re as _re

    cross_re = _re.compile(r"['\\]!]|!")  # sheet bang or quoted sheet
    for sheet in wb.sheetnames:
        ws = wb[sheet]
        for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row or 1, 8000), max_col=min(ws.max_column or 1, 60)):
            for cell in row:
                v = cell.value
                if not isinstance(v, str) or not v.startswith("="):
                    continue
                # Skip calendar index helpers that are pure local
                has_cross = ("'" in v and "!" in v) or _re.search(r"[A-Za-z_][A-Za-z0-9_ ]*!", v)
                try:
                    rgb = None
                    if cell.font and cell.font.color and cell.font.color.rgb:
                        rgb = str(cell.font.color.rgb)[-6:].upper()
                except Exception:
                    rgb = None
                if has_cross:
                    # Cross-sheet retrieval → green (unless mixed local-dominant — still green for audit)
                    if rgb != "008000":
                        # Preserve bold/size
                        cell.font = Font(
                            color="008000",
                            name=cell.font.name or "Calibri",
                            size=cell.font.size or 11,
                            bold=cell.font.bold,
                        )
                else:
                    # Local formula → black
                    if rgb not in (None, "000000") and rgb == "008000":
                        cell.font = Font(
                            color="000000",
                            name=cell.font.name or "Calibri",
                            size=cell.font.size or 11,
                            bold=cell.font.bold,
                        )


def finalize_usability(wb) -> None:
    """Freeze panes, widths, filters/tables on key DATA sheets; color audit."""
'''
    repl(BUILD, old_fin, new_fin)

    # Call color audit at end of finalize_usability
    t = BUILD.read_text()
    marker = "            f\"overflow pad {OVERFLOW_PAD} → CRITICAL if exceeded\"\n        )\n"
    if marker in t and "apply_formula_color_audit" not in t[t.find("def finalize_usability"):t.find("def finalize_usability")+2500]:
        insert = marker + "\n    apply_formula_color_audit(wb)\n"
        # only first occurrence inside finalize — the note capacity end
        idx = t.find("def finalize_usability")
        idx2 = t.find(marker, idx)
        if idx2 > 0:
            t = t[:idx2] + insert + t[idx2 + len(marker):]
            BUILD.write_text(t)
            print("wired apply_formula_color_audit into finalize")
        else:
            print("WARN: could not wire color audit call")
    else:
        # append call before end of function another way
        print("color audit call wiring check")

    # Ensure Font imported (already is)
    # DEMO D36 OK in build()
    t = BUILD.read_text()
    if "write_forecast_calendar" in t and 'D36' not in t[t.find("def build()"):t.find("def build()")+800]:
        old_b = "    write_forecast_calendar(wb[\"01_Assumptions\"])\n"
        # find exact
        import re as _re
        m = _re.search(r"write_forecast_calendar\([^\)]+\)\n", t)
        if m:
            old_b = m.group(0)
            new_b = old_b + (
                "    # DEMO completeness marker (Production overwrites with INCOMPLETE gate)\n"
                "    meta(wb[\"01_Assumptions\"], 36, 1, \"Production assumption completeness\")\n"
                "    calc(wb[\"01_Assumptions\"], 36, 4, '=\"OK — DEMO populated\"')\n"
            )
            # Only if not already there near build
            if "OK — DEMO populated" not in t:
                t = t.replace(old_b, new_b, 1)
                BUILD.write_text(t)
                print("added DEMO D36 OK")

    # Guide version strings
    repl_all(BUILD, "Stage5B_DEMO_v1.1", "Stage5B_DEMO_v1.2")
    repl_all(BUILD, "Stage5B_PRODUCTION_v1.1", "Stage5B_PRODUCTION_v1.2")
    repl_all(BUILD, "DEMO_v1.1", "DEMO_v1.2")
    repl_all(BUILD, "v1.1.xlsx", "v1.2.xlsx")

    print("DONE patch_stage5b_v12_apply")


if __name__ == "__main__":
    main()
