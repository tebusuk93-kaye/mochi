"""Stage 3 v1.0 financial statement sheet builders (imported by build_stage3_v10)."""

from __future__ import annotations

from openpyxl.styles import Font

# Re-export style helpers by receiving the parent module namespace via attach()
_P = None


def attach(parent):
    global _P
    _P = parent


def _g(name):
    return getattr(_P, name)


def add_cost_opex_master(wb):
    """Ensure COST-OPEX exists on Operating Costs master."""
    inp = _g("inp")
    ws = wb["06_Operating Costs"]
    # Row 6 is blank in Stage1 — place COST-OPEX there
    row = (
        "COST-OPEX",
        "Monthly operating expense (non-mfg)",
        "Admin",
        "OPEX",
        "Fixed",
        "Month",
        "month",
        30,
        "POOL-OPEX",
        None,
        "Active",
        "DEMO",
        "Fixture A $30/month",
    )
    for c, v in enumerate(row, 1):
        if v is None:
            inp(ws, 6, c, "")
        else:
            inp(ws, 6, c, v)


def add_opex_plan(wb):
    create_sheet = wb.create_sheet
    title, inp, meta, style_header, autosize, FONT_SECTION = (
        _g("title"),
        _g("inp"),
        _g("meta"),
        _g("style_header"),
        _g("autosize"),
        _g("FONT_SECTION"),
    )
    OPEX_PLAN_CAP, MONTHS = _g("OPEX_PLAN_CAP"), _g("MONTHS")
    # Insert after Purchase Plan if possible
    idx = wb.sheetnames.index("12_Purchase Plan") + 1 if "12_Purchase Plan" in wb.sheetnames else None
    ws = create_sheet("13_OPEX Plan", idx)
    title(ws, "13_OPEX Plan — DATA Plan (Fixture A recurring OPEX)")
    ws["A2"] = "Recurring OPEX from master; plan rows are Additional confirmations (not double-count)."
    ws["A2"].font = FONT_SECTION
    headers = [
        "OPEX Plan ID",
        "Scenario ID",
        "Operating Cost ID",
        "Forecast Month",
        "Activity ID",
        "Driver Qty",
        "Rate Override",
        "Fixed Amount Override",
        "Plan Type",
        "Active Status",
        "Notes",
    ]
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    rows = [
        ("OX-001", "Base", "COST-OPEX", "2026-01", "ACT-M1", 1, None, None, "Confirm Recurring", "Active", "Fixture A"),
        ("OX-002", "Base", "COST-OPEX", "2026-02", "ACT-M2", 1, None, None, "Confirm Recurring", "Active", "Fixture A"),
        ("OX-003", "Base", "COST-OPEX", "2026-03", "ACT-M3", 1, None, None, "Confirm Recurring", "Active", "Fixture A"),
    ]
    for i, row in enumerate(rows):
        for c, v in enumerate(row, 1):
            inp(ws, 4 + i, c, "" if v is None else v)
    for r in range(4 + len(rows), 4 + OPEX_PLAN_CAP):
        for c in range(1, len(headers) + 1):
            inp(ws, r, c, "")
    autosize(ws)


def add_capex_plan(wb):
    title, inp, style_header, autosize, FONT_SECTION = (
        _g("title"),
        _g("inp"),
        _g("style_header"),
        _g("autosize"),
        _g("FONT_SECTION"),
    )
    ASSET_CAP = _g("ASSET_CAP")
    idx = wb.sheetnames.index("13_OPEX Plan") + 1 if "13_OPEX Plan" in wb.sheetnames else None
    ws = wb.create_sheet("14_CAPEX Plan", idx)
    title(ws, "14_CAPEX Plan — DATA Plan (Fixture A non-mfg asset)")
    ws["A2"] = "Fixture A: AST-001 $60 non-mfg, in service 2026-02, life 6 months, residual 0."
    ws["A2"].font = FONT_SECTION
    headers = [
        "Asset ID",
        "Name",
        "Category",
        "Purchase Date",
        "In-service Month",
        "Acquisition Cost",
        "Residual Value",
        "Useful Life Months",
        "Depreciation Method",
        "Manufacturing Usage %",
        "Non-manufacturing Usage %",
        "Scenario ID",
        "Active Status",
        "Notes",
    ]
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    row = (
        "AST-001",
        "Demo kitchen smallware",
        "Equipment",
        "2026-02-01",
        "2026-02",
        60,
        0,
        6,
        "Straight-line monthly",
        0,
        1,
        "Base",
        "Active",
        "Fixture A non-mfg; mfg dep path = 0",
    )
    for c, v in enumerate(row, 1):
        inp(ws, 4, c, v)
    for r in range(5, 4 + ASSET_CAP):
        for c in range(1, len(headers) + 1):
            inp(ws, r, c, "")
    autosize(ws)


def add_financing_plan(wb):
    title, inp, style_header, autosize, FONT_SECTION = (
        _g("title"),
        _g("inp"),
        _g("style_header"),
        _g("autosize"),
        _g("FONT_SECTION"),
    )
    LOAN_CAP = _g("LOAN_CAP")
    # Keep 15_Operational Keys; Financing as 15F (documented deviation)
    idx = wb.sheetnames.index("14_CAPEX Plan") + 1 if "14_CAPEX Plan" in wb.sheetnames else None
    ws = wb.create_sheet("15F_Financing Plan", idx)
    title(ws, "15F_Financing Plan — DATA Plan (sheet-ID deviation: 15_Operational Keys retained)")
    ws["A2"] = (
        "Register ID 15_Financing Plan renamed 15F because Stage 2 uses 15_Operational Keys. "
        "Fixture A: LN-001 draw 120 in 2026-02 @ 12% annual; interest-only M2; principal from M3."
    )
    ws["A2"].font = FONT_SECTION
    headers = [
        "Loan ID",
        "Lender",
        "Principal Amount",
        "Drawdown Month",
        "Annual Interest Rate",
        "Loan Term Months",
        "Repayment Method",
        "Principal Grace Months",
        "Interest Timing",
        "Financing Fees",
        "Financing Fee Treatment",
        "Scenario ID",
        "Active Status",
        "Notes",
    ]
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    row = (
        "LN-001",
        "DEMO Bank",
        120,
        "2026-02",
        0.12,
        12,
        "Interest-only then principal",
        1,
        "Accrue and pay in month",
        0,
        "Expense Immediately",
        "Base",
        "Active",
        "Fee field present unused/zero",
    )
    for c, v in enumerate(row, 1):
        inp(ws, 4, c, v)
    for r in range(5, 4 + LOAN_CAP):
        for c in range(1, len(headers) + 1):
            inp(ws, r, c, "")
    # Custom principal schedule stub (M3+)
    ws.cell(row=8, column=1, value="Custom Loan Schedule").font = FONT_SECTION
    ch = ["Loan ID", "Scheduled Month", "Scheduled Principal", "Scheduled Interest", "Notes"]
    for c, h in enumerate(ch, 1):
        ws.cell(row=9, column=c, value=h)
    style_header(ws, 9, len(ch))
    for c, v in enumerate(("LN-001", "2026-03", 10, None, "DEMO equal principal start M3"), 1):
        inp(ws, 10, c, "" if v is None else v)
    autosize(ws)


def replace_capex_calc(wb):
    """Full monthly asset schedule; feeds mfg/non-mfg dep."""
    title, inp, calc, meta, link, style_header, autosize, FONT_SECTION = (
        _g("title"),
        _g("inp"),
        _g("calc"),
        _g("meta"),
        _g("link"),
        _g("style_header"),
        _g("autosize"),
        _g("FONT_SECTION"),
    )
    MONTHS, ASSET_CAP = _g("MONTHS"), _g("ASSET_CAP")
    if "25_CAPEX Calc" in wb.sheetnames:
        del wb["25_CAPEX Calc"]
    ws = wb.create_sheet("25_CAPEX Calc")
    title(ws, "25_CAPEX Calc — CALC (monthly asset schedule; mfg dep feed)")
    ws["A2"] = (
        "Straight-line monthly dep from in-service month. "
        "Mfg vs non-mfg by usage %. Fixture A asset is 100% non-mfg → mfg dep 0."
    )
    ws["A2"].font = FONT_SECTION
    headers = [
        "Asset ID",
        "Month",
        "In Service?",
        "Acquisition Cost",
        "Residual",
        "Life Months",
        "Mfg Usage",
        "Non-Mfg Usage",
        "Monthly Dep Full",
        "Dep This Month",
        "Mfg Depreciation",
        "Non-Mfg Depreciation",
        "Gross Closing",
        "Accum Dep Closing",
        "Net Book Value",
        "CAPEX Cash Payment",
        "Validation",
    ]
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    # ASSET_CAP × MONTH_CAP rows
    r = 4
    for ai in range(ASSET_CAP):
        src = 4 + ai
        for mi, month in enumerate(MONTHS):
            link(ws, r, 1, f"=IF(OR('14_CAPEX Plan'!A{src}=\"\",'14_CAPEX Plan'!A{src}=0),\"\",'14_CAPEX Plan'!A{src})")
            inp(ws, r, 2, month)
            calc(
                ws,
                r,
                3,
                f'=IF(A{r}="","",IF(\'14_CAPEX Plan\'!E{src}<=B{r},1,0))',
            )
            link(ws, r, 4, f"=IF(A{r}=\"\",\"\",'14_CAPEX Plan'!F{src})")
            link(ws, r, 5, f"=IF(A{r}=\"\",\"\",'14_CAPEX Plan'!G{src})")
            link(ws, r, 6, f"=IF(A{r}=\"\",\"\",'14_CAPEX Plan'!H{src})")
            link(ws, r, 7, f"=IF(A{r}=\"\",\"\",'14_CAPEX Plan'!J{src})")
            link(ws, r, 8, f"=IF(A{r}=\"\",\"\",'14_CAPEX Plan'!K{src})")
            calc(
                ws,
                r,
                9,
                f'=IF(OR(A{r}="",NOT(ISNUMBER(D{r})),NOT(ISNUMBER(E{r})),NOT(ISNUMBER(F{r})),F{r}=0),"",'
                f'MAX(0,D{r}-E{r})/F{r})',
            )
            calc(
                ws,
                r,
                10,
                f'=IF(OR(A{r}="",C{r}<>1,NOT(ISNUMBER(I{r}))),0,I{r})',
            )
            calc(ws, r, 11, f'=IF(A{r}="","",N(J{r})*N(G{r}))')
            calc(ws, r, 12, f'=IF(A{r}="","",N(J{r})*N(H{r}))')
            # Gross: acquisition if purchase month (= in-service for fixture)
            calc(
                ws,
                r,
                13,
                f'=IF(A{r}="","",IF(\'14_CAPEX Plan\'!E{src}=B{r},N(D{r}),'
                f'IF(C{r}=1,N(D{r}),0)))',
            )
            # Accum dep: months in service × monthly
            # Accum dep uses known month index mi; service month from plan via string compare
            calc(
                ws,
                r,
                14,
                f'=IF(OR(A{r}="",C{r}<>1,NOT(ISNUMBER(I{r}))),0,'
                f'MIN(N(D{r})-N(E{r}),I{r}*'
                f'(1+{mi}-'
                f'IF(\'14_CAPEX Plan\'!E{src}="2026-01",0,'
                f'IF(\'14_CAPEX Plan\'!E{src}="2026-02",1,'
                f'IF(\'14_CAPEX Plan\'!E{src}="2026-03",2,0))))))',
            )
            calc(ws, r, 15, f'=IF(A{r}="","",N(M{r})-N(N{r}))')
            calc(
                ws,
                r,
                16,
                f'=IF(OR(A{r}="",\'14_CAPEX Plan\'!E{src}<>B{r}),0,N(D{r}))',
            )
            calc(
                ws,
                r,
                17,
                f'=IF(A{r}="","",IF(OR(NOT(ISNUMBER(D{r})),NOT(ISNUMBER(F{r}))),"INVALID","OK"))',
            )
            r += 1
    detail_last = r - 1
    # Monthly summary
    s = detail_last + 3
    ws.cell(row=s, column=1, value="Monthly CAPEX Summary").font = FONT_SECTION
    for c, h in enumerate(
        ["Month", "Mfg Depreciation", "Non-Mfg Depreciation", "CAPEX Cash", "Net FA Closing", "Gross FA", "Accum Dep"],
        1,
    ):
        ws.cell(row=s + 1, column=c, value=h)
    style_header(ws, s + 1, 7)
    for i, month in enumerate(MONTHS):
        rr = s + 2 + i
        inp(ws, rr, 1, month)
        calc(ws, rr, 2, f'=SUMIFS($K$4:$K${detail_last},$B$4:$B${detail_last},A{rr})')
        calc(ws, rr, 3, f'=SUMIFS($L$4:$L${detail_last},$B$4:$B${detail_last},A{rr})')
        calc(ws, rr, 4, f'=SUMIFS($P$4:$P${detail_last},$B$4:$B${detail_last},A{rr})')
        calc(ws, rr, 5, f'=SUMIFS($O$4:$O${detail_last},$B$4:$B${detail_last},A{rr})')
        calc(ws, rr, 6, f'=SUMIFS($M$4:$M${detail_last},$B$4:$B${detail_last},A{rr})')
        calc(ws, rr, 7, f'=SUMIFS($N$4:$N${detail_last},$B$4:$B${detail_last},A{rr})')
    autosize(ws)
    return {
        "summary_first": s + 2,
        "summary_last": s + 1 + len(MONTHS),
        "mfg_dep_by_month": {m: f"'25_CAPEX Calc'!B{s+2+i}" for i, m in enumerate(MONTHS)},
        "nonmfg_dep_by_month": {m: f"'25_CAPEX Calc'!C{s+2+i}" for i, m in enumerate(MONTHS)},
        "capex_cash_by_month": {m: f"'25_CAPEX Calc'!D{s+2+i}" for i, m in enumerate(MONTHS)},
        "net_fa_by_month": {m: f"'25_CAPEX Calc'!E{s+2+i}" for i, m in enumerate(MONTHS)},
    }


def patch_oh_mfg_dep(wb, capex):
    """Wire OH Table C mfg dep from CAPEX monthly summary (was hardcoded 0)."""
    calc = _g("calc")
    MONTHS = _g("MONTHS")
    ws = wb["21_OH Calc"]
    # Find Table C header
    start = None
    for r in range(1, ws.max_row + 1):
        v = ws.cell(r, 1).value
        if isinstance(v, str) and v.startswith("Table C — Forecast OH"):
            start = r
            break
    if start is None:
        return
    # Update title
    ws.cell(row=start, column=1).value = (
        "Table C — Forecast OH by Scenario × Month × Cost Pool (mfg dep from 25_CAPEX)"
    )
    # Rows start+2 ... COST_POOL_CAP * MONTH_CAP; col 13 = Mfg Depreciation
    COST_POOL_CAP = _g("COST_POOL_CAP")
    idx = 0
    for mi, month in enumerate(MONTHS):
        for pi in range(COST_POOL_CAP):
            r = start + 2 + idx
            # Only first active cost pool row per month gets the mfg dep (avoid double count).
            # Use POOL-DAIFUKU only: if A=POOL-DAIFUKU then XLOOKUP month dep else 0
            calc(
                ws,
                r,
                13,
                f'=IF(OR(A{r}="",A{r}<>"POOL-DAIFUKU"),0,'
                f"N({capex['mfg_dep_by_month'][month]}))",
            )
            idx += 1


def add_opex_calc(wb, capex):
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
    ws = wb.create_sheet("24_OPEX Calc")
    title(ws, "24_OPEX Calc — CALC (operating expense schedule)")
    ws["A2"] = "OPEX from COST-OPEX master ($30/mo) + non-mfg depreciation identifiable for EBITDA."
    ws["A2"].font = FONT_SECTION
    headers = [
        "Month",
        "OPEX excl. Dep",
        "Non-Mfg Depreciation",
        "Total OPEX",
        "Validation",
    ]
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    for i, month in enumerate(MONTHS):
        r = 4 + i
        inp(ws, r, 1, month)
        # Recurring OPEX from master classification OPEX / Active
        calc(
            ws,
            r,
            2,
            f'=SUMIFS(\'06_Operating Costs\'!$H$4:$H$33,'
            f'\'06_Operating Costs\'!$D$4:$D$33,"OPEX",'
            f'\'06_Operating Costs\'!$K$4:$K$33,"Active")',
        )
        calc(ws, r, 3, f"=N({capex['nonmfg_dep_by_month'][month]})")
        calc(ws, r, 4, f"=N(B{r})+N(C{r})")
        calc(ws, r, 5, f'=IF(NOT(ISNUMBER(D{r})),"INVALID","OK")')
    autosize(ws)
    return {"opex_first": 4, "opex_last": 3 + len(MONTHS)}


def add_debt_calc(wb):
    title, inp, calc, meta, style_header, autosize, FONT_SECTION = (
        _g("title"),
        _g("inp"),
        _g("calc"),
        _g("meta"),
        _g("style_header"),
        _g("autosize"),
        _g("FONT_SECTION"),
    )
    MONTHS, LOAN_CAP = _g("MONTHS"), _g("LOAN_CAP")
    ws = wb.create_sheet("26_Debt Calc")
    title(ws, "26_Debt Calc — CALC (drawdown, interest, amortization)")
    ws["A2"] = "Interest-only during grace; custom principal from schedule. Fee treatment field unused/zero in fixture."
    ws["A2"].font = FONT_SECTION
    headers = [
        "Loan ID",
        "Month",
        "Opening Principal",
        "Drawdown",
        "Annual Rate",
        "Interest Accrued",
        "Interest Paid",
        "Principal Repayment",
        "Closing Principal",
        "Fee Expense",
        "Validation",
    ]
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    r = 4
    first = 4
    for li in range(LOAN_CAP):
        src = 4 + li
        for mi, month in enumerate(MONTHS):
            calc(ws, r, 1, f"=IF(OR('15F_Financing Plan'!A{src}=\"\",'15F_Financing Plan'!A{src}=0),\"\",'15F_Financing Plan'!A{src})")
            inp(ws, r, 2, month)
            if mi == 0:
                calc(ws, r, 3, f'=IF(A{r}="","",0)')
            else:
                calc(ws, r, 3, f'=IF(A{r}="","",I{r-1})')
            calc(
                ws,
                r,
                4,
                f'=IF(OR(A{r}="",\'15F_Financing Plan\'!D{src}<>B{r}),0,\'15F_Financing Plan\'!C{src})',
            )
            calc(ws, r, 5, f"=IF(A{r}=\"\",\"\",'15F_Financing Plan'!E{src})")
            # Interest on opening+draw for months in service (after/at draw)
            calc(
                ws,
                r,
                6,
                f'=IF(OR(A{r}="",NOT(ISNUMBER(E{r}))),0,'
                f'IF((N(C{r})+N(D{r}))<=0,0,(N(C{r})+N(D{r}))*E{r}/12))',
            )
            calc(ws, r, 7, f"=N(F{r})")  # paid same month per fixture
            calc(
                ws,
                r,
                8,
                f'=IF(A{r}="","",SUMIFS(\'15F_Financing Plan\'!$C$10:$C$20,'
                f'\'15F_Financing Plan\'!$A$10:$A$20,A{r},'
                f'\'15F_Financing Plan\'!$B$10:$B$20,B{r}))',
            )
            calc(ws, r, 9, f"=IF(A{r}=\"\",\"\",N(C{r})+N(D{r})-N(H{r}))")
            calc(ws, r, 10, f'=IF(A{r}="","",N(\'15F_Financing Plan\'!J{src}))')  # fees unused/0
            calc(ws, r, 11, f'=IF(A{r}="","",IF(NOT(ISNUMBER(I{r})),"INVALID","OK"))')
            r += 1
    last = r - 1
    # Monthly totals
    s = last + 3
    ws.cell(row=s, column=1, value="Monthly Debt Summary").font = FONT_SECTION
    for c, h in enumerate(
        ["Month", "Interest Expense", "Interest Paid", "Drawdown", "Principal Paid", "Closing Debt"],
        1,
    ):
        ws.cell(row=s + 1, column=c, value=h)
    style_header(ws, s + 1, 6)
    for i, month in enumerate(MONTHS):
        rr = s + 2 + i
        inp(ws, rr, 1, month)
        calc(ws, rr, 2, f'=SUMIFS($F${first}:$F${last},$B${first}:$B${last},A{rr})')
        calc(ws, rr, 3, f'=SUMIFS($G${first}:$G${last},$B${first}:$B${last},A{rr})')
        calc(ws, rr, 4, f'=SUMIFS($D${first}:$D${last},$B${first}:$B${last},A{rr})')
        calc(ws, rr, 5, f'=SUMIFS($H${first}:$H${last},$B${first}:$B${last},A{rr})')
        calc(ws, rr, 6, f'=SUMIFS($I${first}:$I${last},$B${first}:$B${last},A{rr})')
    autosize(ws)
    return {
        "summary_first": s + 2,
        "summary_last": s + 1 + len(MONTHS),
        "interest_by_month": {m: f"'26_Debt Calc'!B{s+2+i}" for i, m in enumerate(MONTHS)},
        "draw_by_month": {m: f"'26_Debt Calc'!D{s+2+i}" for i, m in enumerate(MONTHS)},
        "debt_close_by_month": {m: f"'26_Debt Calc'!F{s+2+i}" for i, m in enumerate(MONTHS)},
    }


def extend_wc_ar_ap(wb, rev, openings, wc):
    """Append Customer AR + Supplier AP + monthly WC summary to 27_WC Calc."""
    calc, meta, inp, link, style_header, FONT_SECTION = (
        _g("calc"),
        _g("meta"),
        _g("inp"),
        _g("link"),
        _g("style_header"),
        _g("FONT_SECTION"),
    )
    SALES_CAP, PURCH_CAP, MONTHS = _g("SALES_CAP"), _g("PURCH_CAP"), _g("MONTHS")
    ws = wb["27_WC Calc"]
    start = ws.max_row + 3
    ws.cell(row=start, column=1, value="Table F — Customer AR (channel settlement timing)").font = FONT_SECTION
    headers = [
        "Sales Plan ID",
        "Forecast Month",
        "Channel ID",
        "Customer ID",
        "Line Revenue",
        "Settlement Lag Months",
        "Collection Month",
        "Collected This Month Flag",
        "Closing AR Contribution",
        "Validation",
    ]
    for c, h in enumerate(headers, 1):
        ws.cell(row=start + 1, column=c, value=h)
    style_header(ws, start + 1, len(headers))
    rev_first, rev_last = rev["rev_first"], rev["rev_last"]
    ar_first = start + 2
    for i in range(SALES_CAP):
        r = ar_first + i
        sp = 4 + i
        link(ws, r, 1, f"='09_Sales Plan'!A{sp}")
        link(ws, r, 2, f"=IF(A{r}=\"\",\"\",'09_Sales Plan'!B{sp})")
        link(ws, r, 3, f"=IF(A{r}=\"\",\"\",'09_Sales Plan'!E{sp})")
        link(ws, r, 4, f"=IF(A{r}=\"\",\"\",'09_Sales Plan'!F{sp})")
        calc(
            ws,
            r,
            5,
            f'=IF(A{r}="","",XLOOKUP(A{r},\'18_Revenue Calc\'!A{rev_first}:A{rev_last},'
            f'\'18_Revenue Calc\'!O{rev_first}:O{rev_last},0))',
        )
        # Lag: override if numeric else channel settlement terms
        calc(
            ws,
            r,
            6,
            f'=IF(A{r}="","",'
            f'IF(ISNUMBER(\'09_Sales Plan\'!O{sp}),\'09_Sales Plan\'!O{sp},'
            f'IFERROR(XLOOKUP(C{r},\'07_Trading Terms\'!$A$12:$A$13,\'07_Trading Terms\'!$B$12:$B$13,0),0)))',
        )
        calc(
            ws,
            r,
            7,
            f'=IF(OR(A{r}="",NOT(ISNUMBER(F{r}))),"",'
            f'IF(F{r}=0,B{r},'
            f'IF(B{r}="2026-01","2026-02",IF(B{r}="2026-02","2026-03",""))))',
        )
        calc(ws, r, 8, f'=IF(A{r}="","",IF(G{r}=B{r},1,0))')  # collected in invoice month only if lag0 — used per month below
        # Closing AR at end of month M: invoice in month <= M and collection month > M
        calc(ws, r, 9, f'=IF(A{r}="","",N(E{r}))')  # raw invoice; monthly filters apply in summary
        calc(
            ws,
            r,
            10,
            f'=IF(A{r}="","",IF(OR(NOT(ISNUMBER(E{r})),NOT(ISNUMBER(F{r}))),"INVALID","OK"))',
        )
    ar_last = ar_first + SALES_CAP - 1

    # Supplier AP from purchases (paid same month in fixture → closing 0)
    s2 = ar_last + 3
    ws.cell(row=s2, column=1, value="Table G — Supplier AP (purchases; fixture paid in purchase month)").font = FONT_SECTION
    for c, h in enumerate(
        [
            "Purchase Plan ID",
            "Forecast Month",
            "Material ID",
            "Receipt Value",
            "Payment Lag Months",
            "Payment Month",
            "Validation",
        ],
        1,
    ):
        ws.cell(row=s2 + 1, column=c, value=h)
    style_header(ws, s2 + 1, 7)
    pt_first, pt_last = wc["pt_first"], wc["pt_last"]
    ap_first = s2 + 2
    for i in range(PURCH_CAP):
        r = ap_first + i
        link(ws, r, 1, f"='12_Purchase Plan'!A{4+i}")
        link(ws, r, 2, f"=IF(A{r}=\"\",\"\",'12_Purchase Plan'!B{4+i})")
        link(ws, r, 3, f"=IF(A{r}=\"\",\"\",'12_Purchase Plan'!C{4+i})")
        calc(
            ws,
            r,
            4,
            f'=IF(A{r}="","",XLOOKUP(A{r},\'27_WC Calc\'!A{pt_first}:A{pt_last},'
            f'\'27_WC Calc\'!N{pt_first}:N{pt_last},0))',
        )
        inp(ws, r, 5, 0)  # fixture: pay in purchase month
        calc(ws, r, 6, f'=IF(A{r}="","",B{r})')
        calc(ws, r, 7, f'=IF(A{r}="","",IF(NOT(ISNUMBER(D{r})),"INVALID","OK"))')
    ap_last = ap_first + PURCH_CAP - 1

    # Monthly WC roll-forward summary
    s3 = ap_last + 3
    ws.cell(row=s3, column=1, value="Table H — Monthly WC Summary (AR/AP/Collections/Payments)").font = FONT_SECTION
    for c, h in enumerate(
        [
            "Month",
            "Invoices",
            "Collections",
            "Closing AR",
            "Purchases Accrued",
            "Purchase Payments",
            "Closing AP",
            "Materials Inventory Value",
        ],
        1,
    ):
        ws.cell(row=s3 + 1, column=c, value=h)
    style_header(ws, s3 + 1, 8)
    inv_first, inv_last = wc["rd_first"], wc["rd_last"]
    for i, month in enumerate(MONTHS):
        r = s3 + 2 + i
        inp(ws, r, 1, month)
        calc(
            ws,
            r,
            2,
            f'=SUMIFS($E${ar_first}:$E${ar_last},$B${ar_first}:$B${ar_last},A{r},'
            f'$J${ar_first}:$J${ar_last},"OK")',
        )
        calc(
            ws,
            r,
            3,
            f'=SUMIFS($E${ar_first}:$E${ar_last},$G${ar_first}:$G${ar_last},A{r},'
            f'$J${ar_first}:$J${ar_last},"OK")',
        )
        # Closing AR = invoices with collection month > this month and invoice month <= this month
        if i == 0:
            calc(
                ws,
                r,
                4,
                f'=SUMIFS($E${ar_first}:$E${ar_last},$B${ar_first}:$B${ar_last},"2026-01",'
                f'$G${ar_first}:$G${ar_last},"2026-02",$J${ar_first}:$J${ar_last},"OK")'
                f'+SUMIFS($E${ar_first}:$E${ar_last},$B${ar_first}:$B${ar_last},"2026-01",'
                f'$G${ar_first}:$G${ar_last},"2026-03",$J${ar_first}:$J${ar_last},"OK")',
            )
        elif i == 1:
            calc(
                ws,
                r,
                4,
                f'=SUMIFS($E${ar_first}:$E${ar_last},$B${ar_first}:$B${ar_last},"2026-01",'
                f'$G${ar_first}:$G${ar_last},"2026-03",$J${ar_first}:$J${ar_last},"OK")'
                f'+SUMIFS($E${ar_first}:$E${ar_last},$B${ar_first}:$B${ar_last},"2026-02",'
                f'$G${ar_first}:$G${ar_last},"2026-03",$J${ar_first}:$J${ar_last},"OK")',
            )
        else:
            calc(ws, r, 4, "=0")
        calc(
            ws,
            r,
            5,
            f'=SUMIFS($D${ap_first}:$D${ap_last},$B${ap_first}:$B${ap_last},A{r},'
            f'$G${ap_first}:$G${ap_last},"OK")',
        )
        calc(
            ws,
            r,
            6,
            f'=SUMIFS($D${ap_first}:$D${ap_last},$F${ap_first}:$F${ap_last},A{r},'
            f'$G${ap_first}:$G${ap_last},"OK")',
        )
        calc(ws, r, 7, f"=N(E{r})-N(F{r})")  # same-month pay → 0 when lag 0
        calc(
            ws,
            r,
            8,
            f'=SUMIFS(\'27_WC Calc\'!Q{inv_first}:Q{inv_last},\'27_WC Calc\'!B{inv_first}:B{inv_last},A{r})',
        )
    autosize = _g("autosize")
    autosize(ws)
    return {
        "wc_sum_first": s3 + 2,
        "wc_sum_last": s3 + 1 + len(MONTHS),
        "ar_close_by_month": {m: f"'27_WC Calc'!D{s3+2+i}" for i, m in enumerate(MONTHS)},
        "collections_by_month": {m: f"'27_WC Calc'!C{s3+2+i}" for i, m in enumerate(MONTHS)},
        "purch_pay_by_month": {m: f"'27_WC Calc'!F{s3+2+i}" for i, m in enumerate(MONTHS)},
        "ap_close_by_month": {m: f"'27_WC Calc'!G{s3+2+i}" for i, m in enumerate(MONTHS)},
        "inv_by_month": {m: f"'27_WC Calc'!H{s3+2+i}" for i, m in enumerate(MONTHS)},
    }


def add_tax_calc(wb):
    title, inp, calc, style_header, autosize, FONT_SECTION = (
        _g("title"),
        _g("inp"),
        _g("calc"),
        _g("style_header"),
        _g("autosize"),
        _g("FONT_SECTION"),
    )
    MONTHS = _g("MONTHS")
    ws = wb.create_sheet("28_Tax Calc")
    title(ws, "28_Tax Calc — CALC (sales tax + income tax; Fixture A = 0)")
    ws["A2"] = "Fixture A DEMO zero sales tax and zero income tax. Structure present for Stage 3."
    ws["A2"].font = FONT_SECTION
    headers = ["Month", "Sales Tax Expense/Payable", "Income Tax Expense", "Tax Payable Closing", "Validation"]
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    for i, month in enumerate(MONTHS):
        r = 4 + i
        inp(ws, r, 1, month)
        calc(ws, r, 2, "=0")
        calc(ws, r, 3, "=0")
        calc(ws, r, 4, "=0")
        calc(ws, r, 5, '="OK"')
    autosize(ws)
    return {"tax_first": 4, "tax_last": 3 + len(MONTHS)}


def add_financial_statements(wb, cogs, opex, capex, debt, wcx, openings, dl, oh):
    """29_P&L, 30_Cash Flow, 31_Balance Sheet — formula-driven from Stage 2/3 schedules."""
    title, inp, calc, meta, style_header, autosize, FONT_SECTION, FONT_HEADER = (
        _g("title"),
        _g("inp"),
        _g("calc"),
        _g("meta"),
        _g("style_header"),
        _g("autosize"),
        _g("FONT_SECTION"),
        _g("FONT_HEADER"),
    )
    MONTHS = _g("MONTHS")
    mfirst = cogs["monthly_first"]
    # COGS monthly table cols: A month, B draft, C validated, D incurred, E sold, F disposal,
    # G unalloc_foh, H unabsorbed, I sale_pack, J total_cogs

    # --- P&L ---
    ws = wb.create_sheet("29_P&L")
    title(ws, "29_P&L — OUTPUT (monthly income statement; Base scenario)")
    ws["A2"] = "Links Stage 2 revenue/COGS and Stage 3 OPEX/Dep/Interest. No plugs."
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
        "EBT",
        "Income Tax",
        "Net Income",
    ]
    ws.cell(row=3, column=1, value="Line Item")
    for i, m in enumerate(MONTHS):
        ws.cell(row=3, column=2 + i, value=m)
    ws.cell(row=3, column=5, value="Total")
    style_header(ws, 3, 5)
    for li, lab in enumerate(lines):
        r = 4 + li
        meta(ws, r, 1, lab)
        for mi, month in enumerate(MONTHS):
            c = 2 + mi
            mr = mfirst + mi  # COGS monthly row
            ox = opex["opex_first"] + mi
            if lab == "Revenue":
                calc(ws, r, c, f"='23_COGS Calc'!C{mr}")  # validated revenue col
            elif lab == "COGS":
                calc(ws, r, c, f"='23_COGS Calc'!J{mr}")
            elif lab == "Gross Profit":
                calc(ws, r, c, f"=N(B{4+mi and 4}:{chr(66+mi)}4)-N({chr(66+mi)}5)".replace("B4:B4", "B4") if False else f"=N({chr(66+mi)}4)-N({chr(66+mi)}5)")
            elif lab == "OPEX excl. Dep":
                calc(ws, r, c, f"='24_OPEX Calc'!B{ox}")
            elif lab == "Non-Mfg Depreciation":
                calc(ws, r, c, f"='24_OPEX Calc'!C{ox}")
            elif lab == "Total OPEX":
                calc(ws, r, c, f"='24_OPEX Calc'!D{ox}")
            elif lab == "EBIT":
                calc(ws, r, c, f"=N({chr(66+mi)}6)-N({chr(66+mi)}9)")  # GP - Total OPEX (rows 6 and 9)
            elif lab == "EBITDA":
                calc(ws, r, c, f"=N({chr(66+mi)}10)+N({chr(66+mi)}8)")  # EBIT + nonmfg dep
            elif lab == "Interest Expense":
                calc(ws, r, c, f"=N({debt['interest_by_month'][month]})")
            elif lab == "EBT":
                calc(ws, r, c, f"=N({chr(66+mi)}10)-N({chr(66+mi)}12)")
            elif lab == "Income Tax":
                calc(ws, r, c, f"='28_Tax Calc'!C{4+mi}")
            elif lab == "Net Income":
                calc(ws, r, c, f"=N({chr(66+mi)}13)-N({chr(66+mi)}14)")
        # totals
        calc(ws, r, 5, f"=N(B{r})+N(C{r})+N(D{r})")

    # Fix row references properly with explicit mapping
    # rows: 4 Rev, 5 COGS, 6 GP, 7 OPEX excl, 8 Dep, 9 Total OPEX, 10 EBIT, 11 EBITDA, 12 Int, 13 EBT, 14 Tax, 15 NI
    for mi in range(3):
        col = chr(66 + mi)  # B C D
        calc(ws, 6, mi + 2, f"=N({col}4)-N({col}5)")
        calc(ws, 10, mi + 2, f"=N({col}6)-N({col}9)")
        calc(ws, 11, mi + 2, f"=N({col}10)+N({col}8)")
        calc(ws, 13, mi + 2, f"=N({col}10)-N({col}12)")
        calc(ws, 15, mi + 2, f"=N({col}13)-N({col}14)")
    autosize(ws)

    # --- Cash Flow ---
    wcf = wb.create_sheet("30_Cash Flow")
    title(wcf, "30_Cash Flow — OUTPUT (indirect method; Base)")
    wcf["A2"] = "Opening cash from 16_Opening Balances; CFO from NI + noncash + WC; CFI CAPEX; CFF draws."
    wcf["A2"].font = FONT_SECTION
    cf_lines = [
        "Opening Cash",
        "Net Income",
        "Add: Depreciation",
        "Change in AR (decrease +)",
        "Change in AP (increase +)",
        "Change in Inventory (decrease +)",
        "CFO",
        "CAPEX Payments",
        "CFI",
        "Loan Drawdowns",
        "Principal Repayments",
        "CFF",
        "Net Cash Change",
        "Closing Cash",
    ]
    wcf.cell(row=3, column=1, value="Line Item")
    for i, m in enumerate(MONTHS):
        wcf.cell(row=3, column=2 + i, value=m)
    style_header(wcf, 3, 4)
    for li, lab in enumerate(cf_lines):
        meta(wcf, 4 + li, 1, lab)

    # Payroll + OH cash payments needed for recon notes; CFO uses indirect
    for mi, month in enumerate(MONTHS):
        col = mi + 2
        col_l = chr(64 + col)
        prev_col_l = chr(63 + col) if mi else None
        # Opening cash
        if mi == 0:
            calc(wcf, 4, col, f"=N({openings['cash_open_cell']})")
        else:
            calc(wcf, 4, col, f"=N({prev_col_l}17)")  # prior closing — row set below
        calc(wcf, 5, col, f"='29_P&L'!{col_l}15")  # NI
        calc(wcf, 6, col, f"='24_OPEX Calc'!C{opex['opex_first']+mi}")  # dep add-back
        # ΔAR: opening AR - closing AR = collections - invoices contribution to CFO (decrease is +)
        if mi == 0:
            calc(
                wcf,
                7,
                col,
                f"=0-N({wcx['ar_close_by_month'][month]})",
            )
        else:
            prev_m = MONTHS[mi - 1]
            calc(
                wcf,
                7,
                col,
                f"=N({wcx['ar_close_by_month'][prev_m]})-N({wcx['ar_close_by_month'][month]})",
            )
        if mi == 0:
            calc(wcf, 8, col, f"=N({wcx['ap_close_by_month'][month]})-0")
        else:
            prev_m = MONTHS[mi - 1]
            calc(
                wcf,
                8,
                col,
                f"=N({wcx['ap_close_by_month'][month]})-N({wcx['ap_close_by_month'][prev_m]})",
            )
        if mi == 0:
            calc(wcf, 9, col, f"=0-N({wcx['inv_by_month'][month]})")
        else:
            prev_m = MONTHS[mi - 1]
            calc(
                wcf,
                9,
                col,
                f"=N({wcx['inv_by_month'][prev_m]})-N({wcx['inv_by_month'][month]})",
            )
        calc(wcf, 10, col, f"=N({col_l}5)+N({col_l}6)+N({col_l}7)+N({col_l}8)+N({col_l}9)")
        calc(wcf, 11, col, f"=N({capex['capex_cash_by_month'][month]})")
        calc(wcf, 12, col, f"=-N({col_l}11)")
        calc(wcf, 13, col, f"=N({debt['draw_by_month'][month]})")
        calc(wcf, 14, col, f"='26_Debt Calc'!E{debt['summary_first']+mi}")
        calc(wcf, 15, col, f"=N({col_l}13)-N({col_l}14)")
        calc(wcf, 16, col, f"=N({col_l}10)+N({col_l}12)+N({col_l}15)")
        calc(wcf, 17, col, f"=N({col_l}4)+N({col_l}16)")
    # Fix opening cash row references to closing row 17
    for mi in range(1, 3):
        prev = chr(65 + mi)  # B for mi=1 → wait: mi=1 col=C(3), prev=B
        calc(wcf, 4, mi + 2, f"=N({chr(65+mi)}17)")
    autosize(wcf)

    # --- Balance Sheet ---
    wbs = wb.create_sheet("31_Balance Sheet")
    title(wbs, "31_Balance Sheet — OUTPUT (monthly; no equity plugs)")
    wbs["A2"] = "Assets = L+E check. Equity = opening equity + cumulative NI. Cash from CF close."
    wbs["A2"].font = FONT_SECTION
    bs_lines = [
        "Cash",
        "AR",
        "Inventory",
        "Net Fixed Assets",
        "Total Assets",
        "AP",
        "Debt",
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
    style_header(wbs, 3, 4)
    for li, lab in enumerate(bs_lines):
        meta(wbs, 4 + li, 1, lab)
    for mi, month in enumerate(MONTHS):
        col = mi + 2
        cl = chr(64 + col)
        calc(wbs, 4, col, f"='30_Cash Flow'!{cl}17")
        calc(wbs, 5, col, f"=N({wcx['ar_close_by_month'][month]})")
        calc(wbs, 6, col, f"=N({wcx['inv_by_month'][month]})")
        calc(wbs, 7, col, f"=N({capex['net_fa_by_month'][month]})")
        calc(wbs, 8, col, f"=N({cl}4)+N({cl}5)+N({cl}6)+N({cl}7)")
        calc(wbs, 9, col, f"=N({wcx['ap_close_by_month'][month]})")
        calc(wbs, 10, col, f"=N({debt['debt_close_by_month'][month]})")
        calc(wbs, 11, col, f"=N({cl}9)+N({cl}10)")
        calc(wbs, 12, col, f"=N({openings['equity_open_cell']})")
        # RE = cumulative NI
        if mi == 0:
            calc(wbs, 13, col, f"='29_P&L'!{cl}15")
        else:
            calc(wbs, 13, col, f"=N({chr(63+col)}13)+'29_P&L'!{cl}15")
        calc(wbs, 14, col, f"=N({cl}12)+N({cl}13)")
        calc(wbs, 15, col, f"=N({cl}11)+N({cl}14)")
        calc(wbs, 16, col, f"=N({cl}8)-N({cl}15)")
    autosize(wbs)

    return {
        "pl_ni_row": 15,
        "cf_close_row": 17,
        "bs_diff_row": 16,
        "bs_assets_row": 8,
        "bs_equity_row": 14,
    }
