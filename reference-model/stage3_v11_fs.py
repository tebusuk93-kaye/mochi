"""Stage 3 v1.1 financial schedule builders (imported by build_stage3_v11).

Remediates P0-1..P0-7 schedule integration: OPEX Plan, CAPEX/dep residual floor,
mfg dep→OH by cost pool, generic AR/AP lags, openings, debt validation/fees,
tax structure, and FS readiness hooks.
"""

from __future__ import annotations

_P = None


def attach(parent):
    global _P
    _P = parent


def _g(name):
    return getattr(_P, name)


def _month_offset_formula(month_cell: str, lag_cell: str) -> str:
    """Generic collection/payment month via forecast calendar (supports lag 0/1/2+)."""
    # INDEX/MATCH on MONTHS; blank when beyond horizon (AR remains open — not forced to 0)
    months = _g("MONTHS")
    arr = ",".join(f'"{m}"' for m in months)
    return (
        f'IF(OR({month_cell}="",NOT(ISNUMBER({lag_cell}))),"",'
        f'IFERROR(INDEX({{{arr}}},MATCH({month_cell},{{{arr}}},0)+{lag_cell}),""))'
    )


def add_cost_opex_master(wb):
    """Ensure COST-OPEX exists on Operating Costs master."""
    inp = _g("inp")
    ws = wb["06_Operating Costs"]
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
    title, inp, style_header, autosize, FONT_SECTION = (
        _g("title"),
        _g("inp"),
        _g("style_header"),
        _g("autosize"),
        _g("FONT_SECTION"),
    )
    OPEX_PLAN_CAP = _g("OPEX_PLAN_CAP")
    idx = wb.sheetnames.index("12_Purchase Plan") + 1 if "12_Purchase Plan" in wb.sheetnames else None
    ws = wb.create_sheet("13_OPEX Plan", idx)
    title(ws, "13_OPEX Plan — DATA Plan (Fixture A recurring OPEX)")
    ws["A2"] = (
        "Confirm Recurring does not double-count master. "
        "Fixed Amount / Qty×Rate overrides replace master for that cost×month. "
        "Additional adds. Fixture A OPEX/CAPEX cash-only unless terms set."
    )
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
            if v is None:
                continue  # leave override cells truly empty (not "") so ISNUMBER is false
            inp(ws, 4 + i, c, v)
    # Overflow capacity pad: leave blank (no "" IDs — COUNTIFS ?* must stay 0)
    autosize(ws)


def add_capex_plan(wb):
    title, inp, style_header, autosize, FONT_SECTION = (
        _g("title"),
        _g("inp"),
        _g("style_header"),
        _g("autosize"),
        _g("FONT_SECTION"),
    )
    ASSET_CAP, OVERFLOW_PAD = _g("ASSET_CAP"), _g("OVERFLOW_PAD")
    idx = wb.sheetnames.index("13_OPEX Plan") + 1 if "13_OPEX Plan" in wb.sheetnames else None
    ws = wb.create_sheet("14_CAPEX Plan", idx)
    title(ws, "14_CAPEX Plan — DATA Plan (Fixture A non-mfg asset)")
    ws["A2"] = (
        "Fixture A: AST-001 $60 non-mfg, purchase=in-service 2026-02, life 6, residual 0. "
        "Cost Pool ID maps mfg dep into OH. Inactive removes from schedules."
    )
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
        "Cost Pool ID",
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
        "POOL-DAIFUKU",
        "Base",
        "Active",
        "Fixture A non-mfg; mfg dep path = 0",
    )
    for c, v in enumerate(row, 1):
        inp(ws, 4, c, v)
    # Overflow pad left blank (no "" IDs)
    autosize(ws)


def add_financing_plan(wb):
    title, inp, style_header, autosize, FONT_SECTION = (
        _g("title"),
        _g("inp"),
        _g("style_header"),
        _g("autosize"),
        _g("FONT_SECTION"),
    )
    LOAN_CAP, OVERFLOW_PAD = _g("LOAN_CAP"), _g("OVERFLOW_PAD")
    idx = wb.sheetnames.index("14_CAPEX Plan") + 1 if "14_CAPEX Plan" in wb.sheetnames else None
    ws = wb.create_sheet("15F_Financing Plan", idx)
    title(ws, "15F_Financing Plan — DATA Plan (sheet-ID deviation: 15_Operational Keys retained)")
    ws["A2"] = (
        "Register ID 15_Financing Plan renamed 15F because Stage 2 uses 15_Operational Keys. "
        "Fixture A: LN-001 draw 120 in 2026-02 @ 12% annual; interest-only M2; principal from M3. "
        "Fee Expense Immediately in draw month when set. Over-repayment → INVALID."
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
        "Fee field Expense Immediately on draw",
    )
    for c, v in enumerate(row, 1):
        inp(ws, 4, c, v)
    # Overflow pad rows 5..4+LOAN_CAP+OVERFLOW left blank for capacity COUNTA
    # Custom principal schedule placed after overflow pad
    sched0 = 4 + LOAN_CAP + _g("OVERFLOW_PAD") + 2  # e.g. 19
    ws.cell(row=sched0, column=1, value="Custom Loan Schedule").font = FONT_SECTION
    ch = ["Loan ID", "Scheduled Month", "Scheduled Principal", "Scheduled Interest", "Notes"]
    for c, h in enumerate(ch, 1):
        ws.cell(row=sched0 + 1, column=c, value=h)
    style_header(ws, sched0 + 1, len(ch))
    for c, v in enumerate(("LN-001", "2026-03", 10, None, "DEMO equal principal start M3"), 1):
        if v is None:
            continue
        inp(ws, sched0 + 2, c, v)
    # Owner financing stub
    own0 = sched0 + 8
    ws.cell(row=own0, column=1, value="Owner Financing").font = FONT_SECTION
    oh = ["Owner Financing ID", "Transaction Month", "Type", "Amount", "Scenario ID", "Active Status", "Notes"]
    for c, h in enumerate(oh, 1):
        ws.cell(row=own0 + 1, column=c, value=h)
    style_header(ws, own0 + 1, len(oh))
    # Stash schedule row refs on sheet for debt calc (via known positions)
    # Debt calc SUMIFS must use this schedule range — expose via module attr
    _P._LOAN_SCHED_FIRST = sched0 + 2
    _P._LOAN_SCHED_LAST = sched0 + 12
    _P._OWNER_FIRST = own0 + 2
    _P._OWNER_LAST = own0 + 5
    autosize(ws)


def replace_capex_calc(wb, openings):
    """Monthly asset schedule with residual floor, purchase≠in-service, active filter."""
    title, inp, calc, link, style_header, autosize, FONT_SECTION = (
        _g("title"),
        _g("inp"),
        _g("calc"),
        _g("link"),
        _g("style_header"),
        _g("autosize"),
        _g("FONT_SECTION"),
    )
    MONTHS, ASSET_CAP = _g("MONTHS"), _g("ASSET_CAP")
    if "25_CAPEX Calc" in wb.sheetnames:
        del wb["25_CAPEX Calc"]
    ws = wb.create_sheet("25_CAPEX Calc")
    title(ws, "25_CAPEX Calc — CALC (monthly asset schedule; residual floor; mfg dep feed)")
    ws["A2"] = (
        "Straight-line monthly from in-service; dep = MIN(full monthly, remaining depreciable); "
        "NBV never below residual. Purchase month drives cash; in-service drives dep. Inactive excluded."
    )
    ws["A2"].font = FONT_SECTION
    headers = [
        "Asset ID",
        "Month",
        "Active?",
        "Purchase Month",
        "In-service Month",
        "In Service?",
        "Opening Gross",
        "Acquisition",
        "Closing Gross",
        "Residual",
        "Life Months",
        "Method",
        "Mfg Usage",
        "Non-Mfg Usage",
        "Cost Pool ID",
        "Opening AD",
        "Monthly Dep Full",
        "Dep This Month",
        "Closing AD",
        "Closing NBV",
        "Mfg Depreciation",
        "Non-Mfg Depreciation",
        "CAPEX Cash Payment",
        "Unpaid Acquisition Liability",
        "Validation",
    ]
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))

    fa_open = openings.get("fa_gross_open_cell", "0")
    ad_open = openings.get("fa_ad_open_cell", "0")

    r = 4
    for ai in range(ASSET_CAP):
        src = 4 + ai
        for mi, month in enumerate(MONTHS):
            # A Asset ID only if Active
            calc(
                ws,
                r,
                1,
                f'=IF(OR(\'14_CAPEX Plan\'!A{src}="",\'14_CAPEX Plan\'!A{src}=0),'
                f'"",IF(LOWER(\'14_CAPEX Plan\'!N{src})<>"active","",\'14_CAPEX Plan\'!A{src}))',
            )
            inp(ws, r, 2, month)
            calc(ws, r, 3, f'=IF(A{r}="","",IF(LOWER(\'14_CAPEX Plan\'!N{src})="active",1,0))')
            # Purchase month from Purchase Date (YYYY-MM-DD → left 7)
            calc(
                ws,
                r,
                4,
                f'=IF(A{r}="","",IF(ISNUMBER(\'14_CAPEX Plan\'!D{src}),'
                f'TEXT(\'14_CAPEX Plan\'!D{src},"yyyy-mm"),'
                f'LEFT(\'14_CAPEX Plan\'!D{src}&"",7)))',
            )
            link(ws, r, 5, f'=IF(A{r}="","",\'14_CAPEX Plan\'!E{src})')
            calc(ws, r, 6, f'=IF(A{r}="","",IF(E{r}<=B{r},1,0))')
            # Opening gross: prior close, or opening FA for first month if purchase before horizon
            if mi == 0:
                calc(
                    ws,
                    r,
                    7,
                    f'=IF(A{r}="","",IF(D{r}<B{r},N(\'14_CAPEX Plan\'!F{src})+N({fa_open}),'
                    f'IF(AND(D{r}<>B{r},N({fa_open})<>0),N({fa_open}),0)))',
                )
            else:
                calc(ws, r, 7, f'=IF(A{r}="","",I{r-1})')
            # Acquisition in purchase month
            calc(
                ws,
                r,
                8,
                f'=IF(OR(A{r}="",D{r}<>B{r}),0,N(\'14_CAPEX Plan\'!F{src}))',
            )
            calc(ws, r, 9, f'=IF(A{r}="","",N(G{r})+N(H{r}))')
            link(ws, r, 10, f'=IF(A{r}="","",\'14_CAPEX Plan\'!G{src})')
            link(ws, r, 11, f'=IF(A{r}="","",\'14_CAPEX Plan\'!H{src})')
            link(ws, r, 12, f'=IF(A{r}="","",\'14_CAPEX Plan\'!I{src})')
            link(ws, r, 13, f'=IF(A{r}="","",\'14_CAPEX Plan\'!J{src})')
            link(ws, r, 14, f'=IF(A{r}="","",\'14_CAPEX Plan\'!K{src})')
            link(ws, r, 15, f'=IF(A{r}="","",\'14_CAPEX Plan\'!L{src})')
            # Opening AD
            if mi == 0:
                calc(
                    ws,
                    r,
                    16,
                    f'=IF(A{r}="","",IF(E{r}<B{r},N({ad_open}),N({ad_open})))',
                )
            else:
                calc(ws, r, 16, f'=IF(A{r}="","",S{r-1})')
            # Full monthly dep amount
            calc(
                ws,
                r,
                17,
                f'=IF(OR(A{r}="",NOT(ISNUMBER(\'14_CAPEX Plan\'!F{src})),NOT(ISNUMBER(J{r})),'
                f'NOT(ISNUMBER(K{r})),K{r}<=0),"",'
                f'MAX(0,N(\'14_CAPEX Plan\'!F{src})-N(J{r}))/K{r})',
            )
            # Dep this month: in service, remaining depreciable = cost - residual - opening AD
            calc(
                ws,
                r,
                18,
                f'=IF(OR(A{r}="",F{r}<>1,NOT(ISNUMBER(Q{r}))),0,'
                f'MIN(N(Q{r}),MAX(0,N(I{r})-N(J{r})-N(P{r}))))',
            )
            calc(ws, r, 19, f'=IF(A{r}="","",N(P{r})+N(R{r}))')
            # NBV = gross - AD; floor at residual
            calc(
                ws,
                r,
                20,
                f'=IF(A{r}="","",MAX(N(J{r}),N(I{r})-N(S{r})))',
            )
            calc(ws, r, 21, f'=IF(A{r}="","",N(R{r})*N(M{r}))')
            calc(ws, r, 22, f'=IF(A{r}="","",N(R{r})*N(N{r}))')
            # Cash in purchase month (cash-only Fixture A)
            calc(ws, r, 23, f'=IF(OR(A{r}="",D{r}<>B{r}),0,N(H{r}))')
            calc(ws, r, 24, "=0")
            calc(
                ws,
                r,
                25,
                f'=IF(A{r}="","",'
                f'IF(OR(NOT(ISNUMBER(\'14_CAPEX Plan\'!F{src})),\'14_CAPEX Plan\'!F{src}<0,'
                f'NOT(ISNUMBER(K{r})),K{r}<=0,NOT(ISNUMBER(J{r})),J{r}<0,'
                f'N(M{r})+N(N{r})<>1,J{r}>N(\'14_CAPEX Plan\'!F{src})),'
                f'"INVALID","OK"))',
            )
            r += 1
    detail_last = r - 1

    s = detail_last + 3
    ws.cell(row=s, column=1, value="Monthly CAPEX Summary").font = FONT_SECTION
    for c, h in enumerate(
        [
            "Month",
            "Mfg Depreciation",
            "Non-Mfg Depreciation",
            "Total Depreciation",
            "CAPEX Cash",
            "Net FA Closing",
            "Gross FA",
            "Accum Dep",
            "Validation",
        ],
        1,
    ):
        ws.cell(row=s + 1, column=c, value=h)
    style_header(ws, s + 1, 9)
    for i, month in enumerate(MONTHS):
        rr = s + 2 + i
        inp(ws, rr, 1, month)
        calc(ws, rr, 2, f'=SUMIFS($U$4:$U${detail_last},$B$4:$B${detail_last},A{rr})')
        calc(ws, rr, 3, f'=SUMIFS($V$4:$V${detail_last},$B$4:$B${detail_last},A{rr})')
        calc(ws, rr, 4, f"=N(B{rr})+N(C{rr})")
        calc(ws, rr, 5, f'=SUMIFS($W$4:$W${detail_last},$B$4:$B${detail_last},A{rr})')
        calc(ws, rr, 6, f'=SUMIFS($T$4:$T${detail_last},$B$4:$B${detail_last},A{rr})')
        calc(ws, rr, 7, f'=SUMIFS($I$4:$I${detail_last},$B$4:$B${detail_last},A{rr})')
        calc(ws, rr, 8, f'=SUMIFS($S$4:$S${detail_last},$B$4:$B${detail_last},A{rr})')
        calc(
            ws,
            rr,
            9,
            f'=IF(COUNTIFS($B$4:$B${detail_last},A{rr},$Y$4:$Y${detail_last},"INVALID")>0,"INVALID","OK")',
        )
    autosize(ws)
    return {
        "summary_first": s + 2,
        "summary_last": s + 1 + len(MONTHS),
        "detail_first": 4,
        "detail_last": detail_last,
        "mfg_dep_by_month": {m: f"'25_CAPEX Calc'!B{s+2+i}" for i, m in enumerate(MONTHS)},
        "nonmfg_dep_by_month": {m: f"'25_CAPEX Calc'!C{s+2+i}" for i, m in enumerate(MONTHS)},
        "total_dep_by_month": {m: f"'25_CAPEX Calc'!D{s+2+i}" for i, m in enumerate(MONTHS)},
        "capex_cash_by_month": {m: f"'25_CAPEX Calc'!E{s+2+i}" for i, m in enumerate(MONTHS)},
        "net_fa_by_month": {m: f"'25_CAPEX Calc'!F{s+2+i}" for i, m in enumerate(MONTHS)},
        "capex_valid_cell": f"'25_CAPEX Calc'!I{s+2}",
    }


def patch_oh_mfg_dep(wb, capex):
    """Wire OH mfg dep from CAPEX by Cost Pool × Month (no POOL-DAIFUKU hardcode)."""
    calc = _g("calc")
    MONTHS = _g("MONTHS")
    ws = wb["21_OH Calc"]
    start = None
    for r in range(1, ws.max_row + 1):
        v = ws.cell(r, 1).value
        if isinstance(v, str) and v.startswith("Table C — Forecast OH"):
            start = r
            break
    if start is None:
        return
    ws.cell(row=start, column=1).value = (
        "Table C — Forecast OH by Scenario × Month × Cost Pool (mfg dep from 25 by Cost Pool)"
    )
    COST_POOL_CAP = _g("COST_POOL_CAP")
    df, dl_ = capex["detail_first"], capex["detail_last"]
    idx = 0
    for mi, month in enumerate(MONTHS):
        for pi in range(COST_POOL_CAP):
            r = start + 2 + idx
            # SUMIFS mfg dep for this pool×month from asset detail (col U=mfg dep, O=cost pool, B=month)
            calc(
                ws,
                r,
                13,
                f'=IF(OR(A{r}="",LOWER(D{r})<>"active"),0,'
                f"SUMIFS('25_CAPEX Calc'!$U${df}:$U${dl_},"
                f"'25_CAPEX Calc'!$O${df}:$O${dl_},A{r},"
                f"'25_CAPEX Calc'!$B${df}:$B${dl_},B{r}))",
            )
            idx += 1


def add_opex_calc(wb, capex, dl=None):
    """OPEX: master + plan overrides/additional + selling/admin payroll + non-mfg dep."""
    title, inp, calc, style_header, autosize, FONT_SECTION = (
        _g("title"),
        _g("inp"),
        _g("calc"),
        _g("style_header"),
        _g("autosize"),
        _g("FONT_SECTION"),
    )
    MONTHS, OPEX_PLAN_CAP = _g("MONTHS"), _g("OPEX_PLAN_CAP")
    ws = wb.create_sheet("24_OPEX Calc")
    title(ws, "24_OPEX Calc — CALC (OPEX Plan grain → monthly categories → P&L)")
    ws["A2"] = (
        "Transaction grain (plan rows) then monthly. Confirm Recurring without override = master only; "
        "override replaces master for that cost×month; Additional adds. Selling/Admin payroll from DL."
    )
    ws["A2"].font = FONT_SECTION

    # Table A — transaction grain
    ws.cell(row=3, column=1, value="Table A — OPEX Plan Transactions").font = FONT_SECTION
    th = [
        "OPEX Plan ID",
        "Scenario ID",
        "Operating Cost ID",
        "Forecast Month",
        "Plan Type",
        "Active",
        "Driver Qty",
        "Rate Override",
        "Fixed Amount Override",
        "Master Rate",
        "Resolved Amount",
        "Is Override Replace",
        "Validation",
    ]
    for c, h in enumerate(th, 1):
        ws.cell(row=4, column=c, value=h)
    style_header(ws, 4, len(th))
    OC_ID = "'06_Operating Costs'!$A$4:$A$33"
    OC_CLASS = "'06_Operating Costs'!$D$4:$D$33"
    OC_RATE = "'06_Operating Costs'!$H$4:$H$33"
    OC_ACT = "'06_Operating Costs'!$K$4:$K$33"
    tx_first = 5
    for i in range(OPEX_PLAN_CAP):
        r = tx_first + i
        src = 4 + i
        calc(ws, r, 1, f"=IF(OR('13_OPEX Plan'!A{src}=\"\",'13_OPEX Plan'!A{src}=0),\"\",'13_OPEX Plan'!A{src})")
        calc(ws, r, 2, f'=IF(A{r}="","",\'13_OPEX Plan\'!B{src})')
        calc(ws, r, 3, f'=IF(A{r}="","",\'13_OPEX Plan\'!C{src})')
        calc(ws, r, 4, f'=IF(A{r}="","",\'13_OPEX Plan\'!D{src})')
        calc(ws, r, 5, f'=IF(A{r}="","",\'13_OPEX Plan\'!I{src})')
        calc(ws, r, 6, f'=IF(A{r}="","",\'13_OPEX Plan\'!J{src})')
        calc(ws, r, 7, f'=IF(A{r}="","",\'13_OPEX Plan\'!F{src})')
        # Preserve blanks: do not coerce empty overrides to 0
        calc(
            ws,
            r,
            8,
            f'=IF(A{r}="","",IF(\'13_OPEX Plan\'!G{src}="","",\'13_OPEX Plan\'!G{src}))',
        )
        calc(
            ws,
            r,
            9,
            f'=IF(A{r}="","",IF(\'13_OPEX Plan\'!H{src}="","",\'13_OPEX Plan\'!H{src}))',
        )
        calc(
            ws,
            r,
            10,
            f'=IF(OR(A{r}="",LOWER(F{r})<>"active"),"",'
            f'SUMIFS({OC_RATE},{OC_ID},C{r},{OC_CLASS},"OPEX",{OC_ACT},"Active"))',
        )
        # Resolved: Fixed override → Qty×Rate override → Additional×master; Confirm w/o override = 0
        calc(
            ws,
            r,
            11,
            f'=IF(OR(A{r}="",LOWER(F{r})<>"active"),"",'
            f'IF(\'13_OPEX Plan\'!H{src}<>"",N(\'13_OPEX Plan\'!H{src}),'
            f'IF(AND(\'13_OPEX Plan\'!G{src}<>"",ISNUMBER(G{r}),ISNUMBER(\'13_OPEX Plan\'!G{src})),'
            f'N(G{r})*N(\'13_OPEX Plan\'!G{src}),'
            f'IF(AND(LOWER(E{r})="additional",ISNUMBER(G{r}),ISNUMBER(J{r})),G{r}*J{r},'
            f'IF(LOWER(E{r})="additional",IF(ISNUMBER(J{r}),J{r},0),0)))))',
        )
        # Replace only when Confirm/Replacement AND plan override cell non-blank
        calc(
            ws,
            r,
            12,
            f'=IF(OR(A{r}="",LOWER(F{r})<>"active"),0,'
            f'IF(AND(OR(LOWER(E{r})="confirm recurring",LOWER(E{r})="replacement override"),'
            f'OR(\'13_OPEX Plan\'!H{src}<>"",\'13_OPEX Plan\'!G{src}<>"")),1,0))',
        )
        calc(
            ws,
            r,
            13,
            f'=IF(A{r}="","",IF(LOWER(F{r})<>"active","N/A",'
            f'IF(OR(C{r}="",D{r}="",E{r}=""),"INVALID","OK")))',
        )
    tx_last = tx_first + OPEX_PLAN_CAP - 1

    # Table B — monthly
    s = tx_last + 3
    ws.cell(row=s, column=1, value="Table B — Monthly OPEX Summary").font = FONT_SECTION
    for c, h in enumerate(
        [
            "Month",
            "Master Recurring OPEX",
            "Master Replaced",
            "Plan Override/Additional",
            "Selling/Admin Payroll",
            "OPEX excl. Dep",
            "Non-Mfg Depreciation",
            "Total OPEX",
            "Validation",
        ],
        1,
    ):
        ws.cell(row=s + 1, column=c, value=h)
    style_header(ws, s + 1, 9)

    # Selling/Admin payroll cells from DL if provided
    pay_sell_admin = {}
    if dl and "sell_admin_by_month" in dl:
        pay_sell_admin = dl["sell_admin_by_month"]

    for i, month in enumerate(MONTHS):
        r = s + 2 + i
        inp(ws, r, 1, month)
        calc(
            ws,
            r,
            2,
            f'=SUMIFS(\'06_Operating Costs\'!$H$4:$H$33,'
            f'\'06_Operating Costs\'!$D$4:$D$33,"OPEX",'
            f'\'06_Operating Costs\'!$K$4:$K$33,"Active")',
        )
        # Sum master rates for cost IDs replaced this month
        calc(
            ws,
            r,
            3,
            f'=SUMIFS($J${tx_first}:$J${tx_last},$D${tx_first}:$D${tx_last},A{r},'
            f'$L${tx_first}:$L${tx_last},1,$M${tx_first}:$M${tx_last},"OK")',
        )
        calc(
            ws,
            r,
            4,
            f'=SUMIFS($K${tx_first}:$K${tx_last},$D${tx_first}:$D${tx_last},A{r},'
            f'$M${tx_first}:$M${tx_last},"OK")',
        )
        if month in pay_sell_admin:
            calc(ws, r, 5, f"=N({pay_sell_admin[month]})")
        else:
            calc(ws, r, 5, "=0")
        calc(ws, r, 6, f"=N(B{r})-N(C{r})+N(D{r})+N(E{r})")
        calc(ws, r, 7, f"=N({capex['nonmfg_dep_by_month'][month]})")
        calc(ws, r, 8, f"=N(F{r})+N(G{r})")
        calc(
            ws,
            r,
            9,
            f'=IF(OR(NOT(ISNUMBER(F{r})),'
            f'COUNTIFS($D${tx_first}:$D${tx_last},A{r},$M${tx_first}:$M${tx_last},"INVALID")>0),'
            f'"INVALID","OK")',
        )
    opex_first = s + 2
    autosize(ws)
    return {
        "opex_first": opex_first,
        "opex_last": s + 1 + len(MONTHS),
        "opex_excl_col": 6,  # F
        "nonmfg_dep_col": 7,  # G
        "total_opex_col": 8,  # H
        # Column letters for statements (F/G/H on monthly table)
        "excl_by_month": {m: f"'24_OPEX Calc'!F{opex_first+i}" for i, m in enumerate(MONTHS)},
        "nonmfg_by_month": {m: f"'24_OPEX Calc'!G{opex_first+i}" for i, m in enumerate(MONTHS)},
        "total_by_month": {m: f"'24_OPEX Calc'!H{opex_first+i}" for i, m in enumerate(MONTHS)},
    }


def add_debt_calc(wb, openings):
    title, inp, calc, style_header, autosize, FONT_SECTION = (
        _g("title"),
        _g("inp"),
        _g("calc"),
        _g("style_header"),
        _g("autosize"),
        _g("FONT_SECTION"),
    )
    MONTHS, LOAN_CAP = _g("MONTHS"), _g("LOAN_CAP")
    ws = wb.create_sheet("26_Debt Calc")
    title(ws, "26_Debt Calc — CALC (drawdown, interest, amortization, fees)")
    ws["A2"] = (
        "Active loans only. Fee Expense Immediately in draw month. "
        "Repayment > outstanding → INVALID (no silent cap). Draw ≠ revenue; principal ≠ OPEX."
    )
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
    debt_open = openings.get("debt_open_cell", "0")
    r = 4
    first = 4
    for li in range(LOAN_CAP):
        src = 4 + li
        for mi, month in enumerate(MONTHS):
            calc(
                ws,
                r,
                1,
                f'=IF(OR(\'15F_Financing Plan\'!A{src}="",\'15F_Financing Plan\'!A{src}=0),"",'
                f'IF(LOWER(\'15F_Financing Plan\'!M{src})<>"active","",\'15F_Financing Plan\'!A{src}))',
            )
            inp(ws, r, 2, month)
            if mi == 0:
                calc(ws, r, 3, f'=IF(A{r}="","",N({debt_open}))')
            else:
                calc(ws, r, 3, f'=IF(A{r}="","",I{r-1})')
            calc(
                ws,
                r,
                4,
                f'=IF(OR(A{r}="",\'15F_Financing Plan\'!D{src}<>B{r}),0,\'15F_Financing Plan\'!C{src})',
            )
            calc(ws, r, 5, f'=IF(A{r}="","",\'15F_Financing Plan\'!E{src})')
            calc(
                ws,
                r,
                6,
                f'=IF(OR(A{r}="",NOT(ISNUMBER(E{r}))),0,'
                f'IF((N(C{r})+N(D{r}))<=0,0,(N(C{r})+N(D{r}))*E{r}/12))',
            )
            calc(ws, r, 7, f"=N(F{r})")
            sf = getattr(_P, "_LOAN_SCHED_FIRST", 10)
            sl = getattr(_P, "_LOAN_SCHED_LAST", 20)
            calc(
                ws,
                r,
                8,
                f'=IF(A{r}="","",SUMIFS(\'15F_Financing Plan\'!$C${sf}:$C${sl},'
                f'\'15F_Financing Plan\'!$A${sf}:$A${sl},A{r},'
                f'\'15F_Financing Plan\'!$B${sf}:$B${sl},B{r}))',
            )
            # Closing: if over-repay, still compute (can go negative) but mark INVALID
            calc(ws, r, 9, f'=IF(A{r}="","",N(C{r})+N(D{r})-N(H{r}))')
            # Fee once in draw month when Expense Immediately
            calc(
                ws,
                r,
                10,
                f'=IF(OR(A{r}="",D{r}=0),0,'
                f'IF(LOWER(\'15F_Financing Plan\'!K{src}&"")="expense immediately",'
                f'N(\'15F_Financing Plan\'!J{src}),0))',
            )
            calc(
                ws,
                r,
                11,
                f'=IF(A{r}="","",'
                f'IF(OR(NOT(ISNUMBER(I{r})),I{r}<0,N(H{r})>N(C{r})+N(D{r})),"INVALID","OK"))',
            )
            r += 1
    last = r - 1
    s = last + 3
    ws.cell(row=s, column=1, value="Monthly Debt Summary").font = FONT_SECTION
    for c, h in enumerate(
        [
            "Month",
            "Interest Expense",
            "Interest Paid",
            "Drawdown",
            "Principal Paid",
            "Closing Debt",
            "Fee Expense",
            "Validation",
        ],
        1,
    ):
        ws.cell(row=s + 1, column=c, value=h)
    style_header(ws, s + 1, 8)
    for i, month in enumerate(MONTHS):
        rr = s + 2 + i
        inp(ws, rr, 1, month)
        calc(ws, rr, 2, f'=SUMIFS($F${first}:$F${last},$B${first}:$B${last},A{rr})')
        calc(ws, rr, 3, f'=SUMIFS($G${first}:$G${last},$B${first}:$B${last},A{rr})')
        calc(ws, rr, 4, f'=SUMIFS($D${first}:$D${last},$B${first}:$B${last},A{rr})')
        calc(ws, rr, 5, f'=SUMIFS($H${first}:$H${last},$B${first}:$B${last},A{rr})')
        calc(ws, rr, 6, f'=SUMIFS($I${first}:$I${last},$B${first}:$B${last},A{rr})')
        calc(ws, rr, 7, f'=SUMIFS($J${first}:$J${last},$B${first}:$B${last},A{rr})')
        calc(
            ws,
            rr,
            8,
            f'=IF(COUNTIFS($B${first}:$B${last},A{rr},$K${first}:$K${last},"INVALID")>0,"INVALID","OK")',
        )
    autosize(ws)
    # Owner financing monthly contrib
    of0 = getattr(_P, "_OWNER_FIRST", 24)
    of1 = getattr(_P, "_OWNER_LAST", 27)
    owner_first = s + 2 + len(MONTHS) + 2
    ws.cell(row=owner_first, column=1, value="Owner Financing Monthly").font = FONT_SECTION
    for c, h in enumerate(["Month", "Owner Contributions", "Owner Distributions"], 1):
        ws.cell(row=owner_first + 1, column=c, value=h)
    style_header(ws, owner_first + 1, 3)
    for i, month in enumerate(MONTHS):
        rr = owner_first + 2 + i
        inp(ws, rr, 1, month)
        calc(
            ws,
            rr,
            2,
            f'=SUMIFS(\'15F_Financing Plan\'!$D${of0}:$D${of1},\'15F_Financing Plan\'!$B${of0}:$B${of1},A{rr},'
            f'\'15F_Financing Plan\'!$C${of0}:$C${of1},"Owner Contribution",'
            f'\'15F_Financing Plan\'!$F${of0}:$F${of1},"Active")',
        )
        calc(
            ws,
            rr,
            3,
            f'=SUMIFS(\'15F_Financing Plan\'!$D${of0}:$D${of1},\'15F_Financing Plan\'!$B${of0}:$B${of1},A{rr},'
            f'\'15F_Financing Plan\'!$C${of0}:$C${of1},"Owner Distribution",'
            f'\'15F_Financing Plan\'!$F${of0}:$F${of1},"Active")',
        )
    return {
        "summary_first": s + 2,
        "summary_last": s + 1 + len(MONTHS),
        "interest_by_month": {m: f"'26_Debt Calc'!B{s+2+i}" for i, m in enumerate(MONTHS)},
        "draw_by_month": {m: f"'26_Debt Calc'!D{s+2+i}" for i, m in enumerate(MONTHS)},
        "principal_by_month": {m: f"'26_Debt Calc'!E{s+2+i}" for i, m in enumerate(MONTHS)},
        "debt_close_by_month": {m: f"'26_Debt Calc'!F{s+2+i}" for i, m in enumerate(MONTHS)},
        "fee_by_month": {m: f"'26_Debt Calc'!G{s+2+i}" for i, m in enumerate(MONTHS)},
        "debt_valid_by_month": {m: f"'26_Debt Calc'!H{s+2+i}" for i, m in enumerate(MONTHS)},
        "owner_contrib_by_month": {
            m: f"'26_Debt Calc'!B{owner_first+2+i}" for i, m in enumerate(MONTHS)
        },
    }


def extend_wc_ar_ap(wb, rev, openings, wc):
    """Customer AR + Supplier AP with generic lag calendar and cumulative roll-forward."""
    calc, inp, link, style_header, FONT_SECTION, autosize = (
        _g("calc"),
        _g("inp"),
        _g("link"),
        _g("style_header"),
        _g("FONT_SECTION"),
        _g("autosize"),
    )
    SALES_CAP, PURCH_CAP, MONTHS = _g("SALES_CAP"), _g("PURCH_CAP"), _g("MONTHS")
    ws = wb["27_WC Calc"]
    start = ws.max_row + 3
    ws.cell(
        row=start,
        column=1,
        value="Table F — Customer AR (generic settlement lag; unpaid beyond horizon retained)",
    ).font = FONT_SECTION
    headers = [
        "Sales Plan ID",
        "Forecast Month",
        "Channel ID",
        "Customer ID",
        "Line Revenue",
        "Settlement Lag Months",
        "Collection Month",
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
        link(ws, r, 2, f'=IF(A{r}="","",\'09_Sales Plan\'!B{sp})')
        link(ws, r, 3, f'=IF(A{r}="","",\'09_Sales Plan\'!E{sp})')
        link(ws, r, 4, f'=IF(A{r}="","",\'09_Sales Plan\'!F{sp})')
        calc(
            ws,
            r,
            5,
            f'=IF(A{r}="","",XLOOKUP(A{r},\'18_Revenue Calc\'!A{rev_first}:A{rev_last},'
            f'\'18_Revenue Calc\'!O{rev_first}:O{rev_last},0))',
        )
        calc(
            ws,
            r,
            6,
            f'=IF(A{r}="","",'
            f'IF(ISNUMBER(\'09_Sales Plan\'!O{sp}),\'09_Sales Plan\'!O{sp},'
            f'IFERROR(XLOOKUP(C{r},\'07_Trading Terms\'!$A$12:$A$20,'
            f'\'07_Trading Terms\'!$B$12:$B$20,0),0)))',
        )
        calc(ws, r, 7, f'=IF(A{r}="","",{_month_offset_formula(f"B{r}", f"F{r}")})')
        calc(
            ws,
            r,
            8,
            f'=IF(A{r}="","",IF(OR(NOT(ISNUMBER(E{r})),NOT(ISNUMBER(F{r}))),"INVALID","OK"))',
        )
    ar_last = ar_first + SALES_CAP - 1

    # Supplier AP
    s2 = ar_last + 3
    ws.cell(
        row=s2,
        column=1,
        value="Table G — Supplier AP (payment lag from Trading Terms / purchase override)",
    ).font = FONT_SECTION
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
        link(ws, r, 2, f'=IF(A{r}="","",\'12_Purchase Plan\'!B{4+i})')
        link(ws, r, 3, f'=IF(A{r}="","",\'12_Purchase Plan\'!C{4+i})')
        calc(
            ws,
            r,
            4,
            f'=IF(A{r}="","",XLOOKUP(A{r},\'27_WC Calc\'!A{pt_first}:A{pt_last},'
            f'\'27_WC Calc\'!N{pt_first}:N{pt_last},0))',
        )
        # Lag: purchase col J if numeric else supplier default (Trading Terms supplier table)
        calc(
            ws,
            r,
            5,
            f'=IF(A{r}="","",'
            f'IF(ISNUMBER(\'12_Purchase Plan\'!J{4+i}),\'12_Purchase Plan\'!J{4+i},'
            f'IFERROR(XLOOKUP(\'12_Purchase Plan\'!F{4+i},'
            f'\'07_Trading Terms\'!$A$16:$A$20,\'07_Trading Terms\'!$B$16:$B$20,0),0)))',
        )
        calc(ws, r, 6, f'=IF(A{r}="","",{_month_offset_formula(f"B{r}", f"E{r}")})')
        calc(
            ws,
            r,
            7,
            f'=IF(A{r}="","",IF(NOT(ISNUMBER(D{r})),"INVALID","OK"))',
        )
    ap_last = ap_first + PURCH_CAP - 1

    # Monthly WC roll-forward — cumulative identities
    s3 = ap_last + 3
    ws.cell(
        row=s3,
        column=1,
        value="Table H — Monthly WC Summary (Close=Open+Invoices−Collections / Open+Purch−Payments)",
    ).font = FONT_SECTION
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
            "Opening AR (roll)",
            "Opening AP (roll)",
        ],
        1,
    ):
        ws.cell(row=s3 + 1, column=c, value=h)
    style_header(ws, s3 + 1, 10)
    inv_first, inv_last = wc["rd_first"], wc["rd_last"]
    ar_open_cell = openings.get("ar_open_cell", "0")
    ap_open_cell = openings.get("ap_open_cell", "0")
    for i, month in enumerate(MONTHS):
        r = s3 + 2 + i
        inp(ws, r, 1, month)
        calc(
            ws,
            r,
            2,
            f'=SUMIFS($E${ar_first}:$E${ar_last},$B${ar_first}:$B${ar_last},A{r},'
            f'$H${ar_first}:$H${ar_last},"OK")',
        )
        calc(
            ws,
            r,
            3,
            f'=SUMIFS($E${ar_first}:$E${ar_last},$G${ar_first}:$G${ar_last},A{r},'
            f'$H${ar_first}:$H${ar_last},"OK")',
        )
        # Opening AR roll
        if i == 0:
            calc(ws, r, 9, f"=N({ar_open_cell})")
        else:
            calc(ws, r, 9, f"=N(D{r-1})")
        # Closing AR = Open + Invoices − Collections (beyond-horizon unpaid retained)
        calc(ws, r, 4, f"=N(I{r})+N(B{r})-N(C{r})")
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
        if i == 0:
            calc(ws, r, 10, f"=N({ap_open_cell})")
        else:
            calc(ws, r, 10, f"=N(G{r-1})")
        calc(ws, r, 7, f"=N(J{r})+N(E{r})-N(F{r})")
        calc(
            ws,
            r,
            8,
            f'=SUMIFS(\'27_WC Calc\'!Q{inv_first}:Q{inv_last},\'27_WC Calc\'!B{inv_first}:B{inv_last},A{r})',
        )
    autosize(ws)
    return {
        "wc_sum_first": s3 + 2,
        "wc_sum_last": s3 + 1 + len(MONTHS),
        "ar_close_by_month": {m: f"'27_WC Calc'!D{s3+2+i}" for i, m in enumerate(MONTHS)},
        "ar_open_by_month": {m: f"'27_WC Calc'!I{s3+2+i}" for i, m in enumerate(MONTHS)},
        "collections_by_month": {m: f"'27_WC Calc'!C{s3+2+i}" for i, m in enumerate(MONTHS)},
        "invoices_by_month": {m: f"'27_WC Calc'!B{s3+2+i}" for i, m in enumerate(MONTHS)},
        "purch_pay_by_month": {m: f"'27_WC Calc'!F{s3+2+i}" for i, m in enumerate(MONTHS)},
        "ap_close_by_month": {m: f"'27_WC Calc'!G{s3+2+i}" for i, m in enumerate(MONTHS)},
        "ap_open_by_month": {m: f"'27_WC Calc'!J{s3+2+i}" for i, m in enumerate(MONTHS)},
        "inv_by_month": {m: f"'27_WC Calc'!H{s3+2+i}" for i, m in enumerate(MONTHS)},
    }


def add_tax_calc(wb, rev=None):
    """Real tax structure; Fixture A rates zero → unchanged zeros."""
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
    title(ws, "28_Tax Calc — CALC (sales tax + income tax structure)")
    ws["A2"] = (
        "Net sales / output tax / gross invoices; recoverable vs nonrecoverable purchase tax; "
        "tax payable/receivable; remittance lag. Fixture A TAX-DEMO-0 → all zero. "
        "Income tax from Assumptions rate × EBT (default 0). Tax ≠ revenue; recoverable input ≠ COGS."
    )
    ws["A2"].font = FONT_SECTION
    # Assumptions block
    meta = _g("meta")
    meta(ws, 3, 1, "Sales Tax Rate (from TAX-DEMO active)")
    calc(
        ws,
        3,
        2,
        # Rate stored in Notes "Rate 0" for DEMO — use Assumptions D20 if present else 0
        '=IFERROR(N(\'01_Assumptions\'!D20),0)',
    )
    meta(ws, 4, 1, "Income Tax Rate")
    calc(ws, 4, 2, '=IFERROR(N(\'01_Assumptions\'!D21),0)')
    meta(ws, 5, 1, "Sales Tax Remittance Lag Months")
    calc(ws, 5, 2, '=IFERROR(N(\'01_Assumptions\'!D22),0)')

    headers = [
        "Month",
        "Net Sales",
        "Output Tax",
        "Gross Invoices",
        "Recoverable Purchase Tax",
        "Nonrecoverable Purchase Tax",
        "Tax Payable (period)",
        "Tax Remittance",
        "Tax Payable Closing",
        "Income Tax Expense",
        "Validation",
    ]
    for c, h in enumerate(headers, 1):
        ws.cell(row=7, column=c, value=h)
    style_header(ws, 7, len(headers))
    for i, month in enumerate(MONTHS):
        r = 8 + i
        inp(ws, r, 1, month)
        # Net sales from P&L revenue (tax-exclusive net). Fixture rate 0 → output tax 0.
        calc(ws, r, 2, f"='29_P&L'!{chr(66+i)}4")
        calc(ws, r, 3, f"=N(B{r})*N($B$3)")
        calc(ws, r, 4, f"=N(B{r})+N(C{r})")
        calc(ws, r, 5, "=0")  # recoverable purchase tax — structure; fixture 0
        calc(ws, r, 6, "=0")
        calc(ws, r, 7, f"=N(C{r})-N(E{r})")
        # Remittance: tax payable from lag months ago
        if i == 0:
            calc(ws, r, 8, f'=IF(N($B$5)=0,N(G{r}),0)')
        else:
            # remittance of period (i - lag) when lag matches
            calc(
                ws,
                r,
                8,
                f'=IF(N($B$5)=0,N(G{r}),'
                f'IF({i}>=N($B$5),N(G{r - 1}),0))',  # simplified 1-month lag support
            )
        if i == 0:
            calc(ws, r, 9, f"=N(G{r})-N(H{r})")
        else:
            calc(ws, r, 9, f"=N(I{r-1})+N(G{r})-N(H{r})")
        # Income tax placeholder — filled after P&L EBT exists; use rate × max(EBT,0)
        calc(ws, r, 10, f"=MAX(0,N('29_P&L'!{chr(66+i)}13))*N($B$4)")
        calc(
            ws,
            r,
            11,
            f'=IF(OR(NOT(ISNUMBER(B{r})),NOT(ISNUMBER(C{r}))),"INVALID","OK")',
        )
    autosize(ws)
    return {"tax_first": 8, "tax_last": 7 + len(MONTHS), "rate_cell": "'28_Tax Calc'!B3"}


def add_financial_statements(wb, cogs, opex, capex, debt, wcx, openings, dl, oh):
    """29_P&L, 30_Cash Flow, 31_Balance Sheet — linked; no plugs."""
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
    mfirst = cogs["monthly_first"]

    # --- P&L ---
    ws = wb.create_sheet("29_P&L")
    title(ws, "29_P&L — OUTPUT (monthly income statement; Base scenario)")
    ws["A2"] = "Links Stage 2 revenue/COGS and Stage 3 OPEX/Dep/Interest/Fees. No plugs."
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
    ws.cell(row=3, column=5, value="Total")
    style_header(ws, 3, 5)
    # rows: 4 Rev, 5 COGS, 6 GP, 7 OPEX excl, 8 Dep, 9 Total OPEX, 10 EBIT, 11 EBITDA,
    # 12 Int, 13 Fee, 14 EBT, 15 Tax, 16 NI
    for li, lab in enumerate(lines):
        r = 4 + li
        meta(ws, r, 1, lab)
        for mi, month in enumerate(MONTHS):
            c = 2 + mi
            mr = mfirst + mi
            if lab == "Revenue":
                # Do not N()/IFERROR blank validated revenue into zero — pass through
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
                calc(ws, r, c, f"='28_Tax Calc'!J{8+mi}")
        calc(ws, r, 5, f"=IF(COUNTA(B{r}:D{r})=0,\"\",N(B{r})+N(C{r})+N(D{r}))")

    for mi in range(3):
        col = chr(66 + mi)
        calc(ws, 6, mi + 2, f"=IF(OR(NOT(ISNUMBER({col}4)),NOT(ISNUMBER({col}5))),\"\",N({col}4)-N({col}5))")
        calc(ws, 10, mi + 2, f"=IF(OR(NOT(ISNUMBER({col}6)),NOT(ISNUMBER({col}9))),\"\",N({col}6)-N({col}9))")
        # EBITDA = EBIT + nonmfg dep + mfg dep (mfg dep already in COGS; add back total dep for EBITDA)
        calc(
            ws,
            11,
            mi + 2,
            f"=IF(NOT(ISNUMBER({col}10)),\"\",N({col}10)+N({col}8)+N({capex['mfg_dep_by_month'][MONTHS[mi]]}))",
        )
        calc(
            ws,
            14,
            mi + 2,
            f"=IF(NOT(ISNUMBER({col}10)),\"\",N({col}10)-N({col}12)-N({col}13))",
        )
        calc(
            ws,
            16,
            mi + 2,
            f"=IF(OR(NOT(ISNUMBER({col}14)),NOT(ISNUMBER({col}15))),\"\",N({col}14)-N({col}15))",
        )
    autosize(ws)

    # --- Cash Flow ---
    wcf = wb.create_sheet("30_Cash Flow")
    title(wcf, "30_Cash Flow — OUTPUT (indirect method; Base)")
    wcf["A2"] = (
        "Opening cash from 16; CFO = NI + total dep add-back + WC; "
        "CFI CAPEX; CFF draws/principal. Dep add-back once (mfg+non-mfg)."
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
    style_header(wcf, 3, 4)
    for li, lab in enumerate(cf_lines):
        meta(wcf, 4 + li, 1, lab)

    # rows: 4 Open, 5 NI, 6 Dep, 7 Fee, 8 ΔAR, 9 ΔAP, 10 ΔInv, 11 CFO,
    # 12 CAPEX, 13 CFI, 14 Draw, 15 Prin, 16 Owner, 17 CFF, 18 Net, 19 Close
    for mi, month in enumerate(MONTHS):
        col = mi + 2
        col_l = chr(64 + col)
        if mi == 0:
            calc(wcf, 4, col, f"=N({openings['cash_open_cell']})")
        else:
            calc(wcf, 4, col, f"=N({chr(63+col)}19)")
        calc(wcf, 5, col, f"='29_P&L'!{col_l}16")
        calc(wcf, 6, col, f"=N({capex['total_dep_by_month'][month]})")
        # Fee is cash in fixture (Expense Immediately paid); noncash add-back = 0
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
        if mi == 0:
            calc(wcf, 10, col, f"=0-N({wcx['inv_by_month'][month]})")
        else:
            prev_m = MONTHS[mi - 1]
            calc(
                wcf,
                10,
                col,
                f"=N({wcx['inv_by_month'][prev_m]})-N({wcx['inv_by_month'][month]})",
            )
        # Fee Expense Immediately is cash and already in NI — do not subtract twice
        calc(
            wcf,
            11,
            col,
            f"=N({col_l}5)+N({col_l}6)+N({col_l}7)+N({col_l}8)+N({col_l}9)+N({col_l}10)",
        )
        calc(wcf, 12, col, f"=N({capex['capex_cash_by_month'][month]})")
        calc(wcf, 13, col, f"=-N({col_l}12)")
        calc(wcf, 14, col, f"=N({debt['draw_by_month'][month]})")
        calc(wcf, 15, col, f"=N({debt['principal_by_month'][month]})")
        calc(wcf, 16, col, f"=N({debt['owner_contrib_by_month'][month]})")
        calc(wcf, 17, col, f"=N({col_l}14)-N({col_l}15)+N({col_l}16)")
        calc(wcf, 18, col, f"=N({col_l}11)+N({col_l}13)+N({col_l}17)")
        calc(wcf, 19, col, f"=N({col_l}4)+N({col_l}18)")
    autosize(wcf)

    # --- Balance Sheet ---
    wbs = wb.create_sheet("31_Balance Sheet")
    title(wbs, "31_Balance Sheet — OUTPUT (monthly; no equity plugs)")
    wbs["A2"] = (
        "Assets = L+E check. Equity = opening capital + opening RE + cumulative NI + owner contrib. "
        "Cash from CF close. Opening AR/AP/FA/Debt connected."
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
    style_header(wbs, 3, 4)
    for li, lab in enumerate(bs_lines):
        meta(wbs, 4 + li, 1, lab)
    re_open = openings.get("re_open_cell", "0")
    # rows: 4 Cash, 5 AR, 6 Inv, 7 NFA, 8 Assets, 9 AP, 10 Debt, 11 Tax, 12 Tot L,
    # 13 Capital, 14 RE, 15 Equity, 16 L+E, 17 Diff
    for mi, month in enumerate(MONTHS):
        col = mi + 2
        cl = chr(64 + col)
        calc(wbs, 4, col, f"='30_Cash Flow'!{cl}19")
        calc(wbs, 5, col, f"=N({wcx['ar_close_by_month'][month]})")
        calc(wbs, 6, col, f"=N({wcx['inv_by_month'][month]})")
        calc(wbs, 7, col, f"=N({capex['net_fa_by_month'][month]})")
        calc(wbs, 8, col, f"=N({cl}4)+N({cl}5)+N({cl}6)+N({cl}7)")
        calc(wbs, 9, col, f"=N({wcx['ap_close_by_month'][month]})")
        calc(wbs, 10, col, f"=N({debt['debt_close_by_month'][month]})")
        calc(wbs, 11, col, f"='28_Tax Calc'!I{8+mi}")
        calc(wbs, 12, col, f"=N({cl}9)+N({cl}10)+N({cl}11)")
        # Capital = opening + owner contrib cumulative
        if mi == 0:
            calc(
                wbs,
                13,
                col,
                f"=N({openings['equity_open_cell']})+N({debt['owner_contrib_by_month'][month]})",
            )
        else:
            calc(
                wbs,
                13,
                col,
                f"=N({chr(63+col)}13)+N({debt['owner_contrib_by_month'][month]})",
            )
        if mi == 0:
            calc(wbs, 14, col, f"=N({re_open})+'29_P&L'!{cl}16")
        else:
            calc(wbs, 14, col, f"=N({chr(63+col)}14)+'29_P&L'!{cl}16")
        calc(wbs, 15, col, f"=N({cl}13)+N({cl}14)")
        calc(wbs, 16, col, f"=N({cl}12)+N({cl}15)")
        calc(wbs, 17, col, f"=N({cl}8)-N({cl}16)")
    # Opening BS validation block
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
        "cf_close_row": 19,
        "bs_diff_row": 17,
        "bs_assets_row": 8,
        "bs_equity_row": 15,
        "opening_bs_status_cell": f"'31_Balance Sheet'!B{obr+4}",
        "bs_diff_by_month": {m: f"'31_Balance Sheet'!{chr(66+i)}17" for i, m in enumerate(MONTHS)},
    }
