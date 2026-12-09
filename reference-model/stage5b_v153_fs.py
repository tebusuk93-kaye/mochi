"""Stage 4 v1.3 financial schedule builders (imported by build_stage4_v11).

Preserves Stage 3 Final v1.3 / Stage 4 v1.3 FS paths. Adds scenario filtering on
CAPEX/Debt, Active+unique settlement-term lookup, and Downside DEMO CAPEX/loan
isolation. Explicit zero OPEX override retained (0 ≠ missing).
"""

from __future__ import annotations

from openpyxl.utils import get_column_letter

_P = None



def _fy_year_expr(month_cell: str) -> str:
    """Fiscal year YYYY from month key cell, respecting 01!D30 FYE month."""
    fye = "'01_Assumptions'!$D$30"
    return (
        f'IF({month_cell}="","",'
        f'IF(VALUE(RIGHT({month_cell},2))<={fye},'
        f'LEFT({month_cell},4),TEXT(VALUE(LEFT({month_cell},4))+1,"0")))'
    )


def attach(parent):
    global _P
    _P = parent


def _g(name):
    return getattr(_P, name)


# Month Index helper lives on 07_Trading Terms rows 30+ (written by add_month_index_helper)
_MI_SHEET = "07_Trading Terms"
_MI_FIRST = 31  # data rows: Month | Index | MonthStartDate
_MI_LAST = 33


def _cal(i):
    return _g("cal_cell")(i)

def add_month_index_helper(wb):
    """Explicit forecast calendar indexes — XLOOKUP/SUMIFS friendly (no inline array INDEX/MATCH)."""
    inp, meta, style_header, FONT_SECTION = (
        _g("inp"),
        _g("meta"),
        _g("style_header"),
        _g("FONT_SECTION"),
    )
    MONTHS = _g("MONTHS")
    ws = wb["07_Trading Terms"]
    r0 = 29
    ws.cell(row=r0, column=1, value="Forecast Month Index Helper").font = FONT_SECTION
    ws.cell(
        row=r0 + 1,
        column=1,
        value=(
            "Settlement uses Month Index arithmetic (sale_idx+lag → XLOOKUP). "
            "Beyond horizon → blank collection/payment month (unpaid retained). "
            "Invalid lag (negative / non-integer / non-numeric) → INVALID_TERMS — never IFERROR→blank."
        ),
    )
    for c, h in enumerate(("Month", "Month Index", "Month Start Date"), 1):
        ws.cell(row=r0 + 2, column=c, value=h)
    style_header(ws, r0 + 2, 3)
    # Real Excel dates for optional EDATE path; primary path is index XLOOKUP
    for i, month in enumerate(MONTHS):
        r = r0 + 3 + i
        _g("link")(ws, r, 1, f"={_cal(i)}")
        _g("calc")(ws, r, 2, f'=IF(A{r}="","",{i + 1})')
        _g("calc")(
            ws,
            r,
            3,
            f'=IF(A{r}="","",DATE(VALUE(LEFT(A{r},4)),VALUE(RIGHT(A{r},2)),1))',
        )
    global _MI_FIRST, _MI_LAST
    _MI_FIRST = r0 + 3
    _MI_LAST = r0 + 2 + len(MONTHS)
    meta(ws, _MI_LAST + 2, 1, "Opening AR/AP policy")
    ws.cell(
        row=_MI_LAST + 2,
        column=2,
        value=(
            "Opening AR/AP remain outstanding until collected/paid via normal lag rules "
            "applied to opening balance in month 1 only when Opening Settlement Lag is set; "
            "default Fixture A: outstanding-balance policy (no forced M1 clearance)."
        ),
    )


def _settlement_month_formula(month_cell: str, lag_cell: str) -> str:
    """Transparent settlement month via Month Index helper + XLOOKUP (lags 0/1/2+).

    Guard ISNUMBER before INT — formulas 1.3.4 may evaluate INT(blank) as #VALUE!
    even inside AND(), which would mask inactive/missing terms as errors instead of
    INVALID_TERMS and leave Schedule Integrity OK.
    """
    mi_m = f"'{_MI_SHEET}'!$A${_MI_FIRST}:$A${_MI_LAST}"
    mi_i = f"'{_MI_SHEET}'!$B${_MI_FIRST}:$B${_MI_LAST}"
    sale_idx = f'XLOOKUP({month_cell},{mi_m},{mi_i},"")'
    return (
        f'IF(OR({month_cell}="",NOT(ISNUMBER({lag_cell}))),"INVALID_TERMS",'
        f'IF(OR({lag_cell}<0,{lag_cell}<>INT({lag_cell})),"INVALID_TERMS",'
        f'IF(OR(NOT(ISNUMBER({sale_idx})),{sale_idx}=""),"INVALID_TERMS",'
        f'XLOOKUP(N({sale_idx})+N({lag_cell}),{mi_i},{mi_m},""))))'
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
        # Upside/Downside inherit Base sales/production; OPEX fixed-amount overrides (DEMO deltas)
        ("OX-U01", "Upside", "COST-OPEX", "2026-01", "ACT-M1", 1, None, 20, "Confirm Recurring", "Active", "Upside OPEX $20"),
        ("OX-U02", "Upside", "COST-OPEX", "2026-02", "ACT-M2", 1, None, 20, "Confirm Recurring", "Active", "Upside OPEX $20"),
        ("OX-U03", "Upside", "COST-OPEX", "2026-03", "ACT-M3", 1, None, 20, "Confirm Recurring", "Active", "Upside OPEX $20"),
        ("OX-D01", "Downside", "COST-OPEX", "2026-01", "ACT-M1", 1, None, 50, "Confirm Recurring", "Active", "Downside OPEX $50"),
        ("OX-D02", "Downside", "COST-OPEX", "2026-02", "ACT-M2", 1, None, 50, "Confirm Recurring", "Active", "Downside OPEX $50"),
        ("OX-D03", "Downside", "COST-OPEX", "2026-03", "ACT-M3", 1, None, 50, "Confirm Recurring", "Active", "Downside OPEX $50"),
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
        "Opening Gross",
        "Opening Accum Dep",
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
        0,  # asset-specific opening gross (not company-wide OA-FA duplicate)
        0,  # asset-specific opening AD
        "Fixture A non-mfg; mfg dep path = 0",
    )
    for c, v in enumerate(row, 1):
        inp(ws, 4, c, v)
    # Downside-only CAPEX (excluded from Base via scenario filter)
    row_dn = (
        "AST-DN1",
        "Downside contingency equipment",
        "Equipment",
        "2026-02-01",
        "2026-02",
        40,
        0,
        8,
        "Straight-line monthly",
        0,
        1,
        "POOL-DAIFUKU",
        "Downside",
        "Active",
        0,
        0,
        "Downside DEMO — must not appear in Base CAPEX",
    )
    for c, v in enumerate(row_dn, 1):
        inp(ws, 5, c, v)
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
        "Fee Expense Immediately in draw month when set. Over-repayment → INVALID. "
        "Opening Principal is loan-specific; OA-DEBT is control total (must reconcile)."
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
        "Opening Principal",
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
        0,  # loan-specific opening (not company-wide OA-DEBT duplicate)
        "Fee field Expense Immediately on draw",
    )
    for c, v in enumerate(row, 1):
        inp(ws, 4, c, v)
    # Upside inherits Base financing (OPEX-only switch freeze). Downside-only loan
    # is excluded from Base via scenario filter; comparison shows nonzero Downside financing.
    row_d = (
        "LN-D01",
        "DEMO Bank Downside",
        150,
        "2026-02",
        0.14,
        12,
        "Interest-only then principal",
        1,
        "Accrue and pay in month",
        0,
        "Expense Immediately",
        "Downside",
        "Active",
        0,
        "Downside DEMO distinct draw 150 — excluded from Base",
    )
    for c, v in enumerate(row_d, 1):
        inp(ws, 5, c, v)
    # Overflow pad rows left blank for capacity COUNTA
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
    # Active Status column shifted: M was 13, now N=14 Notes; Active=M=13 still
    # Opening Principal = column N (14)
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

    r = 4
    for ai in range(ASSET_CAP):
        src = 4 + ai
        for mi, month in enumerate(MONTHS):
            # A Asset ID only if Active
            # Active + scenario match (or Base inheritance when Active Scenario has no CAPEX)
            calc(
                ws,
                r,
                1,
                f'=IF(OR(\'14_CAPEX Plan\'!A{src}="",\'14_CAPEX Plan\'!A{src}=0),"",'
                f'IF(LOWER(\'14_CAPEX Plan\'!N{src})<>"active","",'
                f'IF(OR(\'14_CAPEX Plan\'!M{src}=\'01_Assumptions\'!D5,'
                f'AND(\'14_CAPEX Plan\'!M{src}="Base",'
                f'COUNTIFS(\'14_CAPEX Plan\'!$M$4:$M${3+ASSET_CAP},\'01_Assumptions\'!D5,'
                f'\'14_CAPEX Plan\'!$N$4:$N${3+ASSET_CAP},"Active")=0)),'
                f'\'14_CAPEX Plan\'!A{src},"")))',
            )
            _g("link")(ws, r, 2, f"={_cal(mi)}")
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
            # Opening gross: asset-specific Opening Gross (col O) — never company-wide OA-FA
            if mi == 0:
                calc(ws, r, 7, f'=IF(A{r}="","",N(\'14_CAPEX Plan\'!O{src}))')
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
            # Opening AD: asset-specific col P
            if mi == 0:
                calc(ws, r, 16, f'=IF(A{r}="","",N(\'14_CAPEX Plan\'!P{src}))')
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
            # Dep this month: in service AND acquired (gross>0)
            calc(
                ws,
                r,
                18,
                f'=IF(OR(A{r}="",F{r}<>1,NOT(ISNUMBER(Q{r})),N(I{r})<=0),0,'
                f'MIN(N(Q{r}),MAX(0,N(I{r})-N(J{r})-N(P{r}))))',
            )
            calc(ws, r, 19, f'=IF(A{r}="","",N(P{r})+N(R{r}))')
            # NBV: residual floor ONLY after acquisition; else 0 (no NFA before acquis)
            calc(
                ws,
                r,
                20,
                f'=IF(A{r}="","",IF(N(I{r})<=0,0,MAX(N(J{r}),N(I{r})-N(S{r}))))',
            )
            calc(ws, r, 21, f'=IF(A{r}="","",N(R{r})*N(M{r}))')
            calc(ws, r, 22, f'=IF(A{r}="","",N(R{r})*N(N{r}))')
            # Cash in purchase month (cash-only Fixture A)
            calc(ws, r, 23, f'=IF(OR(A{r}="",D{r}<>B{r}),0,N(H{r}))')
            calc(ws, r, 24, "=0")
            # Residual may be set before acquisition (purchase≠in-service). Only
            # invalidate residual>cost once acquired, negative residual, bad life/cost/usage.
            calc(
                ws,
                r,
                25,
                f'=IF(A{r}="","",'
                f'IF(OR(NOT(ISNUMBER(\'14_CAPEX Plan\'!F{src})),\'14_CAPEX Plan\'!F{src}<0,'
                f'NOT(ISNUMBER(K{r})),K{r}<=0,NOT(ISNUMBER(J{r})),J{r}<0,'
                f'N(M{r})+N(N{r})<>1,'
                f'AND(N(I{r})>0,J{r}>N(\'14_CAPEX Plan\'!F{src})),'
                f'AND(LOWER(L{r}&"")<>"straight-line monthly",L{r}<>"")),'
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
        _g("link")(ws, rr, 1, f"={_cal(i)}")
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
        "override replaces master for that cost×month; Additional adds. Selling/Admin payroll from DL. "
        "Fixed Amount Override: ISNUMBER retrieval — numeric 0 ≠ blank (P0-5)."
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
        # P0-5: retrieve overrides with ISNUMBER so numeric 0 ≠ blank.
        # Blank stays blank (ISNUMBER false); 0 and positive pass through as numbers.
        calc(
            ws,
            r,
            8,
            f'=IF(A{r}="","",'
            f'IF(ISNUMBER(\'13_OPEX Plan\'!G{src}),\'13_OPEX Plan\'!G{src},'
            f'IF(\'13_OPEX Plan\'!G{src}="","",\'13_OPEX Plan\'!G{src})))',
        )
        calc(
            ws,
            r,
            9,
            f'=IF(A{r}="","",'
            f'IF(ISNUMBER(\'13_OPEX Plan\'!H{src}),\'13_OPEX Plan\'!H{src},'
            f'IF(\'13_OPEX Plan\'!H{src}="","",\'13_OPEX Plan\'!H{src})))',
        )
        calc(
            ws,
            r,
            10,
            f'=IF(OR(A{r}="",LOWER(F{r})<>"active"),"",'
            f'SUMIFS({OC_RATE},{OC_ID},C{r},{OC_CLASS},"OPEX",{OC_ACT},"Active"))',
        )
        # Resolved: Fixed override (ISNUMBER incl. explicit 0) → Qty×Rate → Additional×master;
        # Confirm w/o override = 0 (master counted once in monthly summary)
        calc(
            ws,
            r,
            11,
            f'=IF(OR(A{r}="",LOWER(F{r})<>"active"),"",'
            f'IF(ISNUMBER(I{r}),N(I{r}),'
            f'IF(AND(ISNUMBER(H{r}),ISNUMBER(G{r})),N(G{r})*N(H{r}),'
            f'IF(AND(LOWER(E{r})="additional",ISNUMBER(G{r}),ISNUMBER(J{r})),G{r}*J{r},'
            f'IF(LOWER(E{r})="additional",IF(ISNUMBER(J{r}),J{r},0),0)))))',
        )
        # Replace when Confirm/Replacement AND override is numeric (0 ≠ missing)
        calc(
            ws,
            r,
            12,
            f'=IF(OR(A{r}="",LOWER(F{r})<>"active"),0,'
            f'IF(AND(OR(LOWER(E{r})="confirm recurring",LOWER(E{r})="replacement override"),'
            f'OR(ISNUMBER(I{r}),ISNUMBER(H{r}))),1,0))',
        )
        # Unknown Operating Cost ID → INVALID; non-selected scenario → N/A (no contamination)
        calc(
            ws,
            r,
            13,
            f'=IF(A{r}="","",IF(OR(LOWER(F{r})<>"active",B{r}<>\'01_Assumptions\'!D5),"N/A",'
            f'IF(OR(C{r}="",D{r}="",E{r}="",'
            f'COUNTIFS({OC_ID},C{r},{OC_CLASS},"OPEX",{OC_ACT},"Active")=0),'
            f'"INVALID","OK")))',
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
        _g("link")(ws, r, 1, f"={_cal(i)}")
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
                f'IF(LOWER(\'15F_Financing Plan\'!M{src})<>"active","",'
                f'IF(OR(\'15F_Financing Plan\'!L{src}=\'01_Assumptions\'!D5,'
                f'AND(\'15F_Financing Plan\'!L{src}="Base",'
                f'COUNTIFS(\'15F_Financing Plan\'!$L$4:$L${3+LOAN_CAP},\'01_Assumptions\'!D5,'
                f'\'15F_Financing Plan\'!$M$4:$M${3+LOAN_CAP},"Active")=0)),'
                f'\'15F_Financing Plan\'!A{src},"")))',
            )
            _g("link")(ws, r, 2, f"={_cal(mi)}")
            # Loan-specific opening principal (col N) — NOT company-wide OA-DEBT
            if mi == 0:
                calc(ws, r, 3, f'=IF(A{r}="","",N(\'15F_Financing Plan\'!N{src}))')
            else:
                calc(ws, r, 3, f'=IF(A{r}="","",I{r-1})')
            # Reject negative draw amounts
            calc(
                ws,
                r,
                4,
                f'=IF(OR(A{r}="",\'15F_Financing Plan\'!D{src}<>B{r}),0,'
                f'IF(N(\'15F_Financing Plan\'!C{src})<0,0,N(\'15F_Financing Plan\'!C{src})))',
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
            # Raw scheduled principal
            calc(
                ws,
                r,
                12,
                f'=IF(A{r}="","",SUMIFS(\'15F_Financing Plan\'!$C${sf}:$C${sl},'
                f'\'15F_Financing Plan\'!$A${sf}:$A${sl},A{r},'
                f'\'15F_Financing Plan\'!$B${sf}:$B${sl},B{r}))',
            )
            # Applied principal: reject negative (do not increase cash/debt); excess still applied but INVALID
            calc(
                ws,
                r,
                8,
                f'=IF(A{r}="","",IF(OR(NOT(ISNUMBER(L{r})),N(L{r})<0),0,N(L{r})))',
            )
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
            # INVALID: negative raw principal/draw, excess repay, unsupported method/fee treatment
            calc(
                ws,
                r,
                11,
                f'=IF(A{r}="","",'
                f'IF(OR(NOT(ISNUMBER(I{r})),I{r}<0,'
                f'N(H{r})>N(C{r})+N(D{r}),'
                f'AND(ISNUMBER(L{r}),L{r}<0),'
                f'N(\'15F_Financing Plan\'!C{src})<0,'
                f'AND(LOWER(\'15F_Financing Plan\'!G{src}&"")<>"interest-only then principal",'
                f'\'15F_Financing Plan\'!G{src}<>""),'
                f'AND(LOWER(\'15F_Financing Plan\'!K{src}&"")<>"expense immediately",'
                f'N(\'15F_Financing Plan\'!J{src})<>0)),'
                f'"INVALID","OK"))',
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
        _g("link")(ws, rr, 1, f"={_cal(i)}")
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
        _g("link")(ws, rr, 1, f"={_cal(i)}")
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
        "detail_first": first,
        "detail_last": r - 1,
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
    """Customer AR + Supplier AP with Month Index settlement and cumulative roll-forward."""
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
        value=(
            "Table F — Customer AR (Month Index settlement; gross invoices; "
            "beyond-horizon unpaid retained; INVALID_TERMS never blanked via IFERROR)"
        ),
    ).font = FONT_SECTION
    headers = [
        "Sales Plan ID",
        "Forecast Month",
        "Channel ID",
        "Customer ID",
        "Net Line Revenue",
        "Gross Invoice",
        "Settlement Lag Months",
        "Collection Month",
        "Settlement Status",
        "Validation",
    ]
    for c, h in enumerate(headers, 1):
        ws.cell(row=start + 1, column=c, value=h)
    style_header(ws, start + 1, len(headers))
    rev_first, rev_last = rev["rev_first"], rev["rev_last"]
    # Gross invoice col on revenue calc (R) if present else net (O)
    gross_col = rev.get("gross_col", "R")
    net_col = "O"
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
            f'\'18_Revenue Calc\'!{net_col}{rev_first}:{net_col}{rev_last},""))',
        )
        calc(
            ws,
            r,
            6,
            f'=IF(A{r}="","",XLOOKUP(A{r},\'18_Revenue Calc\'!A{rev_first}:A{rev_last},'
            f'\'18_Revenue Calc\'!{gross_col}{rev_first}:{gross_col}{rev_last},""))',
        )
        # Lag: sales override if numeric else channel terms.
        # Enforce Active + uniqueness; missing/ambiguous/inactive → blank lag → INVALID_TERMS
        calc(
            ws,
            r,
            7,
            f'=IF(OR(A{r}="",A{r}=0),"",'
            f'IF(ISNUMBER(\'09_Sales Plan\'!O{sp}),\'09_Sales Plan\'!O{sp},'
            f'IF(COUNTIFS(\'07_Trading Terms\'!$A$12:$A$20,C{r},'
            f'\'07_Trading Terms\'!$D$12:$D$20,"Active")<>1,"",'
            f'SUMIFS(\'07_Trading Terms\'!$B$12:$B$20,'
            f'\'07_Trading Terms\'!$A$12:$A$20,C{r},'
            f'\'07_Trading Terms\'!$D$12:$D$20,"Active"))))',
        )
        calc(
            ws,
            r,
            8,
            f'=IF(OR(A{r}="",A{r}=0),"",{_settlement_month_formula(f"B{r}", f"G{r}")})',
        )
        # Status: INVALID_TERMS / BEYOND (blank month + valid lag) / WITHIN
        calc(
            ws,
            r,
            9,
            f'=IF(OR(A{r}="",A{r}=0),"",'
            f'IF(OR(H{r}="INVALID_TERMS",ISERROR(H{r})),"INVALID_TERMS",'
            f'IF(H{r}="","BEYOND","WITHIN")))',
        )
        calc(
            ws,
            r,
            10,
            f'=IF(OR(A{r}="",A{r}=0),"",'
            # Non-applicable scenario sales (no revenue) → N/A, not INVALID
            f'IF(OR(E{r}="",F{r}="",'
            f'XLOOKUP(A{r},\'18_Revenue Calc\'!A{rev_first}:A{rev_last},'
            f'\'18_Revenue Calc\'!P{rev_first}:P{rev_last},"")="N/A"),"N/A",'
            f'IF(OR(NOT(ISNUMBER(E{r})),NOT(ISNUMBER(F{r})),I{r}="INVALID_TERMS",'
            f'ISERROR(H{r}),ISERROR(I{r}),NOT(ISNUMBER(G{r})),G{r}<0),'
            f'"INVALID","OK")))',
        )
    ar_last = ar_first + SALES_CAP - 1

    # Supplier AP
    s2 = ar_last + 3
    ws.cell(
        row=s2,
        column=1,
        value="Table G — Supplier AP (Month Index payment lag; gross supplier invoices)",
    ).font = FONT_SECTION
    for c, h in enumerate(
        [
            "Purchase Plan ID",
            "Forecast Month",
            "Material ID",
            "Receipt Value",
            "Gross Supplier Invoice",
            "Payment Lag Months",
            "Payment Month",
            "Settlement Status",
            "Validation",
        ],
        1,
    ):
        ws.cell(row=s2 + 1, column=c, value=h)
    style_header(ws, s2 + 1, 9)
    pt_first, pt_last = wc["pt_first"], wc["pt_last"]
    ap_first = s2 + 2
    for i in range(PURCH_CAP):
        r = ap_first + i
        link(ws, r, 1, f"='12_Purchase Plan'!A{4+i}")
        link(ws, r, 2, f'=IF(OR(A{r}="",A{r}=0),"",\'12_Purchase Plan\'!B{4+i})')
        link(ws, r, 3, f'=IF(OR(A{r}="",A{r}=0),"",\'12_Purchase Plan\'!C{4+i})')
        calc(
            ws,
            r,
            4,
            f'=IF(OR(A{r}="",A{r}=0),"",XLOOKUP(A{r},\'27_WC Calc\'!A{pt_first}:A{pt_last},'
            f'\'27_WC Calc\'!N{pt_first}:N{pt_last},""))',
        )
        # Gross supplier invoice = net receipt × (1+nonrecoverable/recoverable purchase tax rate)
        # Fixture: purchase tax rate from Assumptions D23 (default 0) → gross = net
        calc(
            ws,
            r,
            5,
            f'=IF(OR(A{r}="",A{r}=0,NOT(ISNUMBER(D{r}))),"",'
            f'N(D{r})*(1+IFERROR(N(\'01_Assumptions\'!D23),0)))',
        )
        calc(
            ws,
            r,
            6,
            f'=IF(OR(A{r}="",A{r}=0),"",'
            f'IF(ISNUMBER(\'12_Purchase Plan\'!J{4+i}),\'12_Purchase Plan\'!J{4+i},'
            f'XLOOKUP(\'12_Purchase Plan\'!F{4+i},'
            f'\'07_Trading Terms\'!$A$16:$A$20,\'07_Trading Terms\'!$B$16:$B$20,"")))',
        )
        calc(
            ws,
            r,
            7,
            f'=IF(OR(A{r}="",A{r}=0),"",{_settlement_month_formula(f"B{r}", f"F{r}")})',
        )
        calc(
            ws,
            r,
            8,
            f'=IF(OR(A{r}="",A{r}=0),"",'
            f'IF(OR(G{r}="INVALID_TERMS",ISERROR(G{r})),"INVALID_TERMS",'
            f'IF(G{r}="","BEYOND","WITHIN")))',
        )
        calc(
            ws,
            r,
            9,
            f'=IF(OR(A{r}="",A{r}=0),"",'
            f'IF(OR(NOT(ISNUMBER(D{r})),H{r}="INVALID_TERMS",'
            f'ISERROR(G{r}),ISERROR(H{r}),NOT(ISNUMBER(F{r})),F{r}<0),'
            f'"INVALID","OK"))',
        )
    ap_last = ap_first + PURCH_CAP - 1

    # Monthly WC roll-forward — cumulative identities (gross AR/AP)
    s3 = ap_last + 3
    ws.cell(
        row=s3,
        column=1,
        value=(
            "Table H — Monthly WC Summary "
            "(Close=Open+GrossInvoices−Collections / Open+GrossPurch−Payments; "
            "opening inv value for CF)"
        ),
    ).font = FONT_SECTION
    for c, h in enumerate(
        [
            "Month",
            "Gross Invoices",
            "Collections",
            "Closing AR",
            "Purchases Accrued Gross",
            "Purchase Payments",
            "Closing AP",
            "Materials Inventory Value",
            "Opening AR (roll)",
            "Opening AP (roll)",
            "Opening Inventory (for CF)",
            "AR Validation",
            "AP Validation",
        ],
        1,
    ):
        ws.cell(row=s3 + 1, column=c, value=h)
    style_header(ws, s3 + 1, 13)
    inv_first, inv_last = wc["rd_first"], wc["rd_last"]
    ar_open_cell = openings.get("ar_open_cell", "0")
    ap_open_cell = openings.get("ap_open_cell", "0")
    inv_open_cell = openings.get("inv_open_cell", "0")
    for i, month in enumerate(MONTHS):
        r = s3 + 2 + i
        _g("link")(ws, r, 1, f"={_cal(i)}")
        # Gross invoices / collections by collection month (OK only; blank beyond → unpaid)
        calc(
            ws,
            r,
            2,
            f'=SUMIFS($F${ar_first}:$F${ar_last},$B${ar_first}:$B${ar_last},A{r},'
            f'$J${ar_first}:$J${ar_last},"OK")',
        )
        calc(
            ws,
            r,
            3,
            f'=SUMIFS($F${ar_first}:$F${ar_last},$H${ar_first}:$H${ar_last},A{r},'
            f'$J${ar_first}:$J${ar_last},"OK")',
        )
        if i == 0:
            calc(ws, r, 9, f"=N({ar_open_cell})")
        else:
            calc(ws, r, 9, f"=N(D{r-1})")
        calc(ws, r, 4, f"=N(I{r})+N(B{r})-N(C{r})")
        calc(
            ws,
            r,
            5,
            f'=SUMIFS($E${ap_first}:$E${ap_last},$B${ap_first}:$B${ap_last},A{r},'
            f'$I${ap_first}:$I${ap_last},"OK")',
        )
        calc(
            ws,
            r,
            6,
            f'=SUMIFS($E${ap_first}:$E${ap_last},$G${ap_first}:$G${ap_last},A{r},'
            f'$I${ap_first}:$I${ap_last},"OK")',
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
        # Opening inventory: authoritative for M1 CF; prior close for later months
        if i == 0:
            calc(ws, r, 11, f"=N({inv_open_cell})")
        else:
            calc(ws, r, 11, f"=N(H{r-1})")
        calc(
            ws,
            r,
            12,
            # Detect INVALID labels and blank/error validation cells (not only FAIL strings)
            f'=IF(OR(COUNTIFS($B${ar_first}:$B${ar_last},A{r},$J${ar_first}:$J${ar_last},"INVALID")>0,'
            f'SUMPRODUCT(($B${ar_first}:$B${ar_last}=A{r})*ISERROR($J${ar_first}:$J${ar_last}))>0),'
            f'"INVALID","OK")',
        )
        calc(
            ws,
            r,
            13,
            f'=IF(OR(COUNTIFS($B${ap_first}:$B${ap_last},A{r},$I${ap_first}:$I${ap_last},"INVALID")>0,'
            f'SUMPRODUCT(($B${ap_first}:$B${ap_last}=A{r})*ISERROR($I${ap_first}:$I${ap_last}))>0),'
            f'"INVALID","OK")',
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
        "inv_open_by_month": {m: f"'27_WC Calc'!K{s3+2+i}" for i, m in enumerate(MONTHS)},
        "ar_valid_by_month": {m: f"'27_WC Calc'!L{s3+2+i}" for i, m in enumerate(MONTHS)},
        "ap_valid_by_month": {m: f"'27_WC Calc'!M{s3+2+i}" for i, m in enumerate(MONTHS)},
        "purch_gross_by_month": {m: f"'27_WC Calc'!E{s3+2+i}" for i, m in enumerate(MONTHS)},
    }


def add_tax_calc(wb, rev=None, openings=None, wcx=None):
    """Sales + income tax; Fixture A rates zero → unchanged zeros. Income tax from EBT (row 14)."""
    title, inp, calc, style_header, autosize, FONT_SECTION = (
        _g("title"),
        _g("inp"),
        _g("calc"),
        _g("style_header"),
        _g("autosize"),
        _g("FONT_SECTION"),
    )
    MONTHS = _g("MONTHS")
    openings = openings or {}
    wcx = wcx or {}
    ws = wb.create_sheet("28_Tax Calc")
    title(ws, "28_Tax Calc — CALC (sales tax + income tax; gross invoices; EBT income tax)")
    ws["A2"] = (
        "Net sales / output tax / gross invoices aligned with AR; recoverable vs nonrecoverable "
        "purchase tax; tax L/R; remittance lag; income tax = rate × MAX(EBT,0) from P&L row 14. "
        "Fixture A rates 0 unchanged. Inclusive/exclusive via revenue basis."
    )
    ws["A2"].font = FONT_SECTION
    meta = _g("meta")
    meta(ws, 3, 1, "Sales Tax Rate")
    calc(ws, 3, 2, "=IFERROR(N('01_Assumptions'!D20),0)")
    meta(ws, 4, 1, "Income Tax Rate")
    calc(ws, 4, 2, "=IFERROR(N('01_Assumptions'!D21),0)")
    meta(ws, 5, 1, "Sales Tax Remittance Lag Months")
    calc(ws, 5, 2, "=IFERROR(N('01_Assumptions'!D22),0)")
    meta(ws, 6, 1, "Purchase Tax Rate")
    calc(ws, 6, 2, "=IFERROR(N('01_Assumptions'!D23),0)")
    meta(ws, 7, 1, "Purchase Tax Recoverable Share (0..1)")
    calc(ws, 7, 2, "=IFERROR(N('01_Assumptions'!D24),1)")
    meta(ws, 8, 1, "Income Tax Payment Lag Months")
    calc(ws, 8, 2, "=IFERROR(N('01_Assumptions'!D25),0)")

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
        "Income Tax Paid",
        "Income Tax Payable Closing",
        "Total Tax Liability Closing",
        "Validation",
        "Month Index",
        "Sales Tax Settle Month",
        "Income Tax Settle Month",
    ]
    for c, h in enumerate(headers, 1):
        ws.cell(row=10, column=c, value=h)
    style_header(ws, 10, len(headers))
    tax_first = 11
    tax_open = openings.get("tax_open_cell", "0")
    mi_m = f"'{_MI_SHEET}'!$A${_MI_FIRST}:$A${_MI_LAST}"
    mi_i = f"'{_MI_SHEET}'!$B${_MI_FIRST}:$B${_MI_LAST}"
    for i, month in enumerate(MONTHS):
        r = tax_first + i
        _g("link")(ws, r, 1, f"={_cal(i)}")
        calc(ws, r, 2, f"='29_P&L'!{get_column_letter(2 + i)}4")
        # Line-level output tax from 18_Revenue Calc (Tax Treatment rates); not Assumptions D20 alone
        calc(
            ws,
            r,
            3,
            f'=IF(NOT(ISNUMBER(B{r})),"",'
            f'SUMIFS(\'18_Revenue Calc\'!$Q$4:$Q$23,\'18_Revenue Calc\'!$P$4:$P$23,"OK",'
            f'\'18_Revenue Calc\'!$B$4:$B$23,A{r}))',
        )
        calc(ws, r, 4, f'=IF(NOT(ISNUMBER(B{r})),"",N(B{r})+N(C{r}))')
        purch_cell = wcx.get("purch_gross_by_month", {}).get(month, "0")
        # Net purch = gross/(1+rate); recoverable share × rate × net
        calc(
            ws,
            r,
            5,
            f"=IF(N($B$6)=0,0,N($B$6)*N($B$7)*N({purch_cell})/(1+N($B$6)))",
        )
        calc(
            ws,
            r,
            6,
            f"=IF(N($B$6)=0,0,N($B$6)*(1-N($B$7))*N({purch_cell})/(1+N($B$6)))",
        )
        calc(ws, r, 7, f"=N(C{r})-N(E{r})")
        # Month-index settlement (same methodology as AR): settle_idx = sale_idx + lag
        calc(ws, r, 15, f'=IF(A{r}="","",XLOOKUP(A{r},{mi_m},{mi_i},""))')
        calc(
            ws,
            r,
            16,
            f'=IF(OR(A{r}="",NOT(ISNUMBER($B$5)),$B$5<0,$B$5<>INT($B$5)),"INVALID_TERMS",'
            f'XLOOKUP(N(O{r})+N($B$5),{mi_i},{mi_m},""))',
        )
        calc(
            ws,
            r,
            17,
            f'=IF(OR(A{r}="",NOT(ISNUMBER($B$8)),$B$8<0,$B$8<>INT($B$8)),"INVALID_TERMS",'
            f'XLOOKUP(N(O{r})+N($B$8),{mi_i},{mi_m},""))',
        )
        # Remittance in this month = prior periods whose settle month = this month
        # + current period when lag=0. Beyond horizon → blank settle → unpaid retained.
        if i == 0:
            calc(
                ws,
                r,
                8,
                f'=IF(P{r}="INVALID_TERMS","",IF(P{r}=A{r},N(G{r}),0))',
            )
        else:
            remit_parts = "+".join(
                f"IF(P{tax_first+k}=A{r},N(G{tax_first+k}),0)" for k in range(0, i + 1)
            )
            calc(ws, r, 8, f'=IF(P{r}="INVALID_TERMS","",{remit_parts})')
        if i == 0:
            calc(ws, r, 9, f"=IF(H{r}=\"\",N({tax_open})+N(G{r}),N({tax_open})+N(G{r})-N(H{r}))")
        else:
            calc(ws, r, 9, f"=IF(H{r}=\"\",N(I{r-1})+N(G{r}),N(I{r-1})+N(G{r})-N(H{r}))")
        # Income tax from EBT row 14 (NOT fee row 13)
        calc(ws, r, 10, f"=MAX(0,N('29_P&L'!{get_column_letter(2 + i)}14))*N($B$4)")
        # Income tax paid via month-index lag (not lag=0-only)
        if i == 0:
            calc(
                ws,
                r,
                11,
                f'=IF(Q{r}="INVALID_TERMS","",IF(Q{r}=A{r},N(J{r}),0))',
            )
        else:
            paid_parts = "+".join(
                f"IF(Q{tax_first+k}=A{r},N(J{tax_first+k}),0)" for k in range(0, i + 1)
            )
            calc(ws, r, 11, f'=IF(Q{r}="INVALID_TERMS","",{paid_parts})')
        if i == 0:
            calc(ws, r, 12, f"=IF(K{r}=\"\",N(J{r}),N(J{r})-N(K{r}))")
        else:
            calc(ws, r, 12, f"=IF(K{r}=\"\",N(L{r-1})+N(J{r}),N(L{r-1})+N(J{r})-N(K{r}))")
        calc(ws, r, 13, f"=N(I{r})+N(L{r})")
        calc(
            ws,
            r,
            14,
            f'=IF(OR(NOT(ISNUMBER(B{r})),NOT(ISNUMBER(C{r})),NOT(ISNUMBER(J{r})),'
            f'P{r}="INVALID_TERMS",Q{r}="INVALID_TERMS",'
            f'NOT(ISNUMBER($B$3)),$B$3<0,NOT(ISNUMBER($B$4)),$B$4<0,'
            f'NOT(ISNUMBER($B$6)),$B$6<0,NOT(ISNUMBER($B$7)),OR($B$7<0,$B$7>1)),'
            f'"INVALID","OK")',
        )
    autosize(ws)
    return {
        "tax_first": tax_first,
        "tax_last": tax_first + len(MONTHS) - 1,
        "rate_cell": "'28_Tax Calc'!B3",
        "income_lag_cell": "'28_Tax Calc'!B8",
        "output_by_month": {m: f"'28_Tax Calc'!C{tax_first+i}" for i, m in enumerate(MONTHS)},
        "gross_by_month": {m: f"'28_Tax Calc'!D{tax_first+i}" for i, m in enumerate(MONTHS)},
        "nonrecover_by_month": {
            m: f"'28_Tax Calc'!F{tax_first+i}" for i, m in enumerate(MONTHS)
        },
        "tax_pay_close_by_month": {
            m: f"'28_Tax Calc'!I{tax_first+i}" for i, m in enumerate(MONTHS)
        },
        "income_tax_by_month": {m: f"'28_Tax Calc'!J{tax_first+i}" for i, m in enumerate(MONTHS)},
        "income_tax_paid_by_month": {
            m: f"'28_Tax Calc'!K{tax_first+i}" for i, m in enumerate(MONTHS)
        },
        "income_tax_payable_by_month": {
            m: f"'28_Tax Calc'!L{tax_first+i}" for i, m in enumerate(MONTHS)
        },
        "total_tax_liab_by_month": {
            m: f"'28_Tax Calc'!M{tax_first+i}" for i, m in enumerate(MONTHS)
        },
        "remit_by_month": {m: f"'28_Tax Calc'!H{tax_first+i}" for i, m in enumerate(MONTHS)},
    }




def add_financial_statements(wb, cogs, opex, capex, debt, wcx, openings, dl, oh, tax=None):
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
        _g("link")(ws, 3, 2 + i, f"={_cal(i)}")
    # FY-year helper row (consistent annual keys; partial FYs + shortened horizons)
    for mi in range(n_m):
        col = get_column_letter(2 + mi)
        _g("calc")(
            ws,
            2,
            2 + mi,
            f'=IF({col}3="","",{_fy_year_expr(col + "3")})',
        )
    ws.cell(row=3, column=total_col, value="Total")
    # Annual year columns — formula-driven from calendar (not hardcoded FY2026–28)
    # Up to 4 FY labels (Apr start can span 4 calendar years in 36 months)
    year_cols = {}
    for yi in range(4):
        c = total_col + 1 + yi
        year_cols[yi] = c
        last_h = get_column_letter(1 + n_m)
        if yi == 0:
            _g("calc")(ws, 3, c, '=IF(B2="","","FY"&B2)')
        else:
            prev_last = get_column_letter(total_col + yi)
            first_ann = get_column_letter(total_col + 1)
            _g("calc")(
                ws,
                3,
                c,
                f'=IFERROR("FY"&INDEX($B$2:{last_h}$2,'
                f'MATCH(1,INDEX(($B$2:{last_h}$2<>"")*'
                f'(COUNTIF({first_ann}$3:{prev_last}$3,"FY"&$B$2:{last_h}$2)=0),0),0)),"")',
            )
    style_header(ws, 3, total_col + 4)

    for li, lab in enumerate(lines):
        r = 4 + li
        meta(ws, r, 1, lab)
        for mi, month in enumerate(MONTHS):
            c = 2 + mi
            mr = mfirst + mi
            if lab == "Revenue":
                calc(ws, r, c, f'=IF({get_column_letter(c)}$3="","",N(\'23_COGS Calc\'!C{mr}))')
            elif lab == "COGS":
                calc(ws, r, c, f'=IF({get_column_letter(c)}$3="","",N(\'23_COGS Calc\'!J{mr}))')
            elif lab == "OPEX excl. Dep":
                calc(ws, r, c, f'=IF({get_column_letter(c)}$3="","",N({opex["excl_by_month"][month]}))')
            elif lab == "Non-Mfg Depreciation":
                calc(ws, r, c, f'=IF({get_column_letter(c)}$3="","",N({opex["nonmfg_by_month"][month]}))')
            elif lab == "Total OPEX":
                calc(ws, r, c, f'=IF({get_column_letter(c)}$3="","",N({opex["total_by_month"][month]}))')
            elif lab == "Interest Expense":
                calc(ws, r, c, f'=IF({get_column_letter(c)}$3="","",N({debt["interest_by_month"][month]}))')
            elif lab == "Financing Fee Expense":
                calc(ws, r, c, f'=IF({get_column_letter(c)}$3="","",N({debt["fee_by_month"][month]}))')
            elif lab == "Income Tax":
                calc(ws, r, c, f'=IF({get_column_letter(c)}$3="","",N(\'28_Tax Calc\'!J{tax_first+mi}))')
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
        for yi, yc in year_cols.items():
            last_m = col_letter(n_m - 1)
            yc_l = get_column_letter(yc)
            calc(
                ws,
                r,
                yc,
                f'=IF({yc_l}$3="","",'
                f'SUMPRODUCT(($B$2:{last_m}$2=RIGHT({yc_l}$3,4))*'
                f'(IF(ISNUMBER(B{r}:{last_m}{r}),N(B{r}:{last_m}{r}),0))))',
            )

    for mi in range(n_m):
        cl = col_letter(mi)
        calc(
            ws,
            6,
            mi + 2,
            f'=IF({cl}$3="","",IF(OR(NOT(ISNUMBER({cl}4)),NOT(ISNUMBER({cl}5))),"",N({cl}4)-N({cl}5)))',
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
        _g("link")(wcf, 3, 2 + i, f"={_cal(i)}")
    for mi in range(n_m):
        col = get_column_letter(2 + mi)
        _g("calc")(
            wcf,
            2,
            2 + mi,
            f'=IF({col}3="","",{_fy_year_expr(col + "3")})',
        )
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

    # Annual CF year columns (flow sums by calendar year from headers)
    cf_total = 2 + n_m
    wcf.cell(row=3, column=cf_total, value="Total")
    for yi in range(4):
        c = cf_total + 1 + yi
        last_h = get_column_letter(1 + n_m)
        if yi == 0:
            _g("calc")(wcf, 3, c, '=IF(B2="","","FY"&B2)')
        else:
            prev_last = get_column_letter(cf_total + yi)
            first_ann = get_column_letter(cf_total + 1)
            _g("calc")(
                wcf,
                3,
                c,
                f'=IFERROR("FY"&INDEX($B$2:{last_h}$2,'
                f'MATCH(1,INDEX(($B$2:{last_h}$2<>"")*'
                f'(COUNTIF({first_ann}$3:{prev_last}$3,"FY"&$B$2:{last_h}$2)=0),0),0)),"")',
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
                    f'SUMPRODUCT(($B$2:{last_l}$2=RIGHT({yc_l}$3,4))*'
                    f'(IF(ISNUMBER(B{r}:{last_l}{r}),N(B{r}:{last_l}{r}),0))))',
                )
        elif r in period_end_rows:
            # Opening cash (r=4): FIRST month in FY; Closing (r=20): LAST month in FY
            if r == 4:
                calc(wcf, r, cf_total, f"=N({first_l}{r})")
            else:
                # Closing / period-end Total = last active forecast month (header non-blank)
                calc(
                    wcf,
                    r,
                    cf_total,
                    f'=IFERROR(LOOKUP(2,1/($B$3:{last_l}$3<>""),B{r}:{last_l}{r}),"")',
                )
            for yi in range(4):
                yc = cf_total + 1 + yi
                yc_l = get_column_letter(yc)
                if r == 4:
                    # First opening in FY band
                    calc(
                        wcf,
                        r,
                        yc,
                        f'=IF({yc_l}$3="","",'
                        f'IFERROR(INDEX(B{r}:{last_l}{r},1/(1/'
                        f'MATCH(1,INDEX($B$2:{last_l}$2=RIGHT({yc_l}$3,4),0),0))),""))',
                    )
                else:
                    # Last closing in FY band
                    calc(
                        wcf,
                        r,
                        yc,
                        f'=IF({yc_l}$3="","",'
                        f'IFERROR(LOOKUP(2,1/($B$2:{last_l}$2=RIGHT({yc_l}$3,4))/'
                        f'(B{r}:{last_l}{r}<>""),B{r}:{last_l}{r}),""))',
                    )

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
        _g("link")(wbs, 3, 2 + i, f"={_cal(i)}")
    for mi in range(n_m):
        col = get_column_letter(2 + mi)
        _g("calc")(
            wbs,
            2,
            2 + mi,
            f'=IF({col}3="","",{_fy_year_expr(col + "3")})',
        )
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

    # Annual BS year columns — period-end balances (last month in FY)
    bs_total = 2 + n_m
    wbs.cell(row=3, column=bs_total, value="Total/End")  # last active forecast month, not always AK
    for yi in range(4):
        c = bs_total + 1 + yi
        last_h = get_column_letter(1 + n_m)
        if yi == 0:
            _g("calc")(wbs, 3, c, '=IF(B2="","","FY"&B2)')
        else:
            prev_last = get_column_letter(bs_total + yi)
            first_ann = get_column_letter(bs_total + 1)
            _g("calc")(
                wbs,
                3,
                c,
                f'=IFERROR("FY"&INDEX($B$2:{last_h}$2,'
                f'MATCH(1,INDEX(($B$2:{last_h}$2<>"")*'
                f'(COUNTIF({first_ann}$3:{prev_last}$3,"FY"&$B$2:{last_h}$2)=0),0),0)),"")',
            )
    style_header(wbs, 3, bs_total + 4)
    last_l = col_letter(n_m - 1)
    for r in range(4, 18):
        calc(
            wbs,
            r,
            bs_total,
            f'=IFERROR(LOOKUP(2,1/($B$3:{last_l}$3<>""),B{r}:{last_l}{r}),"")',
        )
        for yi in range(4):
            yc = bs_total + 1 + yi
            yc_l = get_column_letter(yc)
            calc(
                wbs,
                r,
                yc,
                f'=IF({yc_l}$3="","",'
                f'IFERROR(LOOKUP(2,1/($B$2:{last_l}$2=RIGHT({yc_l}$3,4))/'
                f'(B{r}:{last_l}{r}<>""),B{r}:{last_l}{r}),""))',
            )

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
        "years": sorted({int(m[:4]) for m in MONTHS}),
        "year_cols": year_cols,
    }

