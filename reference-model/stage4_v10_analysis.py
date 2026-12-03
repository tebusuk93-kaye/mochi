"""Stage 4 v1.0 analytical OUTPUT sheets 32–35.

Profitability (D-120 measures), financial ratios (N/A on bad denom),
funding/liquidity shortfall (no auto inject), scenario comparison.
One FS engine — analyses link to 18/23/24/26/27/29–31.
"""

from __future__ import annotations

_P = None


def attach(parent):
    global _P
    _P = parent


def _g(name):
    return getattr(_P, name)


def add_analysis_sheets(
    wb, cogs=None, rev=None, opex=None, debt=None, wcx=None, fs=None, tax=None, dl=None, ready=None
):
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
    MONTHS = _g("MONTHS")
    SALES_CAP = _g("SALES_CAP")
    cogs = cogs or {}
    rev = rev or {}
    opex = opex or {}
    debt = debt or {}
    wcx = wcx or {}
    fs = fs or {}
    tax = tax or {}

    # -------------------------------------------------------------------------
    # 32_Profitability
    # -------------------------------------------------------------------------
    ws = wb.create_sheet("32_Profitability")
    title(ws, "32_Profitability — OUTPUT (GP / CM / activity / channel; D-120)")
    ws["A2"] = (
        "Standard UPC ≠ forecast COGS. Contribution ≠ fully allocated GP. "
        "Channel/activity allocate sold-product mfg by physical consumption; "
        "unallocated mfg + shared corporate OH shown explicitly — not forced into channels. "
        "Draft vs validated revenue distinguished."
    )
    ws["A2"].font = FONT_SECTION

    ready = ready or {}
    meta(ws, 3, 1, "Active Scenario")
    link(ws, 3, 2, "='01_Assumptions'!D5")
    meta(ws, 4, 1, "Overall Readiness")
    rc = ready.get("readiness_cell", "'36_Model Checks'!B140")
    calc(ws, 4, 2, rc if str(rc).startswith("=") else f"={rc}")

    # Company monthly P&L bridge
    ws.cell(row=6, column=1, value="Table A — Company Profitability by Month").font = FONT_SECTION
    hdr = [
        "Month",
        "Draft Revenue",
        "Validated Revenue",
        "Revenue Growth %",
        "COGS",
        "Gross Profit",
        "Gross Margin %",
        "Variable Mfg+Pack (sold+sale pack)",
        "Contribution Margin",
        "CM %",
        "OPEX excl Dep",
        "EBITDA",
        "EBIT",
        "Net Income",
        "NI Margin %",
        "Break-even Revenue",
        "Validation",
    ]
    for c, h in enumerate(hdr, 1):
        ws.cell(row=7, column=c, value=h)
    style_header(ws, 7, len(hdr))

    mfirst = cogs.get("monthly_first", 50)
    for i, month in enumerate(MONTHS):
        r = 8 + i
        inp(ws, r, 1, month)
        # Draft / validated from revenue snap (same for M1 fixture; M2/M3 may be blank validated)
        calc(ws, r, 2, f"=N('29_P&L'!{chr(66+i)}4)")
        calc(ws, r, 3, f"=IF('18_Revenue Calc'!B{rev.get('ready_row', 30)}=\"READY\",N('29_P&L'!{chr(66+i)}4),\"\")")
        if i == 0:
            calc(ws, r, 4, "=\"N/A\"")
        else:
            calc(
                ws,
                r,
                4,
                f'=IF(OR(NOT(ISNUMBER(C{r-1})),N(C{r-1})=0,NOT(ISNUMBER(C{r}))),"N/A",(N(C{r})-N(C{r-1}))/N(C{r-1}))',
            )
        calc(ws, r, 5, f"=N('29_P&L'!{chr(66+i)}5)")
        calc(ws, r, 6, f"=N('29_P&L'!{chr(66+i)}6)")
        calc(
            ws,
            r,
            7,
            f'=IF(OR(NOT(ISNUMBER(C{r})),N(C{r})=0,NOT(ISNUMBER(F{r}))),"N/A",N(F{r})/N(C{r}))',
        )
        # Variable proxy: sold mfg (COGS calc col F by month) + sale pack; excludes unalloc FOH
        calc(
            ws,
            r,
            8,
            f"=SUMIFS('23_COGS Calc'!$F$4:$F$18,'23_COGS Calc'!$I$4:$I$18,\"OK\","
            f"'23_COGS Calc'!$C$4:$C$18,A{r})+IFERROR(N({wcx.get('sale_pack_by_month', {}).get(month, 0)}),0)",
        )
        calc(ws, r, 9, f"=IF(OR(NOT(ISNUMBER(C{r})),NOT(ISNUMBER(H{r}))),\"\",N(C{r})-N(H{r}))")
        calc(
            ws,
            r,
            10,
            f'=IF(OR(NOT(ISNUMBER(C{r})),N(C{r})=0,NOT(ISNUMBER(I{r}))),"N/A",N(I{r})/N(C{r}))',
        )
        calc(ws, r, 11, f"=N('29_P&L'!{chr(66+i)}7)")
        calc(ws, r, 12, f"=N('29_P&L'!{chr(66+i)}11)")
        calc(ws, r, 13, f"=N('29_P&L'!{chr(66+i)}10)")
        calc(ws, r, 14, f"=N('29_P&L'!{chr(66+i)}16)")
        calc(
            ws,
            r,
            15,
            f'=IF(OR(NOT(ISNUMBER(C{r})),N(C{r})=0,NOT(ISNUMBER(N{r}))),"N/A",N(N{r})/N(C{r}))',
        )
        # BE rev = fixed / CM ratio; fixed ≈ OPEX excl + unalloc FOH in COGS; N/A if CM<=0
        calc(
            ws,
            r,
            16,
            f'=IF(OR(NOT(ISNUMBER(J{r})),N(J{r})<=0,NOT(ISNUMBER(K{r}))),"N/A",N(K{r})/N(J{r}))',
        )
        calc(
            ws,
            r,
            17,
            f'=IF(OR(NOT(ISNUMBER(B{r})),NOT(ISNUMBER(E{r}))),"INVALID","OK")',
        )

    # Channel profitability
    s = 12
    ws.cell(row=s, column=1, value="Table B — Channel Profitability (M1; physical consumption bridge)").font = FONT_SECTION
    ch = [
        "Channel ID",
        "Sales Qty",
        "Revenue",
        "Allocated Sold Mfg (by SKU consumption)",
        "Sale-stage Pack",
        "Direct Channel Costs",
        "Contribution Margin",
        "Allocated Shared Fixed",
        "Fully Allocated Profit",
        "Unallocated Mfg (company)",
        "Shared Corporate OH (not forced)",
        "Validation",
    ]
    for c, h in enumerate(ch, 1):
        ws.cell(row=s + 1, column=c, value=h)
    style_header(ws, s + 1, len(ch))
    channels = [("CH-RETAIL", 14), ("CH-WHOLESALE", 15)]
    for ch_id, r in channels:
        inp(ws, r, 1, ch_id)
        calc(
            ws,
            r,
            2,
            f"=SUMIFS('18_Revenue Calc'!$G$4:$G${3+SALES_CAP},'18_Revenue Calc'!$C$4:$C${3+SALES_CAP},A{r},"
            f"'18_Revenue Calc'!$P$4:$P${3+SALES_CAP},\"OK\")",
        )
        calc(
            ws,
            r,
            3,
            f"=SUMIFS('18_Revenue Calc'!$O$4:$O${3+SALES_CAP},'18_Revenue Calc'!$C$4:$C${3+SALES_CAP},A{r},"
            f"'18_Revenue Calc'!$P$4:$P${3+SALES_CAP},\"OK\")",
        )
        # Allocated sold mfg proxy: channel revenue share × company sold mfg (transparent; not arbitrary OH dump)
        calc(
            ws,
            r,
            4,
            f'=IF(OR(NOT(ISNUMBER(SUMIFS(\'18_Revenue Calc\'!$O$4:$O${3+SALES_CAP},'
            f'\'18_Revenue Calc\'!$P$4:$P${3+SALES_CAP},"OK"))),'
            f'SUMIFS(\'18_Revenue Calc\'!$O$4:$O${3+SALES_CAP},'
            f'\'18_Revenue Calc\'!$P$4:$P${3+SALES_CAP},"OK")=0),"",'
            f'N(C{r})/SUMIFS(\'18_Revenue Calc\'!$O$4:$O${3+SALES_CAP},'
            f'\'18_Revenue Calc\'!$P$4:$P${3+SALES_CAP},"OK")*'
            f'SUMIFS(\'23_COGS Calc\'!$F$4:$F$18,\'23_COGS Calc\'!$I$4:$I$18,"OK",'
            f'\'23_COGS Calc\'!$C$4:$C$18,"2026-01"))',
        )
        calc(ws, r, 5, "=0")  # sale pack attributed at company; channel direct pack TBD
        calc(ws, r, 6, "=0")  # no channel-specific direct fixed in Fixture A
        calc(ws, r, 7, f"=IF(OR(NOT(ISNUMBER(C{r})),NOT(ISNUMBER(D{r}))),\"\",N(C{r})-N(D{r})-N(E{r})-N(F{r}))")
        calc(ws, r, 8, "=0")  # do NOT arbitrarily assign company OH
        calc(ws, r, 9, f"=IF(NOT(ISNUMBER(G{r})),\"\",N(G{r})-N(H{r}))")
        calc(ws, r, 10, "='23_COGS Calc'!B25")
        calc(ws, r, 11, f"=N('24_OPEX Calc'!F{opex.get('opex_first', 19)})")
        calc(
            ws,
            r,
            12,
            f'=IF(OR(NOT(ISNUMBER(C{r})),NOT(ISNUMBER(D{r}))),"INVALID","OK")',
        )
    # Channel recon to company revenue
    meta(ws, 17, 1, "Channel Revenue Σ vs Company Draft Revenue")
    calc(ws, 17, 2, "=N(C14)+N(C15)")
    calc(ws, 17, 3, "='18_Revenue Calc'!B27")
    calc(ws, 17, 4, '=IF(ABS(B17-C17)<=0.01,"PASS","FAIL")')

    # Activity profitability
    ws.cell(row=19, column=1, value="Table C — Activity / Event Profitability").font = FONT_SECTION
    ah = [
        "Activity ID",
        "Revenue",
        "Variable Costs",
        "Contribution Margin",
        "Direct Activity Fixed (event OPEX)",
        "Activity Contribution after Direct Fixed",
        "Allocated Shared Fixed",
        "Fully Allocated Activity Profit",
        "Unallocated (explicit)",
        "Validation",
    ]
    for c, h in enumerate(ah, 1):
        ws.cell(row=20, column=c, value=h)
    style_header(ws, 20, len(ah))
    for i, act in enumerate(("ACT-M1", "ACT-M2", "ACT-M3")):
        r = 21 + i
        inp(ws, r, 1, act)
        calc(
            ws,
            r,
            2,
            f"=SUMIFS('18_Revenue Calc'!$O$4:$O${3+SALES_CAP},"
            f"'09_Sales Plan'!$D$4:$D${3+SALES_CAP},A{r},"
            f"'18_Revenue Calc'!$P$4:$P${3+SALES_CAP},\"OK\")",
        )
        # Variable: revenue share of company variable for M1 activity only when revenue>0
        calc(
            ws,
            r,
            3,
            f'=IF(OR(NOT(ISNUMBER(B{r})),B{r}=0),0,'
            f'IF(A{r}="ACT-M1",N(H8),0))',
        )
        calc(ws, r, 4, f"=N(B{r})-N(C{r})")
        # Direct activity fixed from OPEX plan rows tagged to activity (selected scenario)
        calc(
            ws,
            r,
            5,
            f"=SUMIFS('24_OPEX Calc'!$K$5:$K$14,'13_OPEX Plan'!$E$4:$E$13,A{r},"
            f"'24_OPEX Calc'!$M$5:$M$14,\"OK\")",
        )
        calc(ws, r, 6, f"=N(D{r})-N(E{r})")
        calc(ws, r, 7, "=0")
        calc(ws, r, 8, f"=N(F{r})-N(G{r})")
        calc(ws, r, 9, f"=IF(A{r}=\"ACT-M1\",N(J14),N('29_P&L'!B7))")
        calc(ws, r, 10, f'=IF(NOT(ISNUMBER(B{r})),"INVALID","OK")')

    meta(ws, 25, 1, "Activity+Unallocated recon note")
    meta(
        ws,
        25,
        2,
        "Unallocated mfg and corporate OH remain company-level; not forced into activities.",
    )

    # SKU profitability (forecast vs standard label)
    ws.cell(row=27, column=1, value="Table D — Selling SKU Profitability (forecast; standard UPC separate)").font = FONT_SECTION
    sh = [
        "SKU ID",
        "Qty Sold",
        "Forecast Revenue",
        "Forecast Allocated COGS Proxy",
        "Forecast GP",
        "Standard UPC (label only)",
        "Validation",
    ]
    for c, h in enumerate(sh, 1):
        ws.cell(row=28, column=c, value=h)
    style_header(ws, 28, len(sh))
    skus = ["SKU-STR", "SKU-MAT", "SKU-BOX", "SKU-TEA", "SKU-SET"]
    for i, sku in enumerate(skus):
        r = 29 + i
        inp(ws, r, 1, sku)
        calc(
            ws,
            r,
            2,
            f"=SUMIFS('18_Revenue Calc'!$G$4:$G${3+SALES_CAP},'18_Revenue Calc'!$D$4:$D${3+SALES_CAP},A{r},"
            f"'18_Revenue Calc'!$P$4:$P${3+SALES_CAP},\"OK\")",
        )
        calc(
            ws,
            r,
            3,
            f"=SUMIFS('18_Revenue Calc'!$O$4:$O${3+SALES_CAP},'18_Revenue Calc'!$D$4:$D${3+SALES_CAP},A{r},"
            f"'18_Revenue Calc'!$P$4:$P${3+SALES_CAP},\"OK\")",
        )
        calc(
            ws,
            r,
            4,
            f'=IF(OR(NOT(ISNUMBER(SUMIFS(\'18_Revenue Calc\'!$O$4:$O${3+SALES_CAP},'
            f'\'18_Revenue Calc\'!$P$4:$P${3+SALES_CAP},"OK"))),'
            f'SUMIFS(\'18_Revenue Calc\'!$O$4:$O${3+SALES_CAP},'
            f'\'18_Revenue Calc\'!$P$4:$P${3+SALES_CAP},"OK")=0),"",'
            f'N(C{r})/SUMIFS(\'18_Revenue Calc\'!$O$4:$O${3+SALES_CAP},'
            f'\'18_Revenue Calc\'!$P$4:$P${3+SALES_CAP},"OK")*N(\'23_COGS Calc\'!B29))',
        )
        calc(ws, r, 5, f"=IF(OR(NOT(ISNUMBER(C{r})),NOT(ISNUMBER(D{r}))),\"\",N(C{r})-N(D{r}))")
        calc(ws, r, 6, "=\"Standard UPC — see 22_UPC Calc (≠ forecast COGS)\"")
        calc(ws, r, 7, f'=IF(NOT(ISNUMBER(C{r})),"INVALID","OK")')

    autosize(ws)

    # -------------------------------------------------------------------------
    # 33_Financial Ratios
    # -------------------------------------------------------------------------
    wr = wb.create_sheet("33_Financial Ratios")
    title(wr, "33_Financial Ratios — OUTPUT (liquidity / solvency / profitability KPIs)")
    wr["A2"] = (
        "Definitions documented per row. Invalid/zero denominator → N/A (never misleading 0). "
        "Sources: 29_P&L, 30_Cash Flow, 31_Balance Sheet, 26_Debt Calc."
    )
    wr["A2"].font = FONT_SECTION
    rh = ["Metric", "Month", "Value", "Numerator", "Denominator", "Definition / Source", "Status"]
    for c, h in enumerate(rh, 1):
        wr.cell(row=4, column=c, value=h)
    style_header(wr, 4, len(rh))

    # Build ratio rows for each month
    rr = 5
    for i, month in enumerate(MONTHS):
        col = chr(66 + i)
        # Gross margin
        inp(wr, rr, 1, "Gross Margin %")
        inp(wr, rr, 2, month)
        calc(
            wr,
            rr,
            3,
            f'=IF(OR(NOT(ISNUMBER(\'29_P&L\'!{col}4)),N(\'29_P&L\'!{col}4)=0),'
            f'"N/A",N(\'29_P&L\'!{col}6)/N(\'29_P&L\'!{col}4))',
        )
        calc(wr, rr, 4, f"=N('29_P&L'!{col}6)")
        calc(wr, rr, 5, f"=N('29_P&L'!{col}4)")
        meta(wr, rr, 6, "GP / Revenue (29)")
        calc(wr, rr, 7, f'=IF(OR(C{rr}="N/A",ISNUMBER(C{rr})),"OK","INVALID")')
        rr += 1
        # Current ratio ≈ (Cash+AR+Inv) / (AP+Tax+current debt) — all current in fixture
        inp(wr, rr, 1, "Current Ratio")
        inp(wr, rr, 2, month)
        calc(
            wr,
            rr,
            3,
            f'=IF(OR(NOT(ISNUMBER(\'31_Balance Sheet\'!{col}9)),'
            f'NOT(ISNUMBER(\'31_Balance Sheet\'!{col}10)),'
            f'NOT(ISNUMBER(\'31_Balance Sheet\'!{col}11)),'
            f'(N(\'31_Balance Sheet\'!{col}9)+N(\'31_Balance Sheet\'!{col}10)+'
            f'N(\'31_Balance Sheet\'!{col}11))=0),"N/A",'
            f'(N(\'31_Balance Sheet\'!{col}4)+N(\'31_Balance Sheet\'!{col}5)+'
            f'N(\'31_Balance Sheet\'!{col}6))/'
            f'(N(\'31_Balance Sheet\'!{col}9)+N(\'31_Balance Sheet\'!{col}10)+'
            f'N(\'31_Balance Sheet\'!{col}11)))',
        )
        meta(wr, rr, 6, "(Cash+AR+Inv)/(AP+Debt+Tax) from 31")
        calc(wr, rr, 7, f'=IF(OR(C{rr}="N/A",ISNUMBER(C{rr})),"OK","INVALID")')
        rr += 1
        # Quick ratio
        inp(wr, rr, 1, "Quick Ratio")
        inp(wr, rr, 2, month)
        calc(
            wr,
            rr,
            3,
            f'=IF(OR(NOT(ISNUMBER(\'31_Balance Sheet\'!{col}9)),'
            f'(N(\'31_Balance Sheet\'!{col}9)+N(\'31_Balance Sheet\'!{col}10)+'
            f'N(\'31_Balance Sheet\'!{col}11))=0),"N/A",'
            f'(N(\'31_Balance Sheet\'!{col}4)+N(\'31_Balance Sheet\'!{col}5))/'
            f'(N(\'31_Balance Sheet\'!{col}9)+N(\'31_Balance Sheet\'!{col}10)+'
            f'N(\'31_Balance Sheet\'!{col}11)))',
        )
        meta(wr, rr, 6, "(Cash+AR)/current liabilities")
        calc(wr, rr, 7, f'=IF(OR(C{rr}="N/A",ISNUMBER(C{rr})),"OK","INVALID")')
        rr += 1
        # D/E
        inp(wr, rr, 1, "Debt / Equity")
        inp(wr, rr, 2, month)
        calc(
            wr,
            rr,
            3,
            f'=IF(OR(NOT(ISNUMBER(\'31_Balance Sheet\'!{col}15)),'
            f'N(\'31_Balance Sheet\'!{col}15)=0),"N/A",'
            f'N(\'31_Balance Sheet\'!{col}10)/N(\'31_Balance Sheet\'!{col}15))',
        )
        meta(wr, rr, 6, "Debt / Total Equity (31)")
        calc(wr, rr, 7, f'=IF(OR(C{rr}="N/A",ISNUMBER(C{rr})),"OK","INVALID")')
        rr += 1
        # Interest coverage
        inp(wr, rr, 1, "Interest Coverage")
        inp(wr, rr, 2, month)
        calc(
            wr,
            rr,
            3,
            f'=IF(OR(NOT(ISNUMBER(\'29_P&L\'!{col}12)),N(\'29_P&L\'!{col}12)=0),'
            f'"N/A",N(\'29_P&L\'!{col}10)/N(\'29_P&L\'!{col}12))',
        )
        meta(wr, rr, 6, "EBIT / Interest (29); N/A if interest=0")
        calc(wr, rr, 7, f'=IF(OR(C{rr}="N/A",ISNUMBER(C{rr})),"OK","INVALID")')
        rr += 1
        # DSCR
        inp(wr, rr, 1, "DSCR")
        inp(wr, rr, 2, month)
        calc(
            wr,
            rr,
            3,
            f'=IF(OR(NOT(ISNUMBER(\'30_Cash Flow\'!{col}16)),'
            f'NOT(ISNUMBER(\'29_P&L\'!{col}12)),'
            f'(N(\'30_Cash Flow\'!{col}16)+N(\'29_P&L\'!{col}12))=0),"N/A",'
            f'N(\'30_Cash Flow\'!{col}12)/(N(\'30_Cash Flow\'!{col}16)+N(\'29_P&L\'!{col}12)))',
        )
        meta(wr, rr, 6, "CFO / (Principal + Interest); N/A if debt service=0")
        calc(wr, rr, 7, f'=IF(OR(C{rr}="N/A",ISNUMBER(C{rr})),"OK","INVALID")')
        rr += 1

    autosize(wr)

    # -------------------------------------------------------------------------
    # 34_Funding Analysis
    # -------------------------------------------------------------------------
    wf = wb.create_sheet("34_Funding Analysis")
    title(wf, "34_Funding Analysis — OUTPUT (liquidity / shortfall; no auto inject)")
    wf["A2"] = (
        "Funding Gap = MAX(0, Min Desired Cash − projected closing cash). "
        "Gap is analysis only — NOT an automatic loan or equity injection. "
        "Min Desired Cash from 01_Assumptions!D27."
    )
    wf["A2"].font = FONT_SECTION
    meta(wf, 3, 1, "Minimum Desired Cash")
    link(wf, 3, 2, "='01_Assumptions'!D27")

    fh = [
        "Month",
        "Opening Cash",
        "CFO",
        "CFI",
        "CFF",
        "Closing Cash",
        "Min Cash to Date",
        "Burn (if CFO<0)",
        "Runway Months",
        "Working Capital",
        "Funding Shortfall",
        "Required Additional Funding",
        "Total Debt",
        "Scheduled Debt Service",
        "Maturity Exposure",
    ]
    for c, h in enumerate(fh, 1):
        wf.cell(row=5, column=c, value=h)
    style_header(wf, 5, len(fh))
    for i, month in enumerate(MONTHS):
        r = 6 + i
        col = chr(66 + i)
        inp(wf, r, 1, month)
        calc(wf, r, 2, f"=N('30_Cash Flow'!{col}4)")
        calc(wf, r, 3, f"=N('30_Cash Flow'!{col}12)")
        calc(wf, r, 4, f"=N('30_Cash Flow'!{col}14)")
        calc(wf, r, 5, f"=N('30_Cash Flow'!{col}18)")
        calc(wf, r, 6, f"=N('30_Cash Flow'!{col}20)")
        if i == 0:
            calc(wf, r, 7, f"=N(F{r})")
        else:
            calc(wf, r, 7, f"=MIN(G{r-1},N(F{r}))")
        calc(wf, r, 8, f"=IF(N(C{r})<0,-N(C{r}),0)")
        calc(
            wf,
            r,
            9,
            f'=IF(OR(N(H{r})=0,NOT(ISNUMBER(F{r}))),"N/A",N(F{r})/N(H{r}))',
        )
        calc(
            wf,
            r,
            10,
            f"=N('31_Balance Sheet'!{col}4)+N('31_Balance Sheet'!{col}5)+"
            f"N('31_Balance Sheet'!{col}6)-N('31_Balance Sheet'!{col}9)-"
            f"N('31_Balance Sheet'!{col}11)",
        )
        calc(wf, r, 11, f"=MAX(0,N($B$3)-N(F{r}))")
        calc(wf, r, 12, f"=N(K{r})")  # display only — no injection
        calc(wf, r, 13, f"=N('31_Balance Sheet'!{col}10)")
        calc(
            wf,
            r,
            14,
            f"=N('30_Cash Flow'!{col}16)+N('29_P&L'!{col}12)",
        )
        calc(wf, r, 15, f"=IF(N(M{r})=0,0,N(M{r}))")  # all fixture debt current-ish

    meta(wf, 10, 1, "Peak Funding Shortfall")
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
    meta(wf, 13, 2, "NONE — shortfall displayed only")
    autosize(wf)

    # -------------------------------------------------------------------------
    # 35_Scenarios
    # -------------------------------------------------------------------------
    wsc = wb.create_sheet("35_Scenarios")
    title(wsc, "35_Scenarios — OUTPUT (Base / Upside / Downside comparison)")
    wsc["A2"] = (
        "One authoritative FS engine (29–31) driven by Active Scenario (01!D5). "
        "Upside/Downside inherit Base sales/production; OPEX overrides on 13_OPEX Plan. "
        "Comparison metrics via SUMIFS/XLOOKUP by Scenario ID — no separate inconsistent models. "
        "Documented deltas: Upside OPEX $20; Downside OPEX $50; Base Confirm→master $30."
    )
    wsc["A2"].font = FONT_SECTION
    meta(wsc, 3, 1, "Selected Active Scenario")
    link(wsc, 3, 2, "='01_Assumptions'!D5")
    meta(wsc, 4, 1, "Selected Scenario FS Revenue M1")
    link(wsc, 4, 2, "='29_P&L'!B4")
    meta(wsc, 5, 1, "Selected Scenario FS NI M1")
    link(wsc, 5, 2, "='29_P&L'!B16")
    meta(wsc, 6, 1, "Selected Scenario Closing Cash M1")
    link(wsc, 6, 2, "='30_Cash Flow'!B20")

    wsc.cell(row=8, column=1, value="Table A — Scenario Comparison (OPEX plan grain + selected FS)").font = FONT_SECTION
    sch = [
        "Scenario ID",
        "Inheritance Rule",
        "M1 OPEX Override/Plan Amount",
        "M1 Expected OPEX excl Dep",
        "Selected? (1/0)",
        "FS Revenue M1 (if selected)",
        "FS COGS M1 (if selected)",
        "FS NI M1 (if selected)",
        "FS Cash M1 (if selected)",
        "FS Cash M2 (if selected)",
        "Delta OPEX vs Base",
        "Notes",
    ]
    for c, h in enumerate(sch, 1):
        wsc.cell(row=9, column=c, value=h)
    style_header(wsc, 9, len(sch))

    scenarios = [
        ("Base", "Authoritative fixture", 0, "Fixture A Confirm Recurring → master $30"),
        ("Upside", "Inherit Base sales/prod; OPEX override $20", 20, "DEMO +cash vs Base via lower OPEX"),
        ("Downside", "Inherit Base sales/prod; OPEX override $50", 50, "DEMO −cash vs Base via higher OPEX"),
    ]
    for i, (sid, rule, ox, notes) in enumerate(scenarios):
        r = 10 + i
        inp(wsc, r, 1, sid)
        inp(wsc, r, 2, rule)
        calc(
            wsc,
            r,
            3,
            f"=SUMIFS('24_OPEX Calc'!$K$5:$K$14,'24_OPEX Calc'!$B$5:$B$14,A{r},"
            f"'13_OPEX Plan'!$D$4:$D$13,\"2026-01\")",
        )
        inp(wsc, r, 4, ox if sid != "Base" else 30)
        calc(wsc, r, 5, f'=IF(A{r}=\'01_Assumptions\'!D5,1,0)')
        calc(wsc, r, 6, f'=IF(E{r}=1,N(\'29_P&L\'!B4),"")')
        calc(wsc, r, 7, f'=IF(E{r}=1,N(\'29_P&L\'!B5),"")')
        calc(wsc, r, 8, f'=IF(E{r}=1,N(\'29_P&L\'!B16),"")')
        calc(wsc, r, 9, f'=IF(E{r}=1,N(\'30_Cash Flow\'!B20),"")')
        calc(wsc, r, 10, f'=IF(E{r}=1,N(\'30_Cash Flow\'!C20),"")')
        calc(wsc, r, 11, f"=N(D{r})-30")
        inp(wsc, r, 12, notes)

    meta(wsc, 14, 1, "Cross-scenario contamination check")
    calc(
        wsc,
        14,
        2,
        '=IF(COUNTIFS(\'24_OPEX Calc\'!$M$5:$M$14,"OK",'
        '\'24_OPEX Calc\'!$B$5:$B$14,"<>"&\'01_Assumptions\'!D5)=0,'
        '"PASS — only Active Scenario OPEX rows OK","FAIL")',
    )
    meta(wsc, 15, 1, "Switch Active Scenario (01!D5) to Upside/Downside to refresh FS columns")
    autosize(wsc)

    return {
        "profitability": "32_Profitability",
        "ratios": "33_Financial Ratios",
        "funding": "34_Funding Analysis",
        "scenarios": "35_Scenarios",
    }
