"""Stage 5A Final v1.3 analytical OUTPUT sheets 32–35 + 35S.

Independent scenario FS blocks (no Active mirrors), source-based CM fixed costs,
month-consistent recons; Stage 5B selected-scenario + 36-month horizon.
"""

from __future__ import annotations

from openpyxl.utils import get_column_letter

_P = None


def attach(parent):
    global _P
    _P = parent


def _g(name):
    return getattr(_P, name)


def add_analysis_sheets(
    wb, cogs=None, rev=None, opex=None, debt=None, wcx=None, fs=None, tax=None, dl=None, ready=None
):
    title, inp, calc, meta, link, style_header, autosize, FONT_SECTION, FONT_CALC = (
        _g("title"),
        _g("inp"),
        _g("calc"),
        _g("meta"),
        _g("link"),
        _g("style_header"),
        _g("autosize"),
        _g("FONT_SECTION"),
        _g("FONT_CALC"),
    )
    MONTHS = _g("MONTHS")
    cal_cell = _g("cal_cell")
    MONTH_CAP = _g("MONTH_CAP")
    SALES_CAP = _g("SALES_CAP")
    cogs = cogs or {}
    rev = rev or {}
    opex = opex or {}
    debt = debt or {}
    wcx = wcx or {}
    ready = ready or {}

    bf = cogs.get("bridge_first", 60)
    bl = cogs.get("bridge_last", 139)
    bridge = f"'23_COGS Calc'"

    # -------------------------------------------------------------------------
    # 32_Profitability
    # -------------------------------------------------------------------------
    ws = wb.create_sheet("32_Profitability")
    title(ws, "32_Profitability — OUTPUT (bridge-driven GP / CM / activity / channel)")
    ws["A2"] = (
        "Coverage limits: channel/activity/SKU = Analysis-Month; COGS bridge recon = M1 + monthly "
        "+ full-horizon + April financial (FAIL→analytical INVALID). Not a lender dashboard. "
        "Stage 5A CM: VC = DM+VOH+prod pack on sold+disposal + sale pack (payroll FIXED in capacity; "
        "FOH FIXED). Fixed base = Fixed payroll + Fixed mfg OH + Fixed OPEX. "
        "Direct sales margin ≠ CM; fully allocated profit labeled separately. "
        "INVALID when FS not READY, bridge recon FAIL, or month recon FAIL."
    )
    ws["A2"].font = FONT_SECTION

    meta(ws, 3, 1, "Active Scenario")
    link(ws, 3, 2, "='01_Assumptions'!D5")
    meta(ws, 4, 1, "Overall Financial Readiness")
    calc(
        ws,
        4,
        2,
        '=IFERROR(XLOOKUP("Overall Financial Readiness",\'36_Model Checks\'!$A$1:$A$500,'
        '\'36_Model Checks\'!$B$1:$B$500,""),"")',
    )
    meta(ws, 6, 1, "Analysis Month")
    inp(ws, 6, 2, MONTHS[0])  # editable; default Fixture A M1; must match a calendar key
    sold_recon = cogs.get("bridge_sold_recon_cell", "'23_COGS Calc'!B73")
    pack_recon = cogs.get("bridge_pack_recon_cell", "'23_COGS Calc'!B74")
    inv_cnt = cogs.get("bridge_invalid_count_cell", "'23_COGS Calc'!B77")
    cogs_ready = cogs.get("cogs_recon_ready_cell", "'23_COGS Calc'!B4096")
    # Profitability Validation gates on M1/monthly/horizon COGS recon + April financial
    meta(ws, 5, 1, "Profitability Validation")
    calc(
        ws,
        5,
        2,
        f'=IF(OR(B4="",B4="NOT READY",B4="INVALID"),"INVALID",'
        f'IF(OR({sold_recon}="FAIL",{pack_recon}="FAIL",N({inv_cnt})>0,'
        f'{cogs_ready}="INVALID"),'
        f'"INVALID",'
        f'IF(OR(D18="FAIL",D19="FAIL",D28="FAIL",D29="FAIL",D39="FAIL"),"INVALID",'
        f'IF(OR(B4="READY",B4="OK"),"OK","INVALID"))))',
    )

    fmc_f = cogs.get("fmc_first", 4)
    fmc_l = cogs.get("fmc_last", 21)
    sold_first = 4
    sold_last = 3 + _g("OP_CAP")

    # --- Table A Company ---
    ws.cell(row=7, column=1, value="Table A — Company Profitability by Month (Stage 5A CM/BE)").font = FONT_SECTION
    hdr = [
        "Month",
        "Draft Revenue",
        "Validated Revenue",
        "Revenue Growth %",
        "COGS",
        "Gross Profit",
        "Gross Margin %",
        "Direct Sales Cost (mfg+sale pack)",
        "Variable Cost (DM+VOH+pack sold+disp+sale)",
        "Variable Selling/Pack",
        "Fixed Mfg OH (period)",
        "Fixed Payroll (capacity)",
        "Contribution Margin (Rev−VC)",
        "CM %",
        "Fixed OPEX excl Dep",
        "EBITDA",
        "EBIT / Operating Profit",
        "Net Income",
        "NI Margin %",
        "Complete Fixed Base",
        "Break-even Revenue",
        "BE Notes",
        "Validation",
        "Disposal Cost (full UPC)",
        "Sale Pack only",
    ]
    for c, h in enumerate(hdr, 1):
        ws.cell(row=8, column=c, value=h)
    style_header(ws, 8, len(hdr))

    for i, month in enumerate(MONTHS):
        r = 9 + i
        col = get_column_letter(2 + i)
        link(ws, r, 1, f"={cal_cell(i)}")
        calc(ws, r, 2, f"=N('29_P&L'!{col}4)")
        calc(ws, r, 3, f"=IF('18_Revenue Calc'!B{rev.get('ready_row', 30)}=\"READY\",N('29_P&L'!{col}4),\"\")")
        if i == 0:
            calc(ws, r, 4, '="N/A"')
        else:
            calc(
                ws,
                r,
                4,
                f'=IF(OR(NOT(ISNUMBER(C{r-1})),N(C{r-1})=0,NOT(ISNUMBER(C{r}))),"N/A",(N(C{r})-N(C{r-1}))/N(C{r-1}))',
            )
        calc(ws, r, 5, f"=N('29_P&L'!{col}5)")
        calc(ws, r, 6, f"=N('29_P&L'!{col}6)")
        calc(
            ws,
            r,
            7,
            f'=IF(OR($B$5="INVALID",NOT(ISNUMBER(C{r})),N(C{r})=0,NOT(ISNUMBER(F{r}))),"N/A",N(F{r})/N(C{r}))',
        )
        calc(
            ws,
            r,
            8,
            f"=SUMIFS({bridge}!$P${bf}:$P${bl},{bridge}!$Q${bf}:$Q${bl},\"OK\","
            f"{bridge}!$C${bf}:$C${bl},A{r})",
        )
        # VC = sold mfg + disposal − period DL − period alloc FOH + sale pack
        # (removes fixed payroll & fixed FOH from sold+disposal UPC; keeps DM+VOH+prod pack)
        mrow = cogs.get("monthly_first", 53) + i
        calc(
            ws,
            r,
            9,
            f"=N('23_COGS Calc'!E{mrow})+N('23_COGS Calc'!F{mrow})"
            f"-SUMIFS('22_UPC Calc'!$I${fmc_f}:$I${fmc_l},'22_UPC Calc'!$O${fmc_f}:$O${fmc_l},\"OK\","
            f"'22_UPC Calc'!$D${fmc_f}:$D${fmc_l},A{r})"
            f"-SUMIFS('22_UPC Calc'!$K${fmc_f}:$K${fmc_l},'22_UPC Calc'!$O${fmc_f}:$O${fmc_l},\"OK\","
            f"'22_UPC Calc'!$D${fmc_f}:$D${fmc_l},A{r})"
            f"+N('23_COGS Calc'!I{mrow})",
        )
        calc(ws, r, 10, f"=N('23_COGS Calc'!I{mrow})")
        # Fixed mfg OH = period FOH allocated + unalloc
        calc(
            ws,
            r,
            11,
            f"=SUMIFS('22_UPC Calc'!$K${fmc_f}:$K${fmc_l},'22_UPC Calc'!$O${fmc_f}:$O${fmc_l},\"OK\","
            f"'22_UPC Calc'!$D${fmc_f}:$D${fmc_l},A{r})"
            f"+N('23_COGS Calc'!G{cogs.get('monthly_first', 53)+i})",
        )
        # Fixed payroll = SOURCE planned mfg payroll (shifts), not allocation-only UPC DL
        # When production/sales qty=0, paid shifts still incur payroll.
        calc(
            ws,
            r,
            12,
            f"=SUMIFS('20_DL Calc'!$Q$145:$Q$159,'20_DL Calc'!$B$145:$B$159,A{r},"
            f"'20_DL Calc'!$X$145:$X$159,1,'20_DL Calc'!$U$145:$U$159,\"OK\")"
            f"+SUMIFS('20_DL Calc'!$Q$145:$Q$159,'20_DL Calc'!$B$145:$B$159,A{r},"
            f"'20_DL Calc'!$X$145:$X$159,1,'20_DL Calc'!$U$145:$U$159,\"INVALID\")",
        )
        # CM = Rev − VC
        calc(ws, r, 13, f"=IF(OR(NOT(ISNUMBER(C{r})),NOT(ISNUMBER(I{r}))),\"\",N(C{r})-N(I{r}))")
        calc(
            ws,
            r,
            14,
            f'=IF(OR($B$5="INVALID",NOT(ISNUMBER(C{r})),N(C{r})=0,NOT(ISNUMBER(M{r}))),"N/A",N(M{r})/N(C{r}))',
        )
        calc(ws, r, 15, f"=N('29_P&L'!{col}7)")
        calc(ws, r, 16, f"=N('29_P&L'!{col}11)")
        calc(ws, r, 17, f"=N('29_P&L'!{col}10)")
        calc(ws, r, 18, f"=N('29_P&L'!{col}16)")
        calc(
            ws,
            r,
            19,
            f'=IF(OR($B$5="INVALID",NOT(ISNUMBER(C{r})),N(C{r})=0,NOT(ISNUMBER(R{r}))),"N/A",N(R{r})/N(C{r}))',
        )
        # Complete fixed base = Fixed payroll + Fixed mfg OH + Fixed OPEX
        calc(
            ws,
            r,
            20,
            f"=IF(OR(NOT(ISNUMBER(K{r})),NOT(ISNUMBER(L{r})),NOT(ISNUMBER(O{r}))),\"\","
            f"N(K{r})+N(L{r})+N(O{r}))",
        )
        calc(
            ws,
            r,
            21,
            f'=IF(OR($B$5="INVALID",NOT(ISNUMBER(N{r})),N(N{r})<=0,NOT(ISNUMBER(T{r})),N(T{r})<=0),"N/A",N(T{r})/N(N{r}))',
        )
        calc(
            ws,
            r,
            22,
            f'="Fixed=source payroll+mfg OH(period alloc+unalloc)+OPEX excl dep; VC=DM+VOH+prod/sale pack on sold+disposal; '
            f'CM−fixed−nonmfg depr → OP; Direct sales margin ≠ CM; N/A if CM≤0/incomplete"',
        )
        calc(
            ws,
            r,
            23,
            f'=IF($B$5="INVALID","INVALID",'
            f'IF(OR(NOT(ISNUMBER(B{r})),NOT(ISNUMBER(E{r})),NOT(ISNUMBER(I{r}))),"INVALID",'
            f'IF(AND(ISNUMBER(M{r}),ISNUMBER(T{r}),ISNUMBER(Q{r}),'
            f'ABS(N(M{r})-N(T{r})-N(\'29_P&L\'!{col}8)-N(Q{r}))>0.02),"RECON_FAIL","OK")))',
        )
        calc(ws, r, 24, f"=N('23_COGS Calc'!F{cogs.get('monthly_first', 53)+i})")
        calc(ws, r, 25, f"=N('23_COGS Calc'!I{cogs.get('monthly_first', 53)+i})")

    # --- Table B Channel (below Table A; do not overlap 36-month block) ---
    s = 9 + len(MONTHS) + 2  # header+months then gap
    ws.cell(
        row=s,
        column=1,
        value="Table B — Channel Profitability (Analysis Month; sales COGS bridge — no revenue share)",
    ).font = FONT_SECTION
    ch = [
        "Channel ID",
        "Sales Qty",
        "Revenue",
        "Sold Mfg (bridge)",
        "Sale-stage Pack (bridge)",
        "Direct Channel Sales Cost",
        "Direct Sales Margin",
        "Contribution Margin (var mfg+pack)",
        "Allocated Shared Fixed",
        "Fully Allocated Profit",
        "Unallocated Mfg (company note)",
        "Corporate OPEX (company — not per channel)",
        "Validation",
    ]
    for c, h in enumerate(ch, 1):
        ws.cell(row=s + 1, column=c, value=h)
    style_header(ws, s + 1, len(ch))
    ch_rows = []
    # Active Channel IDs only (Record Type=Channel), not Customers/Tax; supports >2 masters
    _ch_pick = (
        "IFERROR(INDEX('07_Trading Terms'!$B$4:$B$30,"
        "AGGREGATE(15,6,(ROW('07_Trading Terms'!$A$4:$A$30)-ROW('07_Trading Terms'!$A$4)+1)"
        "/(('07_Trading Terms'!$A$4:$A$30=\"Channel\")*('07_Trading Terms'!$E$4:$E$30=\"Active\")),{k})),\"\")"
    )
    for i in range(5):
        r = s + 2 + i
        link(ws, r, 1, f"={_ch_pick.format(k=i+1)}")
        ch_rows.append(r)
        calc(
            ws,
            r,
            2,
            f"=SUMIFS('18_Revenue Calc'!$G$4:$G${3+SALES_CAP},'18_Revenue Calc'!$C$4:$C${3+SALES_CAP},A{r},"
            f"'18_Revenue Calc'!$B$4:$B${3+SALES_CAP},$B$6,"
            f"'18_Revenue Calc'!$P$4:$P${3+SALES_CAP},\"OK\")",
        )
        calc(
            ws,
            r,
            3,
            f"=SUMIFS('18_Revenue Calc'!$O$4:$O${3+SALES_CAP},'18_Revenue Calc'!$C$4:$C${3+SALES_CAP},A{r},"
            f"'18_Revenue Calc'!$B$4:$B${3+SALES_CAP},$B$6,"
            f"'18_Revenue Calc'!$P$4:$P${3+SALES_CAP},\"OK\")",
        )
        calc(
            ws,
            r,
            4,
            f"=SUMIFS({bridge}!$N${bf}:$N${bl},{bridge}!$Q${bf}:$Q${bl},\"OK\","
            f"{bridge}!$K${bf}:$K${bl},A{r},{bridge}!$C${bf}:$C${bl},$B$6)",
        )
        calc(
            ws,
            r,
            5,
            f"=SUMIFS({bridge}!$O${bf}:$O${bl},{bridge}!$Q${bf}:$Q${bl},\"OK\","
            f"{bridge}!$K${bf}:$K${bl},A{r},{bridge}!$C${bf}:$C${bl},$B$6)",
        )
        calc(ws, r, 6, f"=IF(OR(NOT(ISNUMBER(D{r})),NOT(ISNUMBER(E{r}))),\"\",N(D{r})+N(E{r}))")
        calc(ws, r, 7, f"=IF(OR(NOT(ISNUMBER(C{r})),NOT(ISNUMBER(F{r}))),\"\",N(C{r})-N(F{r}))")
        calc(
            ws,
            r,
            8,
            f"=IF(OR(NOT(ISNUMBER(C{r})),NOT(ISNUMBER(E{r}))),\"\","
            f"N(C{r})-SUMIFS({bridge}!$W${bf}:$W${bl},{bridge}!$Q${bf}:$Q${bl},\"OK\","
            f"{bridge}!$K${bf}:$K${bl},A{r},{bridge}!$C${bf}:$C${bl},$B$6)-N(E{r}))",
        )
        calc(ws, r, 9, "=0")
        calc(ws, r, 10, f"=IF(NOT(ISNUMBER(H{r})),\"\",N(H{r})-N(I{r}))")
        calc(ws, r, 11, "0")
        calc(
            ws,
            r,
            12,
            f'=IF(OR(A{r}="",A{r}<>$A${s+2}),0,'
            f'N(\'24_OPEX Calc\'!F{opex.get("opex_first", 19)}))',
        )
        calc(
            ws,
            r,
            13,
            f'=IF(A{r}="","",IF($B$5="INVALID","INVALID",'
            f'IF(OR(NOT(ISNUMBER(C{r})),NOT(ISNUMBER(F{r}))),"INVALID","OK")))',
        )

    ch_recon = s + 2 + 5 + 1
    ch_first, ch_last = ch_rows[0], ch_rows[-1]
    meta(ws, ch_recon, 1, "Channel Revenue Σ vs Company (Analysis Month)")
    calc(ws, ch_recon, 2, f"=SUMIF(A{ch_first}:A{ch_last},\"<>\",C{ch_first}:C{ch_last})")
    calc(
        ws,
        ch_recon,
        3,
        f"=SUMIFS('18_Revenue Calc'!$O$4:$O${3+SALES_CAP},"
        f"'18_Revenue Calc'!$B$4:$B${3+SALES_CAP},$B$6,"
        f"'18_Revenue Calc'!$P$4:$P${3+SALES_CAP},\"OK\")",
    )
    calc(ws, ch_recon, 4, f'=IF(ABS(N(B{ch_recon})-N(C{ch_recon}))<=0.01,"PASS","FAIL")')
    meta(ws, ch_recon + 1, 1, "Channel Direct Cost Σ vs Bridge Direct (Analysis Month)")
    calc(ws, ch_recon + 1, 2, f"=SUMIF(A{ch_first}:A{ch_last},\"<>\",F{ch_first}:F{ch_last})")
    calc(
        ws,
        ch_recon + 1,
        3,
        f"=SUMIFS({bridge}!$P${bf}:$P${bl},{bridge}!$Q${bf}:$Q${bl},\"OK\","
        f"{bridge}!$C${bf}:$C${bl},$B$6)",
    )
    calc(ws, ch_recon + 1, 4, f'=IF(ABS(N(B{ch_recon+1})-N(C{ch_recon+1}))<=0.02,"PASS","FAIL")')
    bdir = cogs.get("bridge_direct_cell", "'23_COGS Calc'!B70")
    meta(ws, ch_recon + 2, 1, "Company COGS recon: Direct + Disposal + Unalloc FOH + Unabsorbed")
    calc(
        ws,
        ch_recon + 2,
        2,
        f"=N({bdir})+"
        f'N(XLOOKUP("Unsold FG disposal",\'23_COGS Calc\'!$A$800:$A$830,\'23_COGS Calc\'!$B$800:$B$830,0))+'
        f'N(XLOOKUP("Unallocated fixed manufacturing OH",\'23_COGS Calc\'!$A$800:$A$830,\'23_COGS Calc\'!$B$800:$B$830,0))+'
        f'N(XLOOKUP("Unabsorbed manufacturing cost (zero sellable)",\'23_COGS Calc\'!$A$800:$A$830,\'23_COGS Calc\'!$B$800:$B$830,0))',
    )
    calc(ws, ch_recon + 2, 3, '=N(XLOOKUP("Total COGS",\'23_COGS Calc\'!$A$800:$A$830,\'23_COGS Calc\'!$B$800:$B$830,0))')
    calc(ws, ch_recon + 2, 4, f'=IF(ABS(N(B{ch_recon+2})-N(C{ch_recon+2}))<=0.02,"PASS","FAIL")')

    # --- Table C Activity ---
    c_start = ch_recon + 4
    ws.cell(row=c_start, column=1, value="Table C — Activity / Event Profitability (all activities)").font = FONT_SECTION
    ah = [
        "Activity ID",
        "Revenue",
        "Sold Mfg (bridge)",
        "Sale Pack (bridge)",
        "Direct Sales Cost",
        "Contribution Margin",
        "Direct Activity Fixed (event OPEX)",
        "Activity Contribution after Direct Fixed",
        "Allocated Shared Fixed",
        "Fully Allocated Activity Profit",
        "Unallocated (explicit company)",
        "Validation",
    ]
    for c, h in enumerate(ah, 1):
        ws.cell(row=c_start + 1, column=c, value=h)
    style_header(ws, c_start + 1, len(ah))
    act_rows = []
    for i in range(5):
        r = c_start + 2 + i
        link(ws, r, 1, f"=IFERROR(INDEX('08_Activities'!$A$4:$A$20,{i+1}),\"\")")
        act_rows.append(r)
        calc(
            ws,
            r,
            2,
            f"=SUMIFS('18_Revenue Calc'!$O$4:$O${3+SALES_CAP},"
            f"'09_Sales Plan'!$D$4:$D${3+SALES_CAP},A{r},"
            f"'18_Revenue Calc'!$B$4:$B${3+SALES_CAP},$B$6,"
            f"'18_Revenue Calc'!$P$4:$P${3+SALES_CAP},\"OK\")",
        )
        calc(
            ws,
            r,
            3,
            f"=SUMIFS({bridge}!$N${bf}:$N${bl},{bridge}!$Q${bf}:$Q${bl},\"OK\","
            f"{bridge}!$J${bf}:$J${bl},A{r},{bridge}!$C${bf}:$C${bl},$B$6)",
        )
        calc(
            ws,
            r,
            4,
            f"=SUMIFS({bridge}!$O${bf}:$O${bl},{bridge}!$Q${bf}:$Q${bl},\"OK\","
            f"{bridge}!$J${bf}:$J${bl},A{r},{bridge}!$C${bf}:$C${bl},$B$6)",
        )
        calc(ws, r, 5, f"=IF(OR(NOT(ISNUMBER(C{r})),NOT(ISNUMBER(D{r}))),\"\",N(C{r})+N(D{r}))")
        calc(ws, r, 6, f"=IF(OR(NOT(ISNUMBER(B{r})),NOT(ISNUMBER(E{r}))),\"\",N(B{r})-N(E{r}))")
        calc(
            ws,
            r,
            7,
            f"=SUMIFS('24_OPEX Calc'!$K$5:$K$14,'13_OPEX Plan'!$E$4:$E$13,A{r},"
            f"'13_OPEX Plan'!$D$4:$D$13,$B$6,"
            f"'24_OPEX Calc'!$M$5:$M$14,\"OK\")",
        )
        calc(ws, r, 8, f"=IF(OR(NOT(ISNUMBER(F{r})),NOT(ISNUMBER(G{r}))),\"\",N(F{r})-N(G{r}))")
        calc(ws, r, 9, "=0")
        calc(ws, r, 10, f"=IF(NOT(ISNUMBER(H{r})),\"\",N(H{r})-N(I{r}))")
        calc(ws, r, 11, "0")
        calc(
            ws,
            r,
            12,
            f'=IF($B$5="INVALID","INVALID",IF(NOT(ISNUMBER(B{r})),"INVALID","OK"))',
        )

    act_recon = c_start + 2 + 5 + 1
    meta(ws, act_recon, 1, "Activity Revenue Σ vs Company (Analysis Month)")
    calc(ws, act_recon, 2, "=" + "+".join(f"N(B{r})" for r in act_rows))
    calc(
        ws,
        act_recon,
        3,
        f"=SUMIFS('18_Revenue Calc'!$O$4:$O${3+SALES_CAP},"
        f"'18_Revenue Calc'!$B$4:$B${3+SALES_CAP},$B$6,"
        f"'18_Revenue Calc'!$P$4:$P${3+SALES_CAP},\"OK\")",
    )
    calc(ws, act_recon, 4, f'=IF(ABS(N(B{act_recon})-N(C{act_recon}))<=0.01,"PASS","FAIL")')
    meta(ws, act_recon + 1, 1, "Activity Direct Cost Σ vs Bridge Direct (Analysis Month)")
    calc(ws, act_recon + 1, 2, "=" + "+".join(f"N(E{r})" for r in act_rows))
    calc(
        ws,
        act_recon + 1,
        3,
        f"=SUMIFS({bridge}!$P${bf}:$P${bl},{bridge}!$Q${bf}:$Q${bl},\"OK\","
        f"{bridge}!$C${bf}:$C${bl},$B$6)",
    )
    calc(ws, act_recon + 1, 4, f'=IF(ABS(N(B{act_recon+1})-N(C{act_recon+1}))<=0.02,"PASS","FAIL")')

    # --- Table D SKU ---
    d_start = act_recon + 3
    ws.cell(
        row=d_start,
        column=1,
        value="Table D — Selling SKU Profitability (Analysis Month; bridge Forecast UPC)",
    ).font = FONT_SECTION
    sh = [
        "SKU ID",
        "Qty Sold",
        "Forecast Revenue",
        "Sold Mfg (bridge)",
        "Sale Pack (bridge)",
        "Direct Sales Cost",
        "Direct Sales Margin",
        "Standard UPC (label only)",
        "Validation",
    ]
    for c, h in enumerate(sh, 1):
        ws.cell(row=d_start + 1, column=c, value=h)
    style_header(ws, d_start + 1, len(sh))
    sku_rows = []
    for i in range(7):
        r = d_start + 2 + i
        link(ws, r, 1, f"=IFERROR(INDEX('04_Products'!$A$37:$A$60,{i+1}),\"\")")
        sku_rows.append(r)
        calc(
            ws,
            r,
            2,
            f"=SUMIFS('18_Revenue Calc'!$G$4:$G${3+SALES_CAP},'18_Revenue Calc'!$D$4:$D${3+SALES_CAP},A{r},"
            f"'18_Revenue Calc'!$B$4:$B${3+SALES_CAP},$B$6,"
            f"'18_Revenue Calc'!$P$4:$P${3+SALES_CAP},\"OK\")",
        )
        calc(
            ws,
            r,
            3,
            f"=SUMIFS('18_Revenue Calc'!$O$4:$O${3+SALES_CAP},'18_Revenue Calc'!$D$4:$D${3+SALES_CAP},A{r},"
            f"'18_Revenue Calc'!$B$4:$B${3+SALES_CAP},$B$6,"
            f"'18_Revenue Calc'!$P$4:$P${3+SALES_CAP},\"OK\")",
        )
        calc(
            ws,
            r,
            4,
            f"=SUMIFS({bridge}!$N${bf}:$N${bl},{bridge}!$Q${bf}:$Q${bl},\"OK\","
            f"{bridge}!$D${bf}:$D${bl},A{r},{bridge}!$C${bf}:$C${bl},$B$6)",
        )
        calc(
            ws,
            r,
            5,
            f"=SUMIFS({bridge}!$O${bf}:$O${bl},{bridge}!$Q${bf}:$Q${bl},\"OK\","
            f"{bridge}!$D${bf}:$D${bl},A{r},{bridge}!$C${bf}:$C${bl},$B$6)",
        )
        calc(ws, r, 6, f"=IF(OR(NOT(ISNUMBER(D{r})),NOT(ISNUMBER(E{r}))),\"\",N(D{r})+N(E{r}))")
        calc(ws, r, 7, f"=IF(OR(NOT(ISNUMBER(C{r})),NOT(ISNUMBER(F{r}))),\"\",N(C{r})-N(F{r}))")
        calc(ws, r, 8, '="Standard UPC — see 22_UPC Calc (≠ forecast COGS)"')
        calc(
            ws,
            r,
            9,
            f'=IF($B$5="INVALID","INVALID",IF(OR(NOT(ISNUMBER(C{r})),NOT(ISNUMBER(F{r}))),"INVALID","OK"))',
        )

    sku_recon = d_start + 2 + 7 + 1
    meta(ws, sku_recon, 1, "SKU Direct Cost Σ vs Bridge Direct (Analysis Month)")
    calc(ws, sku_recon, 2, "=" + "+".join(f"N(F{r})" for r in sku_rows))
    calc(
        ws,
        sku_recon,
        3,
        f"=SUMIFS({bridge}!$P${bf}:$P${bl},{bridge}!$Q${bf}:$Q${bl},\"OK\","
        f"{bridge}!$C${bf}:$C${bl},$B$6)",
    )
    calc(ws, sku_recon, 4, f'=IF(ABS(N(B{sku_recon})-N(C{sku_recon}))<=0.02,"PASS","FAIL")')

    # Patch Profitability Validation: channel/activity/SKU recons + COGS analytical readiness
    ws["B5"] = (
        f'=IF(OR(B4="",B4="NOT READY",B4="INVALID"),"INVALID",'
        f'IF(OR({sold_recon}="FAIL",{pack_recon}="FAIL",N({inv_cnt})>0,'
        f'{cogs_ready}="INVALID"),'
        f'"INVALID",'
        f'IF(OR(D{ch_recon}="FAIL",D{ch_recon+1}="FAIL",D{act_recon}="FAIL",'
        f'D{act_recon+1}="FAIL",D{sku_recon}="FAIL"),"INVALID","OK")))'
    )
    ws["B5"].font = FONT_CALC

    meta(ws, sku_recon + 2, 1, "Cost behaviour notes (Stage 5A)")
    meta(
        ws,
        sku_recon + 2,
        2,
        "VC = DM+VOH+prod pack on sold+disposal + sale pack. "
        "Payroll treated FIXED within capacity (not variable). "
        "Fixed mfg OH = period allocated FOH + unalloc FOH. Fixed OPEX excl dep. "
        "Fixed base = Fixed payroll + Fixed mfg OH + Fixed OPEX. "
        "CM = Rev−VC; Direct sales margin ≠ CM; fully allocated profit is separate. "
        "BE N/A if CM≤0 or assumptions incomplete. Tables B/C/D sit below Table A (no overlap).",
    )
    meta(ws, sku_recon + 3, 1, "Layout register")
    meta(
        ws,
        sku_recon + 3,
        2,
        f"Table A rows 9-{8+len(MONTHS)}; Table B @{s}; Table C @{c_start}; Table D @{d_start}",
    )

    autosize(ws)

    # -------------------------------------------------------------------------
    # 33_Financial Ratios
    # -------------------------------------------------------------------------
    wr = wb.create_sheet("33_Financial Ratios")
    title(wr, "33_Financial Ratios — OUTPUT (liquidity / solvency / profitability KPIs)")
    wr["A2"] = (
        "Definitions documented per row. Invalid/zero denominator → N/A (never N()/IFERROR→0). "
        "Current vs noncurrent debt separated. DSCR = (CFO + Interest) / (Principal + Interest) "
        "so interest is not double-counted after NI. Maturity/liquidity: N/A or INCOMPLETE when contractual schedule insufficient. "
        "Status INVALID when FS not READY."
    )
    wr["A2"].font = FONT_SECTION
    meta(wr, 3, 1, "Ratio Status")
    calc(
        wr,
        3,
        2,
        '=IF(OR(\'32_Profitability\'!B5="INVALID",'
        'XLOOKUP("Overall Financial Readiness",\'36_Model Checks\'!$A$1:$A$500,'
        '\'36_Model Checks\'!$B$1:$B$500,"")="NOT READY"),"INVALID","OK")',
    )
    rh = ["Metric", "Month", "Value", "Numerator", "Denominator", "Definition / Source", "Status"]
    for c, h in enumerate(rh, 1):
        wr.cell(row=5, column=c, value=h)
    style_header(wr, 5, len(rh))

    rr = 6
    metrics = []
    for i, month in enumerate(MONTHS):
        col = get_column_letter(2 + i)
        # Gross / EBITDA / EBIT / Net margins
        for name, num_row, defn in (
            ("Gross Margin %", 6, "GP / Revenue (29)"),
            ("EBITDA Margin %", 11, "EBITDA / Revenue (29)"),
            ("EBIT Margin %", 10, "EBIT / Revenue (29)"),
            ("Net Margin %", 16, "NI / Revenue (29)"),
        ):
            inp(wr, rr, 1, name)
            inp(wr, rr, 2, month)
            calc(
                wr,
                rr,
                3,
                f'=IF(OR($B$3="INVALID",NOT(ISNUMBER(\'29_P&L\'!{col}4)),N(\'29_P&L\'!{col}4)=0),'
                f'"N/A",N(\'29_P&L\'!{col}{num_row})/N(\'29_P&L\'!{col}4))',
            )
            calc(wr, rr, 4, f"=N('29_P&L'!{col}{num_row})")
            calc(wr, rr, 5, f"=N('29_P&L'!{col}4)")
            meta(wr, rr, 6, defn)
            calc(wr, rr, 7, f'=IF(OR($B$3="INVALID",C{rr}="N/A",ISNUMBER(C{rr})),IF($B$3="INVALID","INVALID","OK"),"INVALID")')
            rr += 1
        # Current / Quick / Cash / WC — never N() incomplete current debt to 0
        _debt = f"'34_Funding Analysis'!N{6+i}"
        _cl = (
            f"(N('31_Balance Sheet'!{col}9)+N('31_Balance Sheet'!{col}11)+"
            f"IF(ISNUMBER({_debt}),{_debt},0))"
        )
        inp(wr, rr, 1, "Current Ratio")
        inp(wr, rr, 2, month)
        calc(
            wr,
            rr,
            3,
            f'=IF(OR($B$3="INVALID",{_debt}="INCOMPLETE"),"INCOMPLETE",'
            f'IF(OR(NOT(ISNUMBER(\'31_Balance Sheet\'!{col}9)),NOT(ISNUMBER({_debt})),{_cl}=0),"N/A",'
            f'(N(\'31_Balance Sheet\'!{col}4)+N(\'31_Balance Sheet\'!{col}5)+'
            f'N(\'31_Balance Sheet\'!{col}6))/{_cl}))',
        )
        meta(wr, rr, 6, "(Cash+AR+Inv)/(AP+Tax+Current Debt); INCOMPLETE debt propagates")
        calc(wr, rr, 7, f'=IF($B$3="INVALID","INVALID",IF(OR(C{rr}="N/A",C{rr}="INCOMPLETE",ISNUMBER(C{rr})),"OK","INVALID"))')
        rr += 1
        inp(wr, rr, 1, "Quick Ratio")
        inp(wr, rr, 2, month)
        calc(
            wr,
            rr,
            3,
            f'=IF(OR($B$3="INVALID",{_debt}="INCOMPLETE"),"INCOMPLETE",'
            f'IF(OR(NOT(ISNUMBER({_debt})),{_cl}=0),"N/A",'
            f'(N(\'31_Balance Sheet\'!{col}4)+N(\'31_Balance Sheet\'!{col}5))/{_cl}))',
        )
        meta(wr, rr, 6, "(Cash+AR)/CL; INCOMPLETE debt propagates (no N()->0)")
        calc(wr, rr, 7, f'=IF($B$3="INVALID","INVALID",IF(OR(C{rr}="N/A",C{rr}="INCOMPLETE",ISNUMBER(C{rr})),"OK","INVALID"))')
        rr += 1
        inp(wr, rr, 1, "Cash Ratio")
        inp(wr, rr, 2, month)
        calc(
            wr,
            rr,
            3,
            f'=IF(OR($B$3="INVALID",{_debt}="INCOMPLETE"),"INCOMPLETE",'
            f'IF(OR(NOT(ISNUMBER({_debt})),{_cl}=0),"N/A",'
            f'N(\'31_Balance Sheet\'!{col}4)/{_cl}))',
        )
        meta(wr, rr, 6, "Cash/CL; INCOMPLETE debt propagates (no N()->0)")
        calc(wr, rr, 7, f'=IF($B$3="INVALID","INVALID",IF(OR(C{rr}="N/A",C{rr}="INCOMPLETE",ISNUMBER(C{rr})),"OK","INVALID"))')
        rr += 1
        inp(wr, rr, 1, "Working Capital")
        inp(wr, rr, 2, month)
        calc(
            wr,
            rr,
            3,
            f'=IF(OR($B$3="INVALID",{_debt}="INCOMPLETE"),"INCOMPLETE",'
            f'IF(NOT(ISNUMBER({_debt})),"",'
            f'N(\'31_Balance Sheet\'!{col}4)+N(\'31_Balance Sheet\'!{col}5)+'
            f'N(\'31_Balance Sheet\'!{col}6)-N(\'31_Balance Sheet\'!{col}9)-'
            f'N(\'31_Balance Sheet\'!{col}11)-{_debt}))',
        )
        meta(wr, rr, 6, "CA - CL; propagate INCOMPLETE before arithmetic")
        calc(wr, rr, 7, f'=IF($B$3="INVALID","INVALID",IF(C{rr}="INCOMPLETE","INCOMPLETE","OK"))')
        rr += 1
        # D/E — N/A when equity ≤ 0 (nonpositive)
        inp(wr, rr, 1, "Debt / Equity")
        inp(wr, rr, 2, month)
        calc(
            wr,
            rr,
            3,
            f'=IF(OR($B$3="INVALID",NOT(ISNUMBER(\'31_Balance Sheet\'!{col}15)),'
            f'N(\'31_Balance Sheet\'!{col}15)<=0),"N/A",'
            f'N(\'31_Balance Sheet\'!{col}10)/N(\'31_Balance Sheet\'!{col}15))',
        )
        meta(wr, rr, 6, "Total Debt / Equity (31); N/A if equity≤0")
        calc(wr, rr, 7, f'=IF($B$3="INVALID","INVALID",IF(OR(C{rr}="N/A",ISNUMBER(C{rr})),"OK","INVALID"))')
        rr += 1
        # D/A
        inp(wr, rr, 1, "Debt / Assets")
        inp(wr, rr, 2, month)
        calc(
            wr,
            rr,
            3,
            f'=IF(OR($B$3="INVALID",'
            f'(N(\'31_Balance Sheet\'!{col}4)+N(\'31_Balance Sheet\'!{col}5)+'
            f'N(\'31_Balance Sheet\'!{col}6)+N(\'31_Balance Sheet\'!{col}7))=0),"N/A",'
            f'N(\'31_Balance Sheet\'!{col}10)/'
            f'(N(\'31_Balance Sheet\'!{col}4)+N(\'31_Balance Sheet\'!{col}5)+'
            f'N(\'31_Balance Sheet\'!{col}6)+N(\'31_Balance Sheet\'!{col}7)))',
        )
        meta(wr, rr, 6, "Total Debt / Total Assets (31)")
        calc(wr, rr, 7, f'=IF($B$3="INVALID","INVALID",IF(OR(C{rr}="N/A",ISNUMBER(C{rr})),"OK","INVALID"))')
        rr += 1
        # Interest coverage
        inp(wr, rr, 1, "Interest Coverage")
        inp(wr, rr, 2, month)
        calc(
            wr,
            rr,
            3,
            f'=IF(OR($B$3="INVALID",NOT(ISNUMBER(\'29_P&L\'!{col}12)),N(\'29_P&L\'!{col}12)=0),'
            f'"N/A",N(\'29_P&L\'!{col}10)/N(\'29_P&L\'!{col}12))',
        )
        meta(wr, rr, 6, "EBIT / Interest (29); N/A if interest=0")
        calc(wr, rr, 7, f'=IF($B$3="INVALID","INVALID",IF(OR(C{rr}="N/A",ISNUMBER(C{rr})),"OK","INVALID"))')
        rr += 1
        # DSCR — (CFO + Interest) / (Principal + Interest); CFO is after interest via NI
        inp(wr, rr, 1, "DSCR")
        inp(wr, rr, 2, month)
        calc(
            wr,
            rr,
            3,
            f'=IF(OR($B$3="INVALID",NOT(ISNUMBER(\'30_Cash Flow\'!{col}16)),'
            f'NOT(ISNUMBER(\'29_P&L\'!{col}12)),'
            f'(N(\'30_Cash Flow\'!{col}16)+N(\'29_P&L\'!{col}12))=0),"N/A",'
            f'(N(\'30_Cash Flow\'!{col}12)+N(\'29_P&L\'!{col}12))/'
            f'(N(\'30_Cash Flow\'!{col}16)+N(\'29_P&L\'!{col}12)))',
        )
        meta(wr, rr, 6, "(CFO+Interest)/(Principal+Interest); interest not double-counted")
        calc(wr, rr, 7, f'=IF($B$3="INVALID","INVALID",IF(OR(C{rr}="N/A",ISNUMBER(C{rr})),"OK","INVALID"))')
        rr += 1
        inp(wr, rr, 1, "Debt Maturity Completeness")
        inp(wr, rr, 2, month)
        calc(wr, rr, 3, '="INCOMPLETE — contractual principal schedule incomplete for validated maturity"')
        meta(wr, rr, 6, "Do not treat short-horizon residual as validated maturity")
        calc(wr, rr, 7, '="INCOMPLETE"')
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
        "Current debt = principal due within 12m from debt schedule; noncurrent = residual. "
        "Maturity exposure from scheduled principal — not a total-debt copy. "
        "Single-month runway labeled estimate."
    )
    wf["A2"].font = FONT_SECTION
    meta(wf, 3, 1, "Minimum Desired Cash")
    link(wf, 3, 2, "='01_Assumptions'!D27")
    meta(wf, 4, 1, "Funding Analysis Status")
    calc(
        wf,
        4,
        2,
        '=IF(OR(\'32_Profitability\'!B5="INVALID",\'33_Financial Ratios\'!B3="INVALID"),'
        '"INVALID","OK")',
    )

    fh = [
        "Month",
        "Opening Cash",
        "CFO",
        "CFI",
        "CFF",
        "Closing Cash",
        "Min Cash to Date",
        "Burn (if CFO<0)",
        "Runway Months (estimate)",
        "Working Capital",
        "Funding Shortfall",
        "Required Additional Funding",
        "Total Debt",
        "Current Debt",
        "Noncurrent Debt",
        "Scheduled Debt Service",
        "Maturity Exposure (sched principal)",
        "Production Sell-through KPI",
    ]
    for c, h in enumerate(fh, 1):
        wf.cell(row=5, column=c, value=h)
    style_header(wf, 5, len(fh))

    debt_first = debt.get("detail_first", 4)
    debt_last = debt.get("detail_last", 12)
    for i, month in enumerate(MONTHS):
        r = 6 + i
        col = get_column_letter(2 + i)
        link(wf, r, 1, f"={cal_cell(i)}")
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
        # Single-month runway estimate
        calc(
            wf,
            r,
            9,
            f'=IF(OR($B$4="INVALID",N(H{r})=0,NOT(ISNUMBER(F{r}))),"N/A (estimate)",'
            f'N(F{r})/N(H{r}))',
        )
        # WC = CA − CL including current portion of debt (P0-4)
        calc(
            wf,
            r,
            10,
            f'=IF(N{r}="INCOMPLETE","INCOMPLETE",'
            f"N('31_Balance Sheet'!{col}4)+N('31_Balance Sheet'!{col}5)+"
            f"N('31_Balance Sheet'!{col}6)-N('31_Balance Sheet'!{col}9)-"
            f"N('31_Balance Sheet'!{col}11)-N(N{r}))",
        )
        calc(wf, r, 11, f'=IF(A{r}="","",MAX(0,N($B$3)-N(F{r})))')
        calc(wf, r, 12, f"=N(K{r})")
        calc(wf, r, 13, f"=N('31_Balance Sheet'!{col}10)")
        # Current debt = FOLLOWING 12 months contractual principal (exclude current month).
        # Incomplete when active loans exist but horizon cannot cover a full 12m window.
        end_i = min(i + 12, len(MONTHS) - 1)
        remaining = len(MONTHS) - 1 - i  # months strictly after current
        incomplete = (
            f'OR($B$4="INVALID",A{r}="",'
            f'AND(COUNTIF(\'15F_Financing Plan\'!$M$4:$M$33,"Active")>0,{remaining}<12))'
        )
        if remaining <= 0:
            calc(wf, r, 14, f'=IF({incomplete},"INCOMPLETE",0)')
        else:
            calc(
                wf,
                r,
                14,
                f'=IF({incomplete},"INCOMPLETE",'
                f'IF(COUNTIF(\'15F_Financing Plan\'!$M$4:$M$33,"Active")=0,0,'
                f'SUMIFS(\'26_Debt Calc\'!$H${debt_first}:$H${debt_last},'
                f'\'26_Debt Calc\'!$B${debt_first}:$B${debt_last},">"&A{r},'
                f'\'26_Debt Calc\'!$B${debt_first}:$B${debt_last},"<="&{cal_cell(end_i)})))',
            )
        # After INCOMPLETE/ISNUMBER guards: subtract raw values (never N()→0 on text).
        calc(
            wf,
            r,
            15,
            f'=IF(OR(N{r}="INCOMPLETE",M{r}="INCOMPLETE"),"INCOMPLETE",'
            f'IF(OR(NOT(ISNUMBER(M{r})),NOT(ISNUMBER(N{r}))),"",MAX(0,M{r}-N{r})))',
        )
        # Scheduled debt service = principal CF + interest once (P&L) — no double interest
        calc(wf, r, 16, f"=N('30_Cash Flow'!{col}16)+N('29_P&L'!{col}12)")
        # Maturity exposure = scheduled principal this month (contractual); not a total-debt copy
        calc(
            wf,
            r,
            17,
            f"=SUMIFS('26_Debt Calc'!$H${debt_first}:$H${debt_last},"
            f"'26_Debt Calc'!$B${debt_first}:$B${debt_last},A{r})",
        )
        # Sell-through KPI = sold qty / (sold+disposal qty) from OpKey COGS Table A
        sf, sl = cogs.get("bridge_first", 4), cogs.get("bridge_last", 18)
        # Use sold/disposal qty columns on 23 Table A (D=sold qty, G=disposal qty)
        calc(
            wf,
            r,
            18,
            f'=IF(OR($B$4="INVALID",'
            f'(SUMIFS(\'23_COGS Calc\'!$D$4:$D$21,\'23_COGS Calc\'!$I$4:$I$21,"OK",'
            f'\'23_COGS Calc\'!$C$4:$C$21,A{r})+'
            f'SUMIFS(\'23_COGS Calc\'!$G$4:$G$21,\'23_COGS Calc\'!$I$4:$I$21,"OK",'
            f'\'23_COGS Calc\'!$C$4:$C$21,A{r}))=0),"N/A",'
            f'SUMIFS(\'23_COGS Calc\'!$D$4:$D$21,\'23_COGS Calc\'!$I$4:$I$21,"OK",'
            f'\'23_COGS Calc\'!$C$4:$C$21,A{r})/'
            f'(SUMIFS(\'23_COGS Calc\'!$D$4:$D$21,\'23_COGS Calc\'!$I$4:$I$21,"OK",'
            f'\'23_COGS Calc\'!$C$4:$C$21,A{r})+'
            f'SUMIFS(\'23_COGS Calc\'!$G$4:$G$21,\'23_COGS Calc\'!$I$4:$I$21,"OK",'
            f'\'23_COGS Calc\'!$C$4:$C$21,A{r})))',
        )

    # Summary block BELOW full-horizon monthly table (avoid overlap with rows 6..)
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
    autosize(wf)

    # -------------------------------------------------------------------------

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
            f"'10_Production Plan'!$H$4:$H${3+_g('PROD_CAP')},\"Active\")",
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


    return {
        "profitability": "32_Profitability",
        "ratios": "33_Financial Ratios",
        "funding": "34_Funding Analysis",
        "scenarios": "35_Scenarios",
        "scenario_engine": "35S_Scenario Engine",
    }
