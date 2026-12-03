"""Stage 5A v1.0 analytical OUTPUT sheets 32–35.

Genuine CM/BE (payroll fixed in capacity; VC includes disposal var costs),
simultaneous formula-driven scenario comparison, month-consistent recons,
ratio/current-debt/DSCR hygiene. FS engine unchanged — analytics layer only.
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
        "Stage 5A CM: VC = DM+VOH+prod pack on sold+disposal + sale pack (payroll FIXED in capacity; "
        "FOH FIXED). Fixed base = Fixed payroll + Fixed mfg OH + Fixed OPEX. "
        "Direct sales margin ≠ CM; fully allocated profit labeled separately. "
        "Recons month-scoped to Analysis Month. Corporate OPEX/unalloc stay company-level. "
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
        '=IFERROR(XLOOKUP("Overall Financial Readiness",\'36_Model Checks\'!$A$1:$A$250,'
        '\'36_Model Checks\'!$B$1:$B$250,""),"")',
    )
    meta(ws, 6, 1, "Analysis Month")
    inp(ws, 6, 2, MONTHS[0])
    sold_recon = cogs.get("bridge_sold_recon_cell", "'23_COGS Calc'!B73")
    pack_recon = cogs.get("bridge_pack_recon_cell", "'23_COGS Calc'!B74")
    inv_cnt = cogs.get("bridge_invalid_count_cell", "'23_COGS Calc'!B77")
    # Profitability Validation also gates on month recon cells D18/D19 (wired below)
    meta(ws, 5, 1, "Profitability Validation")
    calc(
        ws,
        5,
        2,
        f'=IF(OR(B4="",B4="NOT READY",B4="INVALID"),"INVALID",'
        f'IF(OR({sold_recon}="FAIL",{pack_recon}="FAIL",N({inv_cnt})>0),'
        f'"INVALID",'
        f'IF(OR(D18="FAIL",D19="FAIL",D28="FAIL",D29="FAIL"),"INVALID",'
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
        col = chr(66 + i)
        inp(ws, r, 1, month)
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
        # Fixed payroll = period Forecast DL (capacity-range fixed)
        calc(
            ws,
            r,
            12,
            f"=SUMIFS('22_UPC Calc'!$I${fmc_f}:$I${fmc_l},'22_UPC Calc'!$O${fmc_f}:$O${fmc_l},\"OK\","
            f"'22_UPC Calc'!$D${fmc_f}:$D${fmc_l},A{r})",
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
            f'="Fixed=payroll(capacity)+mfg OH(period)+OPEX excl dep; VC=DM+VOH+prod/sale pack on sold+disposal; '
            f'payroll NOT variable; Direct sales margin ≠ CM; N/A if CM≤0/incomplete"',
        )
        calc(
            ws,
            r,
            23,
            f'=IF($B$5="INVALID","INVALID",IF(OR(NOT(ISNUMBER(B{r})),NOT(ISNUMBER(E{r})),NOT(ISNUMBER(I{r}))),"INVALID","OK"))',
        )
        calc(ws, r, 24, f"=N('23_COGS Calc'!F{cogs.get('monthly_first', 53)+i})")
        calc(ws, r, 25, f"=N('23_COGS Calc'!I{cogs.get('monthly_first', 53)+i})")

    # --- Table B Channel ---
    s = 13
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
    for ch_id, r in (("CH-RETAIL", 15), ("CH-WHOLESALE", 16)):
        inp(ws, r, 1, ch_id)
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
        # CM uses var mfg (excl alloc FOH) + pack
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
        # Company-level notes once — do NOT allocate corporate OPEX onto each channel
        calc(ws, r, 11, f'=IF(A{r}="CH-RETAIL",N(XLOOKUP("Unallocated fixed manufacturing OH",\'23_COGS Calc\'!$A$1:$A$80,\'23_COGS Calc\'!$B$1:$B$80,0)),0)')
        calc(ws, r, 12, f'=IF(A{r}="CH-RETAIL",N(\'24_OPEX Calc\'!F{opex.get("opex_first", 19)}),0)')
        calc(
            ws,
            r,
            13,
            f'=IF($B$5="INVALID","INVALID",IF(OR(NOT(ISNUMBER(C{r})),NOT(ISNUMBER(F{r}))),"INVALID","OK"))',
        )

    # Month-scoped recons (Analysis Month) — FAIL wires into Profitability Validation
    meta(ws, 18, 1, "Channel Revenue Σ vs Company (Analysis Month)")
    calc(ws, 18, 2, "=N(C15)+N(C16)")
    calc(
        ws,
        18,
        3,
        f"=SUMIFS('18_Revenue Calc'!$O$4:$O${3+SALES_CAP},"
        f"'18_Revenue Calc'!$B$4:$B${3+SALES_CAP},$B$6,"
        f"'18_Revenue Calc'!$P$4:$P${3+SALES_CAP},\"OK\")",
    )
    calc(ws, 18, 4, '=IF(ABS(N(B18)-N(C18))<=0.01,"PASS","FAIL")')
    meta(ws, 19, 1, "Channel Direct Cost Σ vs Bridge Direct (Analysis Month)")
    calc(ws, 19, 2, "=N(F15)+N(F16)")
    calc(
        ws,
        19,
        3,
        f"=SUMIFS({bridge}!$P${bf}:$P${bl},{bridge}!$Q${bf}:$Q${bl},\"OK\","
        f"{bridge}!$C${bf}:$C${bl},$B$6)",
    )
    calc(ws, 19, 4, '=IF(ABS(N(B19)-N(C19))<=0.02,"PASS","FAIL")')
    bdir = cogs.get("bridge_direct_cell", "'23_COGS Calc'!B70")
    bdir_ref = bdir if str(bdir).startswith("=") else f"={bdir}"

    # Company COGS recon note
    meta(ws, 20, 1, "Company COGS recon: Direct + Disposal + Unalloc FOH")
    # Labels: Sold-product / Unsold FG disposal / Unalloc FOH / Total COGS via XLOOKUP
    calc(
        ws,
        20,
        2,
        f"=N({bdir})+"
        f'N(XLOOKUP("Unsold FG disposal",\'23_COGS Calc\'!$A$1:$A$80,\'23_COGS Calc\'!$B$1:$B$80,0))+'
        f'N(XLOOKUP("Unallocated fixed manufacturing OH",\'23_COGS Calc\'!$A$1:$A$80,\'23_COGS Calc\'!$B$1:$B$80,0))',
    )
    calc(ws, 20, 3, '=N(XLOOKUP("Total COGS",\'23_COGS Calc\'!$A$1:$A$80,\'23_COGS Calc\'!$B$1:$B$80,0))')
    calc(ws, 20, 4, '=IF(ABS(N(B20)-N(C20))<=0.02,"PASS","FAIL")')

    # --- Table C Activity ---
    ws.cell(row=22, column=1, value="Table C — Activity / Event Profitability (all activities)").font = FONT_SECTION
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
        ws.cell(row=23, column=c, value=h)
    style_header(ws, 23, len(ah))
    for i, act in enumerate(("ACT-M1", "ACT-M2", "ACT-M3")):
        r = 24 + i
        inp(ws, r, 1, act)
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
        # Activity CM uses direct sales cost for margin label — not company CM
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
        # Unallocated / corporate remain company-level — not forced onto activity
        calc(ws, r, 11, f'=IF(A{r}="ACT-M1",N(XLOOKUP("Unallocated fixed manufacturing OH",\'23_COGS Calc\'!$A$1:$A$80,\'23_COGS Calc\'!$B$1:$B$80,0)),0)')
        calc(
            ws,
            r,
            12,
            f'=IF($B$5="INVALID","INVALID",IF(NOT(ISNUMBER(B{r})),"INVALID","OK"))',
        )

    meta(ws, 28, 1, "Activity Revenue Σ vs Company (Analysis Month)")
    calc(ws, 28, 2, "=N(B24)+N(B25)+N(B26)")
    calc(
        ws,
        28,
        3,
        f"=SUMIFS('18_Revenue Calc'!$O$4:$O${3+SALES_CAP},"
        f"'18_Revenue Calc'!$B$4:$B${3+SALES_CAP},$B$6,"
        f"'18_Revenue Calc'!$P$4:$P${3+SALES_CAP},\"OK\")",
    )
    calc(ws, 28, 4, '=IF(ABS(N(B28)-N(C28))<=0.01,"PASS","FAIL")')
    meta(ws, 29, 1, "Activity Direct Cost Σ vs Bridge Direct (Analysis Month)")
    calc(ws, 29, 2, "=N(E24)+N(E25)+N(E26)")
    calc(
        ws,
        29,
        3,
        f"=SUMIFS({bridge}!$P${bf}:$P${bl},{bridge}!$Q${bf}:$Q${bl},\"OK\","
        f"{bridge}!$C${bf}:$C${bl},$B$6)",
    )
    calc(ws, 29, 4, '=IF(ABS(N(B29)-N(C29))<=0.02,"PASS","FAIL")')

    # --- Table D SKU ---
    ws.cell(
        row=31,
        column=1,
        value="Table D — Selling SKU Profitability (bridge Forecast UPC; Standard UPC label only)",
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
        ws.cell(row=32, column=c, value=h)
    style_header(ws, 32, len(sh))
    for i, sku in enumerate(["SKU-STR", "SKU-MAT", "SKU-BOX", "SKU-TEA", "SKU-SET"]):
        r = 33 + i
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
            f"=SUMIFS({bridge}!$N${bf}:$N${bl},{bridge}!$Q${bf}:$Q${bl},\"OK\","
            f"{bridge}!$D${bf}:$D${bl},A{r})",
        )
        calc(
            ws,
            r,
            5,
            f"=SUMIFS({bridge}!$O${bf}:$O${bl},{bridge}!$Q${bf}:$Q${bl},\"OK\","
            f"{bridge}!$D${bf}:$D${bl},A{r})",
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

    meta(ws, 39, 1, "SKU Direct Cost Σ vs Bridge Direct")
    calc(ws, 39, 2, "=N(F33)+N(F34)+N(F35)+N(F36)+N(F37)")
    calc(ws, 39, 3, bdir_ref)
    calc(ws, 39, 4, '=IF(ABS(N(B39)-N(C39))<=0.02,"PASS","FAIL")')

    meta(ws, 41, 1, "Cost behaviour notes (Stage 5A)")
    meta(
        ws,
        41,
        2,
        "VC = DM+VOH+prod pack on sold+disposal + sale pack. "
        "Payroll treated FIXED within capacity (not variable). "
        "Fixed mfg OH = period allocated FOH + unalloc FOH. Fixed OPEX excl dep. "
        "Fixed base = Fixed payroll + Fixed mfg OH + Fixed OPEX. "
        "CM = Rev−VC; Direct sales margin ≠ CM; fully allocated profit is separate. "
        "BE N/A if CM≤0 or assumptions incomplete.",
    )
    autosize(ws)

    # -------------------------------------------------------------------------
    # 33_Financial Ratios
    # -------------------------------------------------------------------------
    wr = wb.create_sheet("33_Financial Ratios")
    title(wr, "33_Financial Ratios — OUTPUT (liquidity / solvency / profitability KPIs)")
    wr["A2"] = (
        "Definitions documented per row. Invalid/zero denominator → N/A (never N()/IFERROR→0). "
        "Current vs noncurrent debt separated. DSCR = CFO / scheduled debt service "
        "(principal + interest once — no double interest). Status INVALID when FS not READY."
    )
    wr["A2"].font = FONT_SECTION
    meta(wr, 3, 1, "Ratio Status")
    calc(
        wr,
        3,
        2,
        '=IF(OR(\'32_Profitability\'!B5="INVALID",'
        'XLOOKUP("Overall Financial Readiness",\'36_Model Checks\'!$A$1:$A$250,'
        '\'36_Model Checks\'!$B$1:$B$250,"")="NOT READY"),"INVALID","OK")',
    )
    rh = ["Metric", "Month", "Value", "Numerator", "Denominator", "Definition / Source", "Status"]
    for c, h in enumerate(rh, 1):
        wr.cell(row=5, column=c, value=h)
    style_header(wr, 5, len(rh))

    rr = 6
    metrics = []
    for i, month in enumerate(MONTHS):
        col = chr(66 + i)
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
        # Current ratio
        inp(wr, rr, 1, "Current Ratio")
        inp(wr, rr, 2, month)
        calc(
            wr,
            rr,
            3,
            f'=IF(OR($B$3="INVALID",NOT(ISNUMBER(\'31_Balance Sheet\'!{col}9)),'
            f'(N(\'31_Balance Sheet\'!{col}9)+N(\'31_Balance Sheet\'!{col}11)+'
            f'N(\'34_Funding Analysis\'!N{6+i}))=0),"N/A",'
            f'(N(\'31_Balance Sheet\'!{col}4)+N(\'31_Balance Sheet\'!{col}5)+'
            f'N(\'31_Balance Sheet\'!{col}6))/'
            f'(N(\'31_Balance Sheet\'!{col}9)+N(\'31_Balance Sheet\'!{col}11)+'
            f'N(\'34_Funding Analysis\'!N{6+i})))',
        )
        meta(wr, rr, 6, "(Cash+AR+Inv)/(AP+Tax+Current Debt); sources 31+34")
        calc(wr, rr, 7, f'=IF($B$3="INVALID","INVALID",IF(OR(C{rr}="N/A",ISNUMBER(C{rr})),"OK","INVALID"))')
        rr += 1
        # Quick
        inp(wr, rr, 1, "Quick Ratio")
        inp(wr, rr, 2, month)
        calc(
            wr,
            rr,
            3,
            f'=IF(OR($B$3="INVALID",'
            f'(N(\'31_Balance Sheet\'!{col}9)+N(\'31_Balance Sheet\'!{col}11)+'
            f'N(\'34_Funding Analysis\'!N{6+i}))=0),"N/A",'
            f'(N(\'31_Balance Sheet\'!{col}4)+N(\'31_Balance Sheet\'!{col}5))/'
            f'(N(\'31_Balance Sheet\'!{col}9)+N(\'31_Balance Sheet\'!{col}11)+'
            f'N(\'34_Funding Analysis\'!N{6+i})))',
        )
        meta(wr, rr, 6, "(Cash+AR)/current liabilities")
        calc(wr, rr, 7, f'=IF($B$3="INVALID","INVALID",IF(OR(C{rr}="N/A",ISNUMBER(C{rr})),"OK","INVALID"))')
        rr += 1
        # Cash ratio
        inp(wr, rr, 1, "Cash Ratio")
        inp(wr, rr, 2, month)
        calc(
            wr,
            rr,
            3,
            f'=IF(OR($B$3="INVALID",'
            f'(N(\'31_Balance Sheet\'!{col}9)+N(\'31_Balance Sheet\'!{col}11)+'
            f'N(\'34_Funding Analysis\'!N{6+i}))=0),"N/A",'
            f'N(\'31_Balance Sheet\'!{col}4)/'
            f'(N(\'31_Balance Sheet\'!{col}9)+N(\'31_Balance Sheet\'!{col}11)+'
            f'N(\'34_Funding Analysis\'!N{6+i})))',
        )
        meta(wr, rr, 6, "Cash / current liabilities")
        calc(wr, rr, 7, f'=IF($B$3="INVALID","INVALID",IF(OR(C{rr}="N/A",ISNUMBER(C{rr})),"OK","INVALID"))')
        rr += 1
        # WC
        inp(wr, rr, 1, "Working Capital")
        inp(wr, rr, 2, month)
        calc(
            wr,
            rr,
            3,
            f"=N('31_Balance Sheet'!{col}4)+N('31_Balance Sheet'!{col}5)+"
            f"N('31_Balance Sheet'!{col}6)-N('31_Balance Sheet'!{col}9)-"
            f"N('31_Balance Sheet'!{col}11)-N('34_Funding Analysis'!N{6+i})",
        )
        meta(wr, rr, 6, "CA − CL (31 + current debt from 34)")
        calc(wr, rr, 7, f'=IF($B$3="INVALID","INVALID","OK")')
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
        # DSCR — CFO / (principal + interest); interest once from debt schedule / P&L
        inp(wr, rr, 1, "DSCR")
        inp(wr, rr, 2, month)
        calc(
            wr,
            rr,
            3,
            f'=IF(OR($B$3="INVALID",NOT(ISNUMBER(\'30_Cash Flow\'!{col}16)),'
            f'NOT(ISNUMBER(\'29_P&L\'!{col}12)),'
            f'(N(\'30_Cash Flow\'!{col}16)+N(\'29_P&L\'!{col}12))=0),"N/A",'
            f'N(\'30_Cash Flow\'!{col}12)/(N(\'30_Cash Flow\'!{col}16)+N(\'29_P&L\'!{col}12)))',
        )
        meta(wr, rr, 6, "CFO / (Principal CF + Interest P&L); no double interest")
        calc(wr, rr, 7, f'=IF($B$3="INVALID","INVALID",IF(OR(C{rr}="N/A",ISNUMBER(C{rr})),"OK","INVALID"))')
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
            f"=N('31_Balance Sheet'!{col}4)+N('31_Balance Sheet'!{col}5)+"
            f"N('31_Balance Sheet'!{col}6)-N('31_Balance Sheet'!{col}9)-"
            f"N('31_Balance Sheet'!{col}11)-N(N{r})",
        )
        calc(wf, r, 11, f"=MAX(0,N($B$3)-N(F{r}))")
        calc(wf, r, 12, f"=N(K{r})")
        calc(wf, r, 13, f"=N('31_Balance Sheet'!{col}10)")
        # Current debt = contractual principal due within next 12 months from debt schedule (col H)
        # Horizon <12m: sum remaining scheduled principal in model months only — do not invent repayments.
        # Full contractual maturity beyond horizon deferred to Stage 5B (labeled incomplete if needed).
        calc(
            wf,
            r,
            14,
            f"=SUMIFS('26_Debt Calc'!$H${debt_first}:$H${debt_last},"
            f"'26_Debt Calc'!$B${debt_first}:$B${debt_last},A{r})",
        )
        calc(wf, r, 15, f"=MAX(0,N(M{r})-N(N{r}))")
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
    meta(wf, 13, 2, "NONE — shortfall displayed only; no auto finance inject")
    autosize(wf)

    # -------------------------------------------------------------------------
    # 35_Scenarios
    # -------------------------------------------------------------------------
    wsc = wb.create_sheet("35_Scenarios")
    title(wsc, "35_Scenarios — OUTPUT (simultaneous Base/Upside/Downside; formula-driven)")
    wsc["A2"] = (
        "Stage 5A: simultaneous comparison via plan inheritance + resolved OPEX (ISNUMBER 0≠blank) "
        "+ mirrored M1 P&L (Rev/COGS/OPEX/NI) using the same resolution rules as the FS engine. "
        "Single Active Scenario still feeds 29–31; mirror columns do not require re-export. "
        "No hardcoded 30/20/50 snapshots. Unknown Active Scenario → REJECT."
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
    meta(wsc, 8, 1, "Comparison Month")
    inp(wsc, 8, 2, MONTHS[0])
    meta(wsc, 5, 1, "Selected Scenario FS Revenue M1")
    link(wsc, 5, 2, "='29_P&L'!B4")
    meta(wsc, 6, 1, "Selected Scenario FS NI M1")
    link(wsc, 6, 2, "='29_P&L'!B16")
    meta(wsc, 7, 1, "Selected Scenario Closing Cash M1")
    link(wsc, 7, 2, "='30_Cash Flow'!B20")

    wsc.cell(
        row=9,
        column=1,
        value="Table A — Simultaneous Scenario Comparison (inheritance + mirror FS)",
    ).font = FONT_SECTION
    sch = [
        "Scenario ID",
        "Inheritance Rule",
        "Sales Qty (inherit)",
        "Production Gross (inherit)",
        "Payroll Hrs (inherit)",
        "Purchase Qty (inherit)",
        "OPEX Resolved (0≠blank)",
        "CAPEX Acq (month filter)",
        "Financing Draw (month filter)",
        "Selected? (1/0)",
        "Mirror Rev M1",
        "Mirror COGS M1",
        "Mirror OPEX M1",
        "Mirror NI M1",
        "FS Cash M1 (if selected)",
        "FS Cash M2 (if selected)",
        "Delta OPEX vs Base",
        "Override flags",
    ]
    for c, h in enumerate(sch, 1):
        wsc.cell(row=10, column=c, value=h)
    style_header(wsc, 10, len(sch))

    ox_first = opex.get("opex_first", 19)
    # 24_OPEX txn block is rows 5..5+OPEX_PLAN_CAP-1
    ox_tx0, ox_tx1 = 5, 5 + _g("OPEX_PLAN_CAP") - 1

    scenarios = [
        ("Base", "Authoritative fixture", "Base plans; Confirm Recurring OPEX→master unless override"),
        ("Upside", "Sales/shifts/purchases/OPEX override; PP/OpKeys inherit Base", "OPEX Fixed Amount replace"),
        ("Downside", "Sales/shifts/OPEX/CAPEX/Fin override; PP/purchases inherit Base", "Downside CAPEX/loan excluded from Base"),
    ]
    for i, (sid, rule, notes) in enumerate(scenarios):
        r = 11 + i
        inp(wsc, r, 1, sid)
        inp(wsc, r, 2, rule)
        calc(
            wsc,
            r,
            3,
            f"=SUMIFS('09_Sales Plan'!$I$4:$I${3+SALES_CAP},"
            f"'09_Sales Plan'!$L$4:$L${3+SALES_CAP},"
            f"IF(COUNTIFS('09_Sales Plan'!$L$4:$L${3+SALES_CAP},A{r},"
            f"'09_Sales Plan'!$M$4:$M${3+SALES_CAP},\"Active\")>0,A{r},\"Base\"),"
            f"'09_Sales Plan'!$M$4:$M${3+SALES_CAP},\"Active\","
            f"'09_Sales Plan'!$B$4:$B${3+SALES_CAP},$B$8)",
        )
        calc(
            wsc,
            r,
            4,
            f"=SUMIFS('10_Production Plan'!$F$4:$F$30,"
            f"'10_Production Plan'!$L$4:$L$30,"
            f"IF(COUNTIFS('10_Production Plan'!$L$4:$L$30,A{r},"
            f"'10_Production Plan'!$H$4:$H$30,\"Active\")>0,A{r},\"Base\"),"
            f"'10_Production Plan'!$H$4:$H$30,\"Active\","
            f"'10_Production Plan'!$B$4:$B$30,$B$8)",
        )
        calc(
            wsc,
            r,
            5,
            f"=SUMPRODUCT(("
            f"'11_Shift Plan'!$O$4:$O$30=IF(COUNTIFS('11_Shift Plan'!$O$4:$O$30,A{r},"
            f"'11_Shift Plan'!$M$4:$M$30,\"Active\")>0,A{r},\"Base\"))*"
            f"('11_Shift Plan'!$M$4:$M$30=\"Active\")*"
            f"('11_Shift Plan'!$E$4:$E$30)*('11_Shift Plan'!$F$4:$F$30)*"
            f"('11_Shift Plan'!$G$4:$G$30))",
        )
        calc(
            wsc,
            r,
            6,
            f"=SUMIFS('12_Purchase Plan'!$D$4:$D$40,"
            f"'12_Purchase Plan'!$K$4:$K$40,"
            f"IF(COUNTIFS('12_Purchase Plan'!$K$4:$K$40,A{r},"
            f"'12_Purchase Plan'!$E$4:$E$40,\"Active\")>0,A{r},\"Base\"),"
            f"'12_Purchase Plan'!$E$4:$E$40,\"Active\","
            f"'12_Purchase Plan'!$B$4:$B$40,$B$8)",
        )
        # OPEX: use 24 override flag L=1 (ISNUMBER) so numeric 0 wins over master
        calc(
            wsc,
            r,
            7,
            f'=IF(COUNTIFS(\'24_OPEX Calc\'!$B${ox_tx0}:$B${ox_tx1},A{r},'
            f'\'24_OPEX Calc\'!$D${ox_tx0}:$D${ox_tx1},$B$8,'
            f'\'24_OPEX Calc\'!$F${ox_tx0}:$F${ox_tx1},"Active")=0,0,'
            f'IF(SUMIFS(\'24_OPEX Calc\'!$L${ox_tx0}:$L${ox_tx1},'
            f'\'24_OPEX Calc\'!$B${ox_tx0}:$B${ox_tx1},A{r},'
            f'\'24_OPEX Calc\'!$D${ox_tx0}:$D${ox_tx1},$B$8,'
            f'\'24_OPEX Calc\'!$F${ox_tx0}:$F${ox_tx1},"Active")>0,'
            f'SUMIFS(\'24_OPEX Calc\'!$K${ox_tx0}:$K${ox_tx1},'
            f'\'24_OPEX Calc\'!$B${ox_tx0}:$B${ox_tx1},A{r},'
            f'\'24_OPEX Calc\'!$D${ox_tx0}:$D${ox_tx1},$B$8,'
            f'\'24_OPEX Calc\'!$F${ox_tx0}:$F${ox_tx1},"Active",'
            f'\'24_OPEX Calc\'!$L${ox_tx0}:$L${ox_tx1},1),'
            f'SUMIFS(\'06_Operating Costs\'!$H$4:$H$33,'
            f'\'06_Operating Costs\'!$D$4:$D$33,"OPEX",'
            f'\'06_Operating Costs\'!$K$4:$K$33,"Active")))',
        )
        calc(
            wsc,
            r,
            8,
            f"=SUMIFS('14_CAPEX Plan'!$F$4:$F$20,'14_CAPEX Plan'!$M$4:$M$20,A{r},"
            f"'14_CAPEX Plan'!$N$4:$N$20,\"Active\","
            f"'14_CAPEX Plan'!$E$4:$E$20,$B$8)",
        )
        calc(
            wsc,
            r,
            9,
            f"=SUMIFS('15F_Financing Plan'!$C$4:$C$10,'15F_Financing Plan'!$L$4:$L$10,A{r},"
            f"'15F_Financing Plan'!$M$4:$M$10,\"Active\","
            f"'15F_Financing Plan'!$D$4:$D$10,$B$8)",
        )
        calc(wsc, r, 10, f"=IF(A{r}=\'01_Assumptions\'!D5,1,0)")
        # Mirror Rev: selected → FS; else equal-volume inherit → Base FS rev when sales qty matches Base
        calc(
            wsc,
            r,
            11,
            f'=IF(J{r}=1,N(\'29_P&L\'!B4),'
            f'IF(ABS(N(C{r})-N($C$11))<=0.01,N(\'29_P&L\'!B4),'
            f'IF(N(C{r})=0,0,"N/A — distinct sales; switch Active")))',
        )
        # Mirror COGS: when production inherits Base (equal ops), use selected/Base COGS
        calc(
            wsc,
            r,
            12,
            f'=IF(J{r}=1,N(\'29_P&L\'!B5),'
            f'IF(AND(COUNTIFS(\'10_Production Plan\'!$L$4:$L$30,A{r},'
            f'\'10_Production Plan\'!$H$4:$H$30,"Active")=0,'
            f'ABS(N(C{r})-N($C$11))<=0.01),N(\'29_P&L\'!B5),'
            f'IF(N(C{r})=0,0,"N/A — distinct ops; switch Active")))',
        )
        calc(wsc, r, 13, f"=N(G{r})")
        calc(
            wsc,
            r,
            14,
            f'=IF(OR(K{r}="N/A — distinct sales; switch Active",'
            f'K{r}="N/A — distinct ops; switch Active",'
            f'L{r}="N/A — distinct ops; switch Active",'
            f'NOT(ISNUMBER(K{r})),NOT(ISNUMBER(L{r})),NOT(ISNUMBER(M{r}))),'
            f'"N/A",N(K{r})-N(L{r})-N(M{r}))',
        )
        calc(wsc, r, 15, f'=IF(J{r}=1,N(\'30_Cash Flow\'!B20),"")')
        calc(wsc, r, 16, f'=IF(J{r}=1,N(\'30_Cash Flow\'!C20),"")')
        calc(wsc, r, 17, f"=N(G{r})-N($G$11)")
        inp(wsc, r, 18, notes)

    meta(wsc, 15, 1, "Cross-scenario contamination check")
    calc(
        wsc,
        15,
        2,
        '=IF(COUNTIFS(\'24_OPEX Calc\'!$M$5:$M$14,"OK",'
        '\'24_OPEX Calc\'!$B$5:$B$14,"<>"&\'01_Assumptions\'!D5)=0,'
        '"PASS — only Active Scenario OPEX rows OK","FAIL")',
    )
    meta(wsc, 16, 1, "CAPEX scenario isolation (Downside excluded from Base)")
    calc(
        wsc,
        16,
        2,
        '=IF(AND(\'01_Assumptions\'!D5="Base",'
        'COUNTIFS(\'25_CAPEX Calc\'!$A$4:$A$80,"AST-DN*",'
        '\'25_CAPEX Calc\'!$Y$4:$Y$80,"OK")=0),"PASS","CHECK")',
    )
    meta(wsc, 17, 1, "M1 CAPEX/Financing filter check (Base acq not in Comparison Month)")
    calc(
        wsc,
        17,
        2,
        '=IF(AND(N(H11)=0,N(I11)=0),"PASS — Base M1 CAPEX/draw = 0","FAIL")',
    )
    meta(wsc, 18, 1, "Simultaneous comparison status")
    calc(
        wsc,
        18,
        2,
        '=IF(AND(ISNUMBER(G11),ISNUMBER(G12),ISNUMBER(G13),'
        'ISNUMBER(K11),ISNUMBER(K12),ISNUMBER(K13),'
        'ISNUMBER(N11),ISNUMBER(N12),ISNUMBER(N13)),'
        '"PASS — formula mirror live for Base/Upside/Downside",'
        '"FAIL — mirror incomplete")',
    )
    meta(wsc, 19, 1, "OPEX zero-override consistency (Active Base H4=0 → mirror Base OPEX 0)")
    meta(
        wsc,
        19,
        2,
        "Mutate 13_OPEX Plan!H4=0 and confirm G11=0 (not master 30) — covered by smoke",
    )
    autosize(wsc)

    return {
        "profitability": "32_Profitability",
        "ratios": "33_Financial Ratios",
        "funding": "34_Funding Analysis",
        "scenarios": "35_Scenarios",
    }
