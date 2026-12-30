from calc_fin import *
from core import R0

OPS_T = ["rev", "exp", "pc", "qty", "pu", "dc", "rdm", "mrq", "inv", "pay", "oh", "mcogs"]
FIN_T = ["ac", "oxc", "rox", "lc", "lsc", "debt", "ownc", "tajc", "icfc", "oidc", "woc", "wc", "tx"]
STD_T = ["pa", "muc", "wa", "sl", "rvc", "rlc", "cc", "ruc", "occ", "soh", "pkc", "supc", "scc", "ssku", "cpc"]
# structural failures that also block the forecast
STRUCT_T = ["txc_c", "pa", "wa", "rvc", "occ", "soh", "cpc"]


WINDOW = 500
CORE = ("sales", "prod", "shift", "purch", "oxp")


def beyond(S, e):
    """Number of rows holding an entry below the table. The row count runs only when something is there."""
    cols = [c.L for c in S.cols if c.kind == "I"]
    sh = f"'{S.sheet}'!"
    area = lambda a, z: f"{sh}$B${a}:${S.cols[-1].L}${z}"
    rows = lambda a, z: "SUMPRODUCT(--((" + "+".join(f'({sh}${c}${a}:${c}${z}<>"")' for c in cols) + ")>0))"
    w = e + WINDOW - 1
    near = f"IF(COUNTA({area(e, w)})=0,0,MAX(1,{rows(e, w)}))"
    far = f"IF(COUNTA({area(w + 1, 1048576)})=0,0,MAX(1,{rows(w + 1, 1048576)}))"
    return f"{near}+{far}"


def build_checks(m):
    data = [k for k, t in m.T.items() if t.cls == "DATA" and "bad" in t.col]

    # ---------------- coverage
    cov = []
    for t in m.T.values():
        if t.cls != "CALC" or not t.src or t.src == "cal":
            continue
        k = t.src
        S = m.T[t.src]
        if S.cls != "DATA":
            continue
        fam = dict(FAMILIES)
        if k in fam:
            cond = f'({{{k}.st}}="Active")*({{{k}.scen}}=Scn_{k})'
        elif t.key in ("pa", "wa", "rvc", "cpc", "occ"):
            cond = f'({{{k}.st}}="Active")*((({{{k}.scen}}="Base")+({{{k}.scen}}=Ctl_Scen))>0)'
        elif t.key == "oic":
            cond = '({oinv.id}<>"")*({oinv.scen}=Ctl_OInv)'
        elif t.key in ("lsc", "catx"):
            continue
        elif t.key in ("rlc", "sl"):
            cond = f'({{{k}.st}}="Active")*({{{k}.scope}}=1)'
        elif t.key in ("muc", "supc", "ssku", "soh"):
            cond = f'({{{k}.id}}<>"")'
        else:
            cond = f'({{{k}.st}}="Active")'
        fields = ["id"] + [c for c in ("scen", "m", "pool", "prd", "sku", "mat", "chn", "lab", "ses") if c in t.col and c in S.col and not (k in ("asset", "loan") and c == "m") and not (k == "purch" and c == "sup")]
        if k == "purch":
            pass
        diff = "+".join(f"({{{k}.{c}}}<>{{{t.key}.{c}}})" for c in fields)
        cov.append((f"COV-{len(cov)+1:02d}", S.sheet, t.sheet, " + ".join(S.col[c].hdr for c in fields), k, f"=SUMPRODUCT({cond}*((({diff}))>0))"))
    extra = [("Sales Quantity Expansion", "Product Quantity Calc", "Scenario + Month + Supply Pool + Product", "exp", '=COUNTIFS({exp.okr},0)+SUMPRODUCT(({exp.g}<>{exp.kg})*({exp.okr}>0))'),
             ("Production Calc", "Product Quantity Calc", "Scenario + Month + Supply Pool + Product", "pc", '=COUNTIFS({pc.okr},0)+SUMPRODUCT(({pc.g}<>{pc.kg})*({pc.okr}>0))'),
             ("Product Quantity Calc", "Forecast UPC", "Operational Key ID + Month + Supply Pool + Product", "qty", '=SUMPRODUCT((({qty.id}<>{fupc.id})+({qty.i}<>{fupc.i})+({qty.pool}<>{fupc.pool})+({qty.prd}<>{fupc.prd})>0)*1)'),
             ("Forecast UPC", "Product COGS Calc", "Operational Key ID + Month + Supply Pool + Product", "fupc", '=SUMPRODUCT((({pcogs.id}<>{fupc.id})+({pcogs.i}<>{fupc.i})+({pcogs.pool}<>{fupc.pool})+({pcogs.prd}<>{fupc.prd})>0)*1)'),
             ("Revenue Calc", "Sales Margin Calc", "Sales Plan ID + Month + SKU", "rev", '=SUMPRODUCT((({rev.id}<>{sm.id})+({rev.i}<>{sm.i})+({rev.sku}<>{sm.sku})>0)*1)')]
    for a, c, g, k, f in extra:
        cov.append((f"COV-{len(cov)+1:02d}", a, c, g, k, f))
    for k in ("asm", "ob", "cat", "unit", "terms", "tax", "sup", "chn", "cust", "rm", "lab", "sa", "act", "pool", "ses", "sched", "ovr", "obo"):
        cov.append((f"COV-{len(cov)+1:02d}", m.T[k].sheet, "(read directly)", m.T[k].pk, k, 0))
    b = calc(m, "cov", "Coverage Check", "Confirms that every in-scope record reaches its calculation with the same identity and granularity.", "One coverage relationship", "Coverage ID", len(cov))
    b.s("id", "Coverage ID", "ID").s("src", "Source Sheet", w=26, link=True).s("dst", "Calculation Sheet", w=26, link=True).s("g", "Identity Compared", w=50)
    b.grp("Coverage").s("cap", "CALC Capacity", "count").l("over", "Records Beyond Capacity", None, "count").l("mm", "Mismatched Records", None, "count")
    b.c("val", "Status", 'IF({over}>0,"CAPACITY EXCEEDED",IF({mm}>0,"MISMATCH","OK"))', "status").c("bad", "Failure Flag", 'IF({val}="OK",0,1)', "0/1")
    T = b.done()
    for cid, a, c, g, k, f in cov:
        S = m.T[k]
        e = R0 + S.cap
        over = "=" + beyond(S, e) if S.cls == "DATA" else 0
        capn = S.cap
        if k == "exp":
            over, capn = f"=MAX(0,{{pc.run#{cap('prod')-1}}}+{{exp.run#{cap('sales')*S4-1}}}-{cap('opk')})", cap("opk")
        T.rows.append({"id": cid, "src": a, "dst": c, "g": g, "cap": capn, "over": over, "mm": f})
        if f == 0:
            T.cells[(len(T.rows) - 1, "mm")] = ("S", "int")
        if over == 0:
            T.cells[(len(T.rows) - 1, "over")] = ("S", "int")

    # ---------------- checks
    C = []

    def add(cid, cat, desc, dom, f, src, fix, sev="CRITICAL", need=""):
        C.append(dict(id=cid, cat=cat, d=desc, dom=dom, sev=sev, f="=" + f, need=need, src=m.T[src].sheet if src in m.T else {"fund": "Funding Analysis", "chp": "Channel Profitability"}[src], fix=fix))
    scoped = [k for k in data if "scope" in m.T[k].col]
    tagged = [k for k in data if "scen" in m.T[k].col]
    dsc = lambda k, v: f'COUNTIFS({{{k}.ds}},"{v}",{{{k}.scope}},1)' if k in scoped else f'COUNTIF({{{k}.ds}},"{v}")'
    add("CHK-ASM", "Input", "All required assumptions are entered, valid and confirmed", "Global", "SUM({ctl.bad})", "ctl", "Complete the Assumptions sheet")
    add("CHK-COV", "Coverage", "Every record is covered at the same identity and granularity", "Global", "SUM({cov.bad})", "cov", "Resolve the failing Coverage Check rows")
    add("CHK-DATA", "Input", "No duplicate IDs, invalid references or missing inputs in global records or records used by the selected scenario", "Global", "+".join(f"SUM({{{k}.bad}})" for k in data), "mat", "Filter Validation on DATA sheets")
    add("CHK-SCN", "Input", "Every scenario-tagged row uses a known scenario", "Global", "+".join(f'SUMPRODUCT(({{{k}.{"a" if k == "ovr" else "id"}}}<>"")' + ('*({pool.scen}<>"")' if k == "pool" else "") + f'*(COUNTIFS({{cat.cat}},"Scenario",{{cat.v}},{{{k}.scen}})=0))' for k in tagged), "scn", "Use a scenario from Category Master")
    add("CHK-DEMO", "Input", "No DEMO-labelled records in a production workbook", "Global", 'IF(Ctl_Mode="DEMO",0,' + "+".join(dsc(k, "DEMO") for k in DS_ALL) + ")", "mat", "Replace DEMO records")
    add("CHK-TBD", "Input", "No master records left with Data Status TBD", "Global", "+".join(dsc(k, "TBD") for k in DS_ALL), "mat", "Confirm or estimate the flagged records")
    used = "+".join(f'SUMIF({{scn.fam}},"{dict(FAMILIES)[k]}",{{scn.use}})' for k in CORE)
    add("CHK-PLAN", "Input", "Operating plans hold activity, or an empty plan is confirmed as zero activity", "Planning", f'IF(Ctl_Zero="{ZERO}",IF({used}>0,1,0),IF({used}=0,1,0))', "scn", "Enter plan rows, or confirm zero activity on Assumptions")
    for k in STRUCT_T:
        add(f"CHK-{k.upper()}", "Input", f"{m.T[k].sheet}: no failures", "Global", f"SUM({{{k}.bad}})", k, "Fix the flagged rows")
    add("CHK-OPEN", "Financial", "Opening balances complete and balanced", "Finance", "SUM({obc.bad})+SUM({oic.bad})+IF(ABS(SUM({obc.sv}))>0.01,1,0)", "obc", "Correct Opening Balances")
    RECON = ("mcogs", "fp", "wc", "tx", "inv", "qty", "rdm", "mrq", "oh", "debt", "rox", "prq")
    for k in OPS_T + ["prq"]:
        add(f"CHK-{k.upper()}", "Operations", f"{m.T[k].sheet}: no failures", "Operations", f"SUM({{{k}.bad}})", k, "Fix the flagged rows", need="Inputs" if k in RECON else "Setup")
    for k in FIN_T + ["fp"]:
        add(f"CHK-{k.upper()}", "Financial", f"{m.T[k].sheet}: no failures", "Finance", f"SUM({{{k}.bad}})", k, "Fix the flagged rows", need="Inputs" if k in RECON else "Setup")
    add("CHK-ERR", "Financial", "No formula errors in the integrated schedules", "Finance", "SUMPRODUCT(ISERROR({fp.cash})*1)+SUMPRODUCT(ISERROR({mcogs.cogs})*1)", "fp", "Inspect Financial Position Calc", need="Inputs")
    for k in ("muc", "sl", "cc", "ruc", "pkc", "supc", "ssku"):
        add(f"CHK-STD-{k.upper()}", "Standard cost", f"{m.T[k].sheet}: standard costs complete", "Standard", f"SUM({{{k}.bad}})", k, "Fix the flagged rows", "WARNING", need="Setup")
    add("CHK-CASH", "Funding", "Closing cash stays at or above the minimum desired cash", "Advisory", "COUNTIF({fund.gap},\">0.005\")", "fund", "Review Funding Analysis", "WARNING", need="Ready outputs")
    add("CHK-EST", "Input", "No estimated assumptions", "Advisory", 'COUNTIF({asm.st},"ESTIMATED")', "asm", "Confirm estimates", "WARNING")
    add("CHK-OTHER", "Scenario", "No invalid records in scenarios that are not selected (diagnostic only)", "Advisory", "+".join(f"SUM({{{k}.oth}})" for k in scoped), "scn", "Fix them before selecting that scenario", "WARNING")
    add("CHK-DAILY", "Operations", "Daily feasibility verified for every supply pool", "Advisory", 'COUNTIFS({pool.gran},"Month (approximation)",{pool.st},"Active",{pool.scope},1)', "pool", "Use daily pools for daily verification", "INFORMATIONAL")
    add("CHK-BRIDGE", "Reconciliation", "Channel, activity and SKU revenue and direct cost reconcile to company totals", "Operations",
        "+".join(f"IF(ABS(SUM({{{k}.raw}})-SUM({{sm.rev}}))>0.01,1,0)+IF(ABS(SUM({{{k}.rawd}})-SUM({{sm.dc}}))>0.01,1,0)" for k in ("chp", "acp", "skp")), "chp", "Inspect profitability sheets", need="Inputs")

    pos = {c["id"]: i for i, c in enumerate(C)}
    nf = lambda cid: f"{{nf#{pos[cid]}}}"
    pre = {"Setup": f"{nf('CHK-ASM')}>0", "Inputs": f"OR({nf('CHK-ASM')}>0,{nf('CHK-DATA')}>0,{nf('CHK-PLAN')}>0)", "Ready outputs": "FALSE()"}

    b = monthly(m, "mr", "Monthly Readiness", "Readiness of each month. Failures in a month block that month; failures with no month in the horizon block every month.")
    dom = lambda d: f'SUMIF({{chk.dom}},"{d}",{{chk.nf}})'
    b.grp("Failures").l("g", "Global Failures", dom("Global"), "count").l("pl", "Plan Completeness Failures", dom("Planning"), "count").l("ne", "Checks Not Evaluated", 'COUNTIFS({chk.sev},"CRITICAL",{chk.ev},0)', "count")
    b.l("of", "Operations Failures", "+".join(ms(k, "bad") for k in OPS_T + ["prq"]), "count").l("ff", "Finance Failures", "+".join(ms(k, "bad") for k in FIN_T if "i" in m.T[k].col) + "+" + ms("fp", "bad"), "count")
    b.l("oa", "All Operations Failures", dom("Operations"), "count").l("fa", "All Finance Failures", dom("Finance"), "count").l("sa", "Standard Cost Failures", dom("Standard"), "count")
    b.c("ou", "Unassigned Operations Failures", 'MAX(0,{oa}-SUMIF({i*},"<="&N(Ctl_Hor),{of*}))', "count").c("fu", "Unassigned Finance Failures", 'MAX(0,{fa}-SUMIF({i*},"<="&N(Ctl_Hor),{ff*}))', "count")
    b.grp("Gates").c("ops", "Operations Ready", "IF({g}+{pl}+{ne}+{of}+{ou}=0,1,0)", "0/1").c("fin", "Finance Ready", "IF(AND({ops}=1,{ff}+{fu}=0),1,0)", "0/1")
    b.c("std", "Standard Cost Ready", "IF({g}+{sa}=0,1,0)", "0/1")
    b.c("aops", "Overall Operations Ready", "IF({g}+{pl}+{ne}+{oa}=0,1,0)", "0/1").c("afin", "Overall Finance Ready", "IF(AND({aops}=1,{fa}=0),1,0)", "0/1")
    b.c("act", "Activity in Month", 'IF(COUNTIF({rev.i},{i})+COUNTIF({pc.i},{i})+COUNTIF({pay.i},{i})+COUNTIF({pu.i},{i})+COUNTIF({oxc.i},{i})>0,"ACTIVITY ENTERED",IF({g}+{pl}>0,"NOT EVALUATED",IF(Ctl_Zero<>"","CONFIRMED ZERO ACTIVITY","NO ACTIVITY PLANNED")))', "status", w=24)
    b.c("val", "Month Status", 'IF({cal.on@0}=0,"N/A",IF({g}+{pl}+{ne}>0,"NOT EVALUATED",IF({of}+{ff}>0,"FAIL",IF({fin}=1,"READY","BLOCKED"))))', "status").done()
    m.names.update(Rdy_Ops=("mr", "aops", 0), Rdy_Fin=("mr", "afin", 0), Rdy_Std=("mr", "std", 0))
    m.T["mr"].sref = True

    b = B(m, "chk", "Model Checks", "OUTPUT", "Live integrity checks. Only global records and records used by the selected scenario can block. NOT EVALUATED means a prerequisite is missing.", "One check", "Check ID", len(C))
    b.s("id", "Check ID", "ID", w=16).s("cat", "Category").s("d", "Description", w=60).s("dom", "Domain").s("sev", "Severity").s("need", "Requires", w=14)
    b.grp("Result").l("f", "Failures Found", None, "count").c("ev", "Evaluated", None, "0/1").c("nf", "Counted Failures", "IF({ev}=0,1,IF(ISNUMBER({f}),{f},1))", "count")
    b.s("tol", "Tolerance", w=14)
    TOL = {"CHK-OPEN": "0.01 CAD", "CHK-MCOGS": "0.01 CAD", "CHK-FP": "0.01 CAD", "CHK-BRIDGE": "0.01 CAD", "CHK-LC": "0.01 CAD", "CHK-DEBT": "0.01 CAD", "CHK-CASH": "0.005 CAD"}
    for c in C:
        c["tol"] = TOL.get(c["id"], "0 failures")
        c["ev"] = f"=IF({pre[c['need']]},0,1)" if c["need"] else "=1"
        if c["id"] == "CHK-DAILY":
            c["val"] = '=IF(COUNTIFS({pool.st},"Active",{pool.scope},1)=0,"NOT EVALUATED",IF({nf}=0,"PASS","NOT EVALUATED"))'
        if c["need"] == "Ready outputs":
            c["val"] = '=IF(Rdy_Fin=0,"NOT EVALUATED",IF({nf}=0,"PASS","FAIL"))'
        c["need"] = c["need"] or "-"
    b.c("val", "Status", 'IF({ev}=0,"NOT EVALUATED",IF({nf}=0,"PASS",IF({sev}="INFORMATIONAL","NOT EVALUATED","FAIL")))', "status").grp("Guidance").s("src", "Source", w=26, link=True).s("fix", "Recommended Correction", w=36)
    T = b.done(); T.rows = C; T.sref = True


def G(x, g="Rdy_Fin"):
    return f'IF({g}=1,{x},"NOT READY")'


def OUT(j, x):
    """Monthly output cell: blank beyond the horizon, NOT READY while the start month is missing."""
    return f'=IF({{cal.on#{j}}}=0,"",IF({{p{j}#0}}="","NOT READY",{x}))'


PL = [("orev", "Opening Deferred Revenue Earned", "mcogs", "orev"), ("rev", "Total Revenue", "pt", "rev"), ("sdm", "Sold Direct Materials", "mcogs", "sdm"), ("sdl", "Sold Direct Labour", "mcogs", "sdl"), ("soh", "Sold Manufacturing Overhead", "mcogs", "soh"),
      ("spk", "Sold Production Packaging", "mcogs", "spk"), ("sc", "Sold Manufacturing Cost", "mcogs", "sc"), ("dc", "Unsold Disposal", "mcogs", "dc"), ("ab", "Abnormal Loss", "mcogs", "ab"),
      ("uf", "Unallocated Fixed Overhead", "mcogs", "uf"), ("up", "Unallocated Payroll", "mcogs", "up"), ("ub", "Unabsorbed Manufacturing Cost", "mcogs", "ub"), ("sp", "Sale Packaging", "mcogs", "sp"),
      ("mdsp", "Material Disposal", "mcogs", "mdsp"), ("cogs", "Total COGS", "pt", "cogs"), ("gp", "Gross Profit", "pt", "gp"), ("gm", "Gross Margin", None, ("gp", "rev")),
      ("sell", "Selling Expense", "mox", "sell"), ("ga", "General and Administrative", "mox", "ga"), ("oth", "Other Operating Expense", "mox", "oth"), ("spay", "Selling Payroll", "mox", "spay"),
      ("apay", "Administrative Payroll", "mox", "apay"), ("fee", "Processing Fees", "mox", "fee"), ("ox", "OPEX excluding Depreciation", "pt", "ox"), ("dep", "Non-manufacturing Depreciation", "pt", "dep"),
      ("tot", "Total OPEX", "pt", "tot"), ("ebit", "EBIT", "pt", "ebit"), ("ebitda", "EBITDA", "pt", "ebitda"), ("int", "Interest Expense", "pt", "int"), ("fe", "Financing Fee Expense", "pt", "fe"),
      ("gl", "Gain on Disposal", "pt", "gl"), ("ebt", "EBT", "pt", "ebt"), ("it", "Income Tax", "tx", "it"), ("ni", "Net Income", "fp", "ni"), ("nm", "Net Margin", None, ("ni", "rev"))]


def build_out(m):
    FP = m.T["fp"]
    cfk = ["oc", "ni", "da", "am", "gla", "dar", "dpar", "dinv", "dpre", "dap", "dapy", "dacc", "dint", "ddfr", "dtax", "cfo", "capex", "proc", "cfi", "dr", "prin", "dfee", "con", "dis", "cff", "ncc", "cash"]
    CF = [(k, FP.col[k].hdr, "fp", k) for k in cfk]
    bsk = ["cash", "ar", "par", "rinv", "pkinv", "pre", "ca", "gfa", "ad", "nfa", "df", "ta", "ap", "apy", "acc", "ip", "dfr", "cpay", "st", "itp", "cur", "cl", "ltd", "tl", "eq", "re", "te", "tle", "diff"]
    BS = [(k, "Cash" if k == "cash" else FP.col[k].hdr, "fp", k) for k in bsk]

    def stmt(key, name, lines, mode):
        # monthly: header rows inside table for month label
        rows = [("hdr", "Period", None, None)]
        if key == "pl":
            rows += [(f"ch{j}", None, "ch", j) for j in range(cap("chn"))]
        rows += lines
        pos = {r[0]: i for i, r in enumerate(rows)}
        b = B(m, key, name + " Monthly", "OUTPUT", f"Monthly {name.lower()} for the selected scenario.", "One line item; months across", "Line Item", len(rows))
        b.grp("Statement").s("sec", "Section", w=16).l("li", "Line Item", None, w=32).s("u", "Unit")
        b.grp("Forecast Months")
        for j in range(NM):
            b.l(f"p{j}", f"M{j+1}", None, "CAD", w=12)
        T = b.done(); T.freeze = 4; T.pos = pos
        sec = "Revenue" if key == "pl" else "Operating" if key == "cf" else "Assets"
        secs = {"sdm": "Cost of Sales", "gp": "Gross Profit", "sell": "Operating Expenses", "ebit": "Profit", "capex": "Investing", "dr": "Financing", "ncc": "Cash", "ap": "Liabilities", "eq": "Equity"}
        if key == "cf":
            secs = {"capex": "Investing", "dr": "Financing", "ncc": "Cash"}
        if key == "bs":
            secs = {"ap": "Liabilities", "eq": "Equity", "diff": "Check"}
        for i, (k, h, t, c) in enumerate(rows):
            sec = secs.get(k, sec)
            r = {"sec": "" if k == "hdr" else sec, "li": h, "u": "%" if t is None and k != "hdr" else "" if k == "hdr" else "CAD"}
            T.cells[(i, "li")] = ("S", None)
            if t == "ch":
                r["li"] = f'=IF({{chn.id#{c}}}="","(unused channel)",{{chn.name#{c}}}&"")'
                T.cells[(i, "li")] = ("L", None)
            for j in range(NM):
                p = f"p{j}"
                if k == "hdr":
                    r[p] = f"={{cal.lab#{j}}}"
                elif t is None:
                    a, d = (f"{{{p}#{pos[x]}}}" for x in c)
                    r[p] = OUT(j, f'IF(NOT(ISNUMBER({d})),"NOT READY",IF({d}=0,"N/A",{a}/{d}))')
                    T.cells[(i, p)] = ("C", "pct")
                else:
                    x = f'IF({{chn.id#{c}}}="",0,SUMIFS({{rev.rev}},{{rev.chn}},{{chn.id#{c}}},{{rev.i}},{j+1}))' if t == "ch" else f"{{{t}.{c}#{j}}}"
                    r[p] = OUT(j, G(x, "{mr.fin#%d}" % j))
            T.rows.append(r)
        # annual
        b = B(m, key + "a", name + " Annual", "OUTPUT", f"Annual {name.lower()}. Flows are summed; balances use the period end.", "One line item; fiscal years across", "Line Item", len(rows) + 4)
        b.grp("Statement").s("sec", "Section", w=16).l("li", "Line Item", None, w=32).s("u", "Unit")
        b.grp("Fiscal Years")
        cols = ["y1", "y2", "y3", "y4", "all"]
        for c in cols:
            b.c(c, "Full Horizon" if c == "all" else f"Year {c[1]}", None, "CAD", w=14)
        A = b.done(); A.freeze = 4; A.pos = {k: v + 4 for k, v in pos.items()}
        H5 = [{"sec": "", "li": li, "u": u} for li, u in (("Fiscal Year", ""), ("Months Included", "months"), ("First Month Index", "index"), ("Last Month Index", "index"), ("Months Ready", "months"))]
        for q in range(5):
            A.cells[(q, "li")] = ("S", None)
            for c in cols:
                A.cells[(q, c)] = ("C", "int") if q == 1 else ("L", None if q == 0 else "int")
        for n, c in enumerate(cols, 1):
            if c == "all":
                lo, hi = "1", "MIN(36,N(Ctl_Hor))"
                H5[0][c] = '="Total"'; A.cells[(0, c)] = ("C", None); A.cells[(2, c)] = ("C", "int")
            else:
                lo = f'IFERROR(MATCH({n},{{cal.fyn}},0),1)'
                hi = f'MAX({lo},MIN(MIN(36,N(Ctl_Hor)),{lo}+COUNTIF({{cal.fyn}},{n})-1))'
                H5[0][c] = f'=IF(COUNTIFS({{cal.fyn}},{n},{{cal.on}},1)=0,"","FY"&INDEX({{cal.fy}},{lo}))'
            L_, H_ = f"{{{c}#2}}", f"{{{c}#3}}"
            H5[1][c] = f'=IF({{{c}#0}}="","",{H_}-{L_}+1)'
            H5[2][c], H5[3][c] = "=" + lo, "=" + hi
            H5[4][c] = f'=SUMIFS({{mr.fin}},{{mr.i}},">="&{L_},{{mr.i}},"<="&{H_})'
        A.rows = H5
        for i, (k, h, t, c) in enumerate(rows[1:], 1):
            r = {"sec": T.rows[i]["sec"], "li": f"={{{key}.li#{i}}}", "u": T.rows[i]["u"]}
            R = f"{{{key}.p0#{i}}}:{{{key}.p35#{i}}}"
            for c2 in cols:
                lo, hi = f"{{{c2}#2}}", f"{{{c2}#3}}"
                if t is None:
                    a, d = (f"{{{c2}#{pos[x]+4}}}" for x in c)
                    x = f'IF(NOT(ISNUMBER({d})),"NOT READY",IF({d}=0,"N/A",{a}/{d}))'
                    A.cells[(i + 4, c2)] = ("C", "pct")
                else:
                    x = f"INDEX({R},1,{hi})" if mode == "bal" or (key == "cf" and k == "cash") else f"INDEX({R},1,{lo})" if key == "cf" and k == "oc" else f"SUM(INDEX({R},1,{lo}):INDEX({R},1,{hi}))"
                    x = f'IF({{{c2}#4}}={{{c2}#1}},{x},"NOT READY")'
                    A.cells[(i + 4, c2)] = ("L", "CAD")
                r[c2] = f'=IF({{{c2}#0}}="","",{x})'
            A.rows.append(r)
        return T

    stmt("pl", "P&L", PL, "flow")
    stmt("cf", "Cash Flow", CF, "flow")
    stmt("bs", "Balance Sheet", BS, "bal")

    # ---------------- company profitability
    b = monthly(m, "cop", "Company Profitability", "Monthly contribution margin and break-even. Payroll and fixed overhead are treated as fixed.")
    b.a = b.a[:2] + ("OUTPUT",) + b.a[3:]
    o = lambda k, h, x, u="CAD": b.l(k, h, f'IF({{cal.on@0}}=0,"",{G(x, "{mr.fin@0}")})', u)
    oc = lambda k, h, x, u="CAD": b.c(k, h, (lambda i, x=x: f'IF({{cal.on@0}}=0,"",{G(x(i), "{mr.fin@0}")})') if callable(x) else f'IF({{cal.on@0}}=0,"",{G(x, "{mr.fin@0}")})', u)
    b.grp("Gross Profit").l("drev", "Draft Revenue", 'IF({cal.on@0}=0,"",IF(OR({mr.g@0}+{mr.pl@0}>0,NOT(ISNUMBER({mcogs.rev@0}))),"NOT EVALUATED",{mcogs.rev@0}))', "CAD"); o("rev", "Validated Revenue", "{mcogs.rev@0}"); oc("grw", "Revenue Growth", roll('"N/A"', 'IF(N({rev@-1})=0,"N/A",{rev}/{rev@-1}-1)'), "%"); o("cogs", "Total COGS", "{mcogs.cogs@0}"); o("dc", "Disposal Cost", "{mcogs.dc@0}"); o("sp", "Sale Packaging", "{mcogs.sp@0}")
    o("dir", "Direct Cost", "{anl.dir@0}"); o("gp", "Gross Profit", "{pt.gp@0}"); oc("gm", "Gross Margin", 'IF({rev}=0,"N/A",{gp}/{rev})', "%")
    b.grp("Contribution"); o("fee", "Processing Fees", "{mox.fee@0}"); o("var", "Variable Cost", "{anl.var@0}"); oc("cm", "Contribution Margin", "{rev}-{var}"); oc("cmr", "Contribution Margin Ratio", 'IF({rev}=0,"N/A",{cm}/{rev})', "%")
    b.grp("Fixed Costs"); o("fpay", "Fixed Payroll", "{mcogs.pay@0}"); o("ffoh", "Fixed Manufacturing Overhead", "{anl.ffoh@0}"); o("fox", "Fixed OPEX", "{anl.fox@0}")
    oc("fix", "Fixed Cost Base", "{fpay}+{ffoh}+{fox}"); oc("be", "Break-even Revenue", 'IF(N({cmr})<=0,"N/A",{fix}/{cmr})'); o("ebitda", "EBITDA", "{pt.ebitda@0}"); o("ebit", "EBIT", "{pt.ebit@0}"); o("ni", "Net Income", "{fp.ni@0}"); oc("nm", "Net Margin", 'IF({rev}=0,"N/A",{ni}/{rev})', "%")
    oc("rc", "Reconciliation Difference", "{cm}-{fix}-{pt.dep@0}-{ebit}")
    b.grp("Validation").c("val", "Status", 'IF({cal.on@0}=0,"N/A",IF({mr.fin@0}=0,"NOT EVALUATED",IF(ABS({rc})>0.01,"FAIL","PASS")))', "status").done()

    # ---------------- dimensional profitability
    W = (("i", '">="&Ctl_AF'), ("i", '"<="&Ctl_AT'))
    tot_rev = sumifs("sm", "rev", *W)

    def dim(key, sheet, src, dimk, extra_fixed=None):
        S = m.T[src]
        b = B(m, key, sheet, "OUTPUT", "Profitability for the analysis window on Assumptions. Shared fixed costs follow the allocation method on Assumptions.", S.gran, S.pk, S.cap, src=src)
        b.l("id", S.col["id"].hdr, f'IF({{{src}.id@0}}="","",{{{src}.id@0}})', "ID"); b.gate = "id"
        b.l("name", S.col["name"].hdr, f'{{{src}.name@0}}&""')
        s = lambda c: sumifs("sm", c, (dimk, "{id}"), *W)
        o = lambda k, h, x, u="CAD": b.l(k, h, G(x), u)
        oc = lambda k, h, x, u="CAD": b.c(k, h, G(x), u)
        if key == "skp":
            sg = lambda x: f'IF(AND({{ssku.bad@0}}=0,SUM({{ctl.bad}})=0),{x},"NOT EVALUATED")'
            b.grp("Standard").l("std", "Standard SKU Cost", sg("{ssku.t@0}"), "CAD/SKU").l("rpr", "Reference Channel Price", "{ssku.rpr@0}", "CAD/SKU")
            b.l("rgp", "Standard Gross Profit", sg("{ssku.rgp@0}"), "CAD/SKU").l("rgm", "Standard Gross Margin", sg("{ssku.rgm@0}"), "%")
        b.grp("Forecast"); o("q", "Sales Qty", s("aq"), "SKUs"); o("rev", "Revenue", s("rev")); o("sc", "Sold Manufacturing Cost", s("sc")); o("sp", "Sale Packaging", s("sp")); o("dc", "Direct Cost", s("dc"))
        oc("gp", "Gross Profit", "{rev}-{dc}"); oc("gm", "Gross Margin", 'IF({rev}=0,"N/A",{gp}/{rev})', "%")
        b.grp("Contribution"); o("cm", "Contribution Margin", s("cm"))
        if extra_fixed:
            o("fx", "Direct Fixed Cost", sumifs("oxc", "fxa", (dimk, "{id}"), *W)); oc("c2", "Contribution after Direct Fixed", "{cm}-{fx}")
            pool_ = sumifs("anl", "p" + dimk, *W)
        else:
            oc("c2", "Contribution after Direct Fixed", "{cm}"); pool_ = sumifs("anl", "shf", *W)
        o("pool", "Shared Fixed Cost Pool", pool_); o("trev", "Company Revenue", tot_rev); o("meth", "Allocation Method", "Ctl_Alloc", "text")
        oc("sh", "Allocated Shared Fixed Cost", 'IF(OR({trev}=0,{meth}<>"Revenue share"),0,{pool}*{rev}/{trev})'); oc("fa", "Fully Allocated Profit", "{c2}-{sh}")
        oc("un", "Unallocated Shared Cost (company total)", 'IF(OR({trev}=0,{meth}<>"Revenue share"),{pool},0)')
        b.grp("Validation").c("val", "Status", 'IF(Rdy_Fin=1,"READY","NOT READY")', "status")
        b.grp("Technical Reconciliation").l("raw", "Ungated Revenue for Reconciliation", f"SUMIF({{sm.{dimk}}},{{id}},{{sm.rev}})", "CAD").l("rawd", "Ungated Direct Cost for Reconciliation", f"SUMIF({{sm.{dimk}}},{{id}},{{sm.dc}})", "CAD").done()

    dim("skp", "SKU Profitability", "sku", "sku")
    dim("chp", "Channel Profitability", "chn", "chn", True)
    dim("acp", "Activity Profitability", "act", "act", True)

    b = B(m, "prp", "Product Profitability", "OUTPUT", "Physical product volumes and costs for the analysis window. Revenue is held at SKU level.", "One physical product", "Physical Product ID", cap("prd"), src="prd")
    b.l("id", "Physical Product ID", '{supc.id@0}', "ID"); b.gate = "id"; b.r("name")
    sg = lambda x: f'IF(AND({{supc.bad@0}}=0,SUM({{ctl.bad}})=0,ISNUMBER({{supc.u@0}})),{x},"NOT EVALUATED")'
    b.grp("Standard Cost per Gross Unit")
    for k, h in (("dm", "Standard Materials"), ("dl", "Standard Labour")):
        b.l("s" + k, h, sg(f"{{supc.{k}@0}}"), "CAD/unit")
    b.c("soh", "Standard Overhead", sg("{supc.voh@0}+{supc.foh@0}"), "CAD/unit").c("spk", "Standard Packaging", sg("{supc.pg@0}"), "CAD/unit")
    b.grp("Standard").l("std", "Standard Cost per Sellable Unit", sg("{supc.u@0}"), "CAD/unit")
    s = lambda t, c: sumifs(t, c, ("prd", "{id}"), *W)
    b.grp("Volumes")
    for k, h in (("gq", "Gross Qty"), ("dq", "Normal Defects"), ("sq", "Sellable Qty"), ("sold", "Sold Qty"), ("disp", "Disposal Qty")):
        b.l(k, h, G(s("qty", k)), "physical units")
    b.c("st", "Sell-through", G('IF({sq}=0,"N/A",{sold}/{sq})'), "%").c("dr", "Defect Rate", G('IF({gq}=0,"N/A",{dq}/{gq})'), "%")
    b.grp("Costs").l("al", "Allocated Manufacturing Cost", G(s("fupc", "al")), "CAD").c("u", "Forecast Cost per Sellable Unit", G('IF({sq}=0,"N/A",{al}/{sq})'), "CAD/unit")
    b.l("sc", "Sold Manufacturing Cost", G(s("pcogs", "sc")), "CAD").l("dc", "Disposal Cost", G(s("pcogs", "dc")), "CAD")
    b.grp("Validation").c("val", "Status", 'IF(Rdy_Fin=1,"READY","NOT READY")', "status").done()

    # ---------------- funding
    b = monthly(m, "fund", "Funding Analysis", "Funding gap against the minimum desired cash. The gap is analysis only and adds no funding.")
    b.a = b.a[:2] + ("OUTPUT",) + b.a[3:]
    o = lambda k, h, x, u="CAD": b.l(k, h, f'IF({{cal.on@0}}=0,"",{G(x, "{mr.fin@0}")})', u)
    oc = lambda k, h, x, u="CAD": b.c(k, h, (lambda i, x=x: f'IF({{cal.on@0}}=0,"",{G(x(i), "{mr.fin@0}")})') if callable(x) else f'IF({{cal.on@0}}=0,"",{G(x, "{mr.fin@0}")})', u)
    b.grp("Cash")
    for k in ("oc", "cfo", "cfi", "cff", "cash"):
        o(k, FP.col[k].hdr, f"{{fp.{k}@0}}")
    oc("low", "Lowest Cash to Date", "MIN({cash^})"); oc("burn", "Cash Burn", "MAX(0,-{cfo})"); oc("run", "Runway Months", 'IF({burn}=0,"N/A",MAX(0,{cash})/{burn})', "months")
    o("wcap", "Working Capital", "{anl.wcap@0}")
    b.grp("Funding Gap"); o("min", "Minimum Desired Cash", "Ctl_MinCash"); oc("gap", "Funding Gap", "MAX(0,{min}-{cash})"); oc("peak", "Peak Funding Gap to Date", "MAX({gap^})")
    oc("first", "First Gap Index", roll('IF({gap}>0.005,1,0)', 'IF({first@-1}>0,{first@-1},IF({gap}>0.005,{i},0))'), "index")
    b.grp("Debt"); o("debt", "Total Debt", "{fin.c@0}"); o("cur", "Current Debt", "{fin.cur@0}"); o("ltd", "Long-term Debt", "{fp.ltd@0}"); o("ds", "Debt Service", "{anl.ds@0}"); o("mat", "Maturity Exposure", "{fin.p@0}")
    b.grp("Operations"); o("sell", "Sellable Qty", ms("qty", "sq"), "physical units"); o("sold", "Sold Qty", ms("qty", "sold"), "physical units"); oc("sthr", "Production Sell-through", 'IF({sell}=0,"N/A",{sold}/{sell})', "%").done()

    # ---------------- investment analysis
    b = monthly(m, "inv_a", "Investment Analysis", "Optional appraisal of the incremental cash flows entered. Month 1 is undiscounted. Results appear on the first row.")
    b.a = b.a[:2] + ("OUTPUT",) + b.a[3:]
    b.grp("Cash Flows").l("cnt", "Entries", "COUNT({icfc.amt})", "count")
    b.l("cf", "Incremental Cash Flow", 'IF(OR({cnt}=0,SUM({icfc.bad})>0,SUM({ctl.bad})>0),"",' + ms("icfc", "amt") + ")", "CAD").c("cum", "Cumulative Cash Flow", 'IF({cf}="","",SUM({cf^}))', "CAD")
    b.c("pb", "Payback Marker", roll('IF({cf}="",0,IF({cum}<0,0,IF({cf}>0,1,0)))', 'IF({cf}="",0,IF(AND({pb@-1}=0,{cum@-1}<0,{cum}>=0),{i},{pb@-1}))'), "index")
    b.l("dr", "Annual Discount Rate", 'IF(ISNUMBER(Ctl_Disc),Ctl_Disc,"")', "%").c("mr_", "Monthly Discount Rate", 'IF({dr}="","",(1+{dr})^(1/12)-1)', "%")
    one = lambda x: (lambda i: x if i == 0 else '""')
    b.grp("Results").c("init", "Initial Investment", one('IF({cf}="","NOT EVALUATED",-SUMIF({cf*},"<0"))'), "CAD").c("pay", "Payback Month", one('IF({cf}="","NOT EVALUATED",IF({pb#35}=0,"Not recovered",{pb#35}))'), "index")
    b.c("npv", "NPV", one('IF(OR({cf}="",{dr}=""),"NOT EVALUATED",{cf}+NPV({mr_},{cf#1}:{cf#35}))'), "CAD")
    b.c("irr", "IRR per Year", one('IF({cf}="","NOT EVALUATED",IFERROR((1+IRR({cf*}))^12-1,"N/A"))'), "%").done()

    # ---------------- ratios
    def parts(ad, u, j):
        if u == "g":
            return (f"{{{ad[0]}#{j}}}", f"{{{ad[1]}#{j-1}}}") if j else None
        return f"{{{ad[0]}#{j}}}", f"{{{ad[1]}#{j}}}"
    RT = [(n, d, lambda j, ad=ad, u=u: parts(ad, u, j), u) for n, d, ad, u in RATIOS]
    b = B(m, "rat", "Financial Ratios", "OUTPUT", "Monthly ratios. A zero or negative denominator gives N/A.", "One ratio; months across", "Ratio", len(RT) + 2)
    b.s("r", "Ratio", w=20).s("d", "Definition", w=44).grp("Forecast Months")
    for j in range(NM):
        b.l(f"p{j}", f"M{j+1}", None, "ratio", w=11)
    T = b.done(); T.freeze = 3
    T.rows = [{"r": "Period", "d": "", **{f"p{j}": f"={{cal.lab#{j}}}" for j in range(NM)}}]
    for i, (n, d, fn, u) in enumerate(RT, 1):
        r = {"r": n, "d": d}
        for j in range(NM):
            x = "{anl.%s#%d}" % ("wcap" if u == "CAD" else f"r{i-1}", j)
            r[f"p{j}"] = OUT(j, G(x, "{mr.fin#%d}" % j))
            T.cells[(i, f"p{j}")] = ("L", {"g": "pct", "%": "pct", "x": "x", "CAD": "CAD"}[u])
        T.rows.append(r)
    T.rows.append({"r": "Debt Maturity Completeness", "d": "Current debt uses the full contractual schedule, including months beyond the horizon",
                   **{f"p{j}": OUT(j, f'IF({{mr.fin#{j}}}=1,"COMPLETE","NOT EVALUATED")') for j in range(NM)}})
    for j in range(NM):
        T.cells[(len(RT) + 1, f"p{j}")] = ("L", None)

    b = B(m, "ratc", "Ratio Components", "OUTPUT", "Numerator and denominator behind every ratio on Financial Ratios.", "One ratio component; months across", "Component", 2 * len(RT) + 2)
    b.s("r", "Component", w=34).grp("Forecast Months")
    for j in range(NM):
        b.l(f"p{j}", f"M{j+1}", None, "CAD", w=12)
    T = b.done(); T.freeze = 1
    T.rows = [{"r": "Period", **{f"p{j}": f"={{cal.lab#{j}}}" for j in range(NM)}},
              {"r": "Ratio Status", **{f"p{j}": OUT(j, f'IF({{mr.fin#{j}}}=1,"READY","NOT READY")') for j in range(NM)}}]
    for j in range(NM):
        T.cells[(0, f"p{j}")] = T.cells[(1, f"p{j}")] = ("L", None)
    for n, d, fn, u in RT:
        for q, part in enumerate(("Numerator", "Denominator")):
            T.rows.append({"r": f"{n}: {part}", **{f"p{j}": OUT(j, G(fn(j)[q] if fn(j) else '"N/A"', "{mr.fin#%d}" % j)) for j in range(NM)}})

    H = "MIN(36,MAX(1,N(Ctl_Hor)))"
    last = lambda t, k: f"INDEX({{{t}.{k}}},{H})"
    tot = lambda t, k: f"SUM(INDEX({{{t}.{k}}},1):INDEX({{{t}.{k}}},{H}))"
    summ = [("Selected Scenario", '=IF(Ctl_Scen="","MISSING INPUT",Ctl_Scen)', None), ("Forecast Start", '=IF(Ctl_HasStart=1,Ctl_Start,"MISSING INPUT")', "month"), ("Horizon Months", '=IF(Ctl_Hor="","MISSING INPUT",Ctl_Hor)', "int")]
    for lab, x in (("Revenue", tot("pt", "rev")), ("COGS", tot("pt", "cogs")), ("Gross Profit", tot("pt", "gp")), ("EBITDA", tot("pt", "ebitda")), ("Net Income", tot("fp", "ni")),
                   ("Closing Cash", last("fp", "cash")), ("Lowest Cash", last("fund", "low")), ("Peak Funding Gap", last("fund", "peak")), ("Closing Debt", last("fin", "c"))):
        summ.append((lab + " (full horizon)", "=" + G(x), "CAD"))
    summ.append(("First Funding Gap Month", "=" + G(f'IF({last("fund","first")}=0,"None",INDEX({{fund.m}},{last("fund","first")}))'), "month"))
    for key, name, purp, items in (("ssum", "Scenario Summary", "Full-horizon results of the selected scenario. Change the scenario on Assumptions.", summ),
                                   ("rdy", "Model Readiness", "Overall readiness of the model.", [
                                       ("Overall Readiness", '=IF(Rdy_Fin=1,"READY","NOT READY")', None),
                                       ("Operations Readiness", '=IF(Rdy_Ops=1,"READY","NOT READY")', None),
                                       ("Standard Cost Readiness", '=IF(Rdy_Std=1,"READY","NOT READY")', None),
                                       ("Critical Checks Failed", '=COUNTIFS({chk.sev},"CRITICAL",{chk.val},"FAIL")', "int"),
                                       ("Warnings", '=COUNTIFS({chk.sev},"WARNING",{chk.val},"FAIL")', "int"),
                                       ("Build Mode", "=Ctl_Mode", None),
                                       ("External Use", '=IF(Ctl_Mode="DEMO","Illustrative only",IF(Rdy_Fin=1,"Internally consistent; requires accountant review","Not for use"))', None),
                                       ("Checks Not Evaluated", '=COUNTIFS({chk.sev},"CRITICAL",{chk.val},"NOT EVALUATED")', "int"),
                                       ("Plan Completeness", f'=IF({{chk.nf#{[c["id"] for c in m.T["chk"].rows].index("CHK-PLAN")}}}=0,IF(Ctl_Zero="","ACTIVITY ENTERED","CONFIRMED ZERO ACTIVITY"),IF(Ctl_Zero="","INCOMPLETE: NO PLAN ROWS","CONFLICT: ZERO ACTIVITY CONFIRMED BUT ROWS EXIST"))', None),
                                       ("Invalid Records in Other Scenarios", f'={{chk.nf#{[c["id"] for c in m.T["chk"].rows].index("CHK-OTHER")}}}', "int")])):
        b = B(m, key, name, "OUTPUT", purp, "One measure", "Measure", len(items))
        b.s("k", "Measure", w=34).l("v", "Value", None, "value", w=44)
        T = b.done()
        for i, (k, v, fm) in enumerate(items):
            T.rows.append({"k": k, "v": v}); T.cells[(i, "v")] = ("L", fm)
