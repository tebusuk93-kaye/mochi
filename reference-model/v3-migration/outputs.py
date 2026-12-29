from calc_fin import *
from core import R0

OPS_T = ["rev", "exp", "pc", "qty", "pu", "dc", "rdm", "mrq", "inv", "pay", "oh", "mcogs"]
FIN_T = ["ac", "oxc", "lc", "lsc", "debt", "ownc"]
STD_T = ["pa", "muc", "wa", "sl", "rvc", "rlc", "cc", "ruc", "occ", "soh", "pkc", "supc", "scc", "ssku", "cpc"]
# structural failures that also block the forecast
STRUCT_T = ["pa", "wa", "rvc", "occ", "soh", "cpc"]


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
        elif t.key == "lsc":
            continue
        elif t.key in ("muc", "supc", "ssku", "soh"):
            cond = f'({{{k}.id}}<>"")'
        else:
            cond = f'({{{k}.st}}="Active")'
        fields = ["id"] + [c for c in ("scen", "m", "pool", "prd", "sku", "mat", "chn", "lab", "ses") if c in t.col and c in S.col and not (k in ("asset", "loan") and c == "m") and not (k == "purch" and c == "sup")]
        if k == "purch":
            pass
        diff = "+".join(f"({{{k}.{c}}}<>{{{t.key}.{c}}})" for c in fields)
        cov.append((f"COV-{len(cov)+1:02d}", S.sheet, t.sheet, " + ".join(S.col[c].hdr for c in fields), k, f"=SUMPRODUCT({cond}*((({diff}))>0))"))
    extra = [("Sales Quantity Expansion", "Product Quantity Calc", "Scenario + Month + Supply Pool + Product", "exp", '=COUNTIFS({exp.okr},0)'),
             ("Production Calc", "Product Quantity Calc", "Scenario + Month + Supply Pool + Product", "pc", '=COUNTIFS({pc.okr},0)'),
             ("Product Quantity Calc", "Forecast UPC", "Operational Key ID + Month + Supply Pool + Product", "qty", '=SUMPRODUCT((({qty.id}<>{fupc.id})+({qty.i}<>{fupc.i})+({qty.pool}<>{fupc.pool})+({qty.prd}<>{fupc.prd})>0)*1)'),
             ("Forecast UPC", "Product COGS Calc", "Operational Key ID + Month + Supply Pool + Product", "fupc", '=SUMPRODUCT((({pcogs.id}<>{fupc.id})+({pcogs.i}<>{fupc.i})+({pcogs.pool}<>{fupc.pool})+({pcogs.prd}<>{fupc.prd})>0)*1)'),
             ("Revenue Calc", "Sales Margin Calc", "Sales Plan ID + Month + SKU", "rev", '=SUMPRODUCT((({rev.id}<>{sm.id})+({rev.i}<>{sm.i})+({rev.sku}<>{sm.sku})>0)*1)')]
    for a, c, g, k, f in extra:
        cov.append((f"COV-{len(cov)+1:02d}", a, c, g, k, f))
    for k in ("terms", "tax", "sup", "chn", "cust", "rm", "lab", "sa", "act", "pool", "ses", "oinv", "sched", "ovr"):
        cov.append((f"COV-{len(cov)+1:02d}", m.T[k].sheet, "(read directly)", m.T[k].pk, k, 0))
    b = calc(m, "cov", "Coverage Check", "Confirms that every in-scope record reaches its calculation with the same identity and granularity.", "One coverage relationship", "Coverage ID", len(cov))
    b.s("id", "Coverage ID", "ID").s("src", "Source Sheet", w=26, link=True).s("dst", "Calculation Sheet", w=26, link=True).s("g", "Identity Compared", w=50)
    b.grp("Coverage").s("cap", "CALC Capacity", "count").l("over", "Records Beyond Capacity", None, "count").l("mm", "Mismatched Records", None, "count")
    b.c("val", "Status", 'IF({over}>0,"CAPACITY EXCEEDED",IF({mm}>0,"MISMATCH","OK"))', "status").c("bad", "Failure Flag", 'IF({val}="OK",0,1)', "0/1")
    T = b.done()
    for cid, a, c, g, k, f in cov:
        S = m.T[k]
        e = R0 + S.cap
        over = f"=COUNTA('{S.sheet}'!$B${e}:${S.cols[-1].L}${e+200})" if S.cls == "DATA" else 0
        T.rows.append({"id": cid, "src": a, "dst": c, "g": g, "cap": S.cap, "over": over, "mm": f})
        if f == 0:
            T.cells[(len(T.rows) - 1, "mm")] = ("S", "int")
        if over == 0:
            T.cells[(len(T.rows) - 1, "over")] = ("S", "int")

    # ---------------- checks
    C = []  # id, cat, desc, domain, sev, formula, source, fix

    def add(cid, cat, desc, dom, f, src, fix, sev="CRITICAL"):
        C.append(dict(id=cid, cat=cat, d=desc, dom=dom, sev=sev, f="=" + f, src=m.T[src].sheet if src in m.T else {"fund": "Funding Analysis", "chp": "Channel Profitability"}[src], fix=fix))
    add("CHK-ASM", "Input", "All required assumptions are entered, valid and confirmed", "Global", "SUM({ctl.bad})", "ctl", "Complete the Assumptions sheet")
    add("CHK-COV", "Coverage", "Every record is covered at the same identity and granularity", "Global", "SUM({cov.bad})", "cov", "Resolve the failing Coverage Check rows")
    add("CHK-DATA", "Input", "No duplicate IDs, invalid references or missing inputs", "Global", "+".join(f"SUM({{{k}.bad}})" for k in data), "mat", "Filter Validation on DATA sheets")
    add("CHK-SCN", "Input", "Every plan row uses a known scenario", "Global", "+".join(f'SUMPRODUCT(({{{k}.id}}<>"")*(COUNTIFS({{cat.cat}},"Scenario",{{cat.v}},{{{k}.scen}})=0))' for k, _ in FAMILIES), "scn", "Use a scenario from Category Master")
    add("CHK-DEMO", "Input", "No DEMO-labelled records in a production workbook", "Global", 'IF(Ctl_Mode="DEMO",0,' + "+".join(f'COUNTIF({{{k}.ds}},"DEMO")' for k in ("mat", "rm", "lab", "prd", "sku", "tax")) + ")", "mat", "Replace DEMO records")
    add("CHK-TBD", "Input", "No master records left with Data Status TBD", "Global", "+".join(f'COUNTIF({{{k}.ds}},"TBD")' for k in ("mat", "rm", "lab", "prd", "sku", "tax")), "mat", "Confirm or estimate the flagged records")
    for k in STRUCT_T:
        add(f"CHK-{k.upper()}", "Input", f"{m.T[k].sheet}: no failures", "Global", f"SUM({{{k}.bad}})", k, "Fix the flagged rows")
    add("CHK-OPEN", "Financial", "Opening balances complete and balanced", "Finance", "SUM({obc.bad})+IF(ABS(SUM({obc.sv}))>0.01,1,0)", "obc", "Correct Opening Balances")
    for k in OPS_T:
        add(f"CHK-{k.upper()}", "Operations", f"{m.T[k].sheet}: no failures", "Operations", f"SUM({{{k}.bad}})", k, "Fix the flagged rows")
    for k in ("prq",):
        add(f"CHK-{k.upper()}", "Operations", f"{m.T[k].sheet}: no failures", "Operations", f"SUM({{{k}.bad}})", k, "Fix the flagged rows")
    for k in FIN_T + ["fp"]:
        add(f"CHK-{k.upper()}", "Financial", f"{m.T[k].sheet}: no failures", "Finance", f"SUM({{{k}.bad}})", k, "Fix the flagged rows")
    add("CHK-ERR", "Financial", "No formula errors in the integrated schedules", "Finance", "SUMPRODUCT(ISERROR({fp.cash})*1)+SUMPRODUCT(ISERROR({mcogs.cogs})*1)", "fp", "Inspect Financial Position Calc")
    for k in ("muc", "sl", "cc", "ruc", "pkc", "supc", "ssku"):
        add(f"CHK-STD-{k.upper()}", "Standard cost", f"{m.T[k].sheet}: standard costs complete", "Standard", f"SUM({{{k}.bad}})", k, "Fix the flagged rows", "WARNING")
    add("CHK-CASH", "Funding", "Closing cash stays at or above the minimum desired cash", "Advisory", "COUNTIF({fund.gap},\">0.005\")", "fund", "Review Funding Analysis", "WARNING")
    add("CHK-EST", "Input", "No estimated assumptions", "Advisory", 'COUNTIF({asm.st},"ESTIMATED")', "asm", "Confirm estimates", "WARNING")
    add("CHK-DAILY", "Operations", "Daily feasibility verified for every supply pool", "Advisory", 'COUNTIFS({pool.gran},"Month (approximation)",{pool.st},"Active")', "pool", "Use daily pools for daily verification", "INFORMATIONAL")
    add("CHK-BRIDGE", "Reconciliation", "Channel, activity and SKU revenue reconcile to company revenue", "Operations",
        "+".join(f"IF(ABS(SUM({{{k}.raw}})-SUM({{sm.rev}}))>0.01,1,0)" for k in ("chp", "acp", "skp")), "chp", "Inspect profitability sheets")

    b = monthly(m, "mr", "Monthly Readiness", "Failures by month and the readiness gates used by every output.")
    b.grp("Failures").l("g", "Global Failures", 'SUMIF({chk.dom},"Global",{chk.nf})', "count")
    b.l("of", "Operations Failures", "+".join(ms(k, "bad") for k in OPS_T + ["prq"]), "count").l("ff", "Finance Failures", "+".join(ms(k, "bad") for k in ("oxc", "lsc", "debt", "ownc", "fp")), "count")
    b.grp("Gates").c("ops", "Operations Ready", 'IF(SUMIF({chk.dom},"Global",{chk.nf})+SUMIF({chk.dom},"Operations",{chk.nf})=0,1,0)', "0/1").c("fin", "Finance Ready", 'IF(AND({ops}=1,SUMIF({chk.dom},"Finance",{chk.nf})=0),1,0)', "0/1")
    b.c("std", "Standard Cost Ready", 'IF(SUMIF({chk.dom},"Global",{chk.nf})+SUMIF({chk.dom},"Standard",{chk.nf})=0,1,0)', "0/1")
    b.c("val", "Month Status", 'IF({i}>Ctl_Hor,"N/A",IF({of}+{ff}+{g}>0,"FAIL",IF({fin}=1,"READY","BLOCKED")))', "status").done()
    m.names.update(Rdy_Ops=("mr", "ops", 0), Rdy_Fin=("mr", "fin", 0), Rdy_Std=("mr", "std", 0))

    b = B(m, "chk", "Model Checks", "OUTPUT", "Live integrity checks. No fixture expectations are tested here.", "One check", "Check ID", len(C))
    b.s("id", "Check ID", "ID", w=16).s("cat", "Category").s("d", "Description", w=60).s("dom", "Domain").s("sev", "Severity")
    b.grp("Result").l("f", "Failures", None, "count").c("nf", "Counted Failures", "IF(ISNUMBER({f}),{f},1)", "count")
    b.c("val", "Status", 'IF({nf}=0,"PASS",IF({sev}="INFORMATIONAL","NOT EVALUATED","FAIL"))', "status").grp("Guidance").s("src", "Source", w=26, link=True).s("fix", "Recommended Correction", w=36)
    b.done().rows = C


def G(x, g="Rdy_Fin"):
    return f'IF({g}=1,{x},"NOT READY")'


PL = [("rev", "Total Revenue", "pt", "rev"), ("sdm", "Sold Direct Materials", "mcogs", "sdm"), ("sdl", "Sold Direct Labour", "mcogs", "sdl"), ("soh", "Sold Manufacturing Overhead", "mcogs", "soh"),
      ("spk", "Sold Production Packaging", "mcogs", "spk"), ("sc", "Sold Manufacturing Cost", "mcogs", "sc"), ("dc", "Unsold Disposal", "mcogs", "dc"), ("ab", "Abnormal Loss", "mcogs", "ab"),
      ("uf", "Unallocated Fixed Overhead", "mcogs", "uf"), ("up", "Unallocated Payroll", "mcogs", "up"), ("ub", "Unabsorbed Manufacturing Cost", "mcogs", "ub"), ("sp", "Sale Packaging", "mcogs", "sp"),
      ("mdsp", "Material Disposal", "mcogs", "mdsp"), ("cogs", "Total COGS", "pt", "cogs"), ("gp", "Gross Profit", "pt", "gp"), ("gm", "Gross Margin", None, ("gp", "rev")),
      ("sell", "Selling Expense", "mox", "sell"), ("ga", "General and Administrative", "mox", "ga"), ("oth", "Other Operating Expense", "mox", "oth"), ("spay", "Selling Payroll", "mox", "spay"),
      ("apay", "Administrative Payroll", "mox", "apay"), ("fee", "Processing Fees", "mox", "fee"), ("ox", "OPEX excluding Depreciation", "pt", "ox"), ("dep", "Non-manufacturing Depreciation", "pt", "dep"),
      ("tot", "Total OPEX", "pt", "tot"), ("ebit", "EBIT", "pt", "ebit"), ("ebitda", "EBITDA", "pt", "ebitda"), ("int", "Interest Expense", "pt", "int"), ("fe", "Financing Fee Expense", "pt", "fe"),
      ("gl", "Gain on Disposal", "pt", "gl"), ("ebt", "EBT", "pt", "ebt"), ("it", "Income Tax", "tx", "it"), ("ni", "Net Income", "fp", "ni"), ("nm", "Net Margin", None, ("ni", "rev"))]


def build_out(m):
    FP = m.T["fp"]
    cfk = ["oc", "ni", "da", "am", "gla", "dar", "dpar", "dinv", "dap", "dtax", "cfo", "capex", "proc", "cfi", "dr", "prin", "dfee", "con", "dis", "cff", "ncc", "cash"]
    CF = [(k, FP.col[k].hdr, "fp", k) for k in cfk]
    bsk = ["cash", "ar", "par", "rinv", "pkinv", "ca", "gfa", "ad", "nfa", "df", "ta", "ap", "cpay", "st", "itp", "cur", "cl", "ltd", "tl", "eq", "re", "te", "tle", "diff"]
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
                    r[p] = f'=IF({{{p}#0}}="","",IF(NOT(ISNUMBER({d})),"NOT READY",IF({d}=0,"N/A",{a}/{d})))'
                    T.cells[(i, p)] = ("C", "pct")
                else:
                    x = f'IF({{chn.id#{c}}}="",0,SUMIFS({{rev.rev}},{{rev.chn}},{{chn.id#{c}}},{{rev.i}},{j+1}))' if t == "ch" else f"{{{t}.{c}#{j}}}"
                    r[p] = f'=IF({{{p}#0}}="","",{G(x)})'
            T.rows.append(r)
        # annual
        b = B(m, key + "a", name + " Annual", "OUTPUT", f"Annual {name.lower()}. Flows are summed; balances use the period end.", "One line item; fiscal years across", "Line Item", len(rows) + 1)
        b.grp("Statement").s("sec", "Section", w=16).l("li", "Line Item", None, w=32).s("u", "Unit")
        b.grp("Fiscal Years")
        cols = ["y1", "y2", "y3", "y4", "all"]
        for c in cols:
            b.c(c, "Full Horizon" if c == "all" else f"Year {c[1]}", None, "CAD", w=14)
        A = b.done(); A.freeze = 4; A.pos = {k: v + 1 for k, v in pos.items()}
        h1, h2 = {"sec": "", "li": "Fiscal Year", "u": ""}, {"sec": "", "li": "Months Included", "u": "months"}
        A.cells[(0, "li")] = A.cells[(1, "li")] = ("S", None)
        rng = {}
        for n, c in enumerate(cols, 1):
            if c == "all":
                lo, hi = "1", "MIN(36,N(Ctl_Hor))"
                h1[c] = '="Total"'
            else:
                lo = f'MATCH({n},{{cal.fyn}},0)'
                hi = f'MIN(MIN(36,N(Ctl_Hor)),{lo}+COUNTIF({{cal.fyn}},{n})-1)'
                h1[c] = f'=IF(COUNTIFS({{cal.fyn}},{n},{{cal.on}},1)=0,"","FY"&INDEX({{cal.fy}},{lo}))'
            h2[c] = f'=IF({{{c}#0}}="","",{hi}-({lo})+1)'
            A.cells[(1, c)] = ("C", "int")
            rng[c] = (lo, hi)
        A.rows = [h1, h2]
        for i, (k, h, t, c) in enumerate(rows[1:], 1):
            r = {"sec": T.rows[i]["sec"], "li": f"={{{key}.li#{i}}}", "u": T.rows[i]["u"]}
            R = f"{{{key}.p0#{i}}}:{{{key}.p35#{i}}}"
            for c2 in cols:
                lo, hi = rng[c2]
                if t is None:
                    a, d = (f"{{{c2}#{pos[x]+1}}}" for x in c)
                    x = f'IF(NOT(ISNUMBER({d})),"NOT READY",IF({d}=0,"N/A",{a}/{d}))'
                    A.cells[(i + 1, c2)] = ("C", "pct")
                elif mode == "bal" or (key == "cf" and k == "cash"):
                    x = f"INDEX({R},1,{hi})"
                elif key == "cf" and k == "oc":
                    x = f"INDEX({R},1,{lo})"
                else:
                    x = G(f"SUM(INDEX({R},1,{lo}):INDEX({R},1,{hi}))")
                r[c2] = f'=IF({{{c2}#0}}="","",{x})'
            A.rows.append(r)
        return T

    stmt("pl", "P&L", PL, "flow")
    stmt("cf", "Cash Flow", CF, "flow")
    stmt("bs", "Balance Sheet", BS, "bal")

    # ---------------- company profitability
    b = monthly(m, "cop", "Company Profitability", "Monthly contribution margin and break-even. Payroll and fixed overhead are treated as fixed.")
    b.a = b.a[:2] + ("OUTPUT",) + b.a[3:]
    o = lambda k, h, x, u="CAD": b.l(k, h, f'IF({{i}}>Ctl_Hor,"",{G(x)})', u)
    oc = lambda k, h, x, u="CAD": b.c(k, h, (lambda i, x=x: f'IF({{i}}>Ctl_Hor,"",{G(x(i))})') if callable(x) else f'IF({{i}}>Ctl_Hor,"",{G(x)})', u)
    b.grp("Gross Profit"); o("rev", "Validated Revenue", "{mcogs.rev@0}"); o("cogs", "Total COGS", "{mcogs.cogs@0}"); o("dc", "Disposal Cost", "{mcogs.dc@0}"); o("sp", "Sale Packaging", "{mcogs.sp@0}")
    o("dir", "Direct Cost", "{mcogs.sc@0}+{mcogs.sp@0}"); o("gp", "Gross Profit", "{pt.gp@0}"); oc("gm", "Gross Margin", 'IF({rev}=0,"N/A",{gp}/{rev})', "%")
    b.grp("Contribution"); o("fee", "Processing Fees", "{mox.fee@0}"); o("var", "Variable Cost", "{mcogs.var@0}+{mox.var@0}"); oc("cm", "Contribution Margin", "{rev}-{var}"); oc("cmr", "Contribution Margin Ratio", 'IF({rev}=0,"N/A",{cm}/{rev})', "%")
    b.grp("Fixed Costs"); o("fpay", "Fixed Payroll", "{mcogs.pay@0}"); o("ffoh", "Fixed Manufacturing Overhead", "{mcogs.fix@0}-{mcogs.pay@0}"); o("fox", "Fixed OPEX", "{mox.ox@0}-{mox.var@0}")
    oc("fix", "Fixed Cost Base", "{fpay}+{ffoh}+{fox}"); oc("be", "Break-even Revenue", 'IF(N({cmr})<=0,"N/A",{fix}/{cmr})'); o("ebit", "EBIT", "{pt.ebit@0}")
    oc("rc", "Reconciliation Difference", "{cm}-{fix}-{pt.dep@0}-{ebit}")
    b.grp("Validation").c("val", "Status", 'IF({i}>Ctl_Hor,"N/A",IF(Rdy_Fin=0,"NOT READY",IF(ABS({rc})>0.01,"FAIL","OK")))', "status").done()

    # ---------------- dimensional profitability
    W = (("i", '">="&Ctl_AF'), ("i", '"<="&Ctl_AT'))
    tot_rev = sumifs("sm", "rev", *W)
    shared = f"({sumifs('mcogs','cogs',*W)}-{sumifs('sm','var',*W)}-{sumifs('sm','sp',*W)}+{sumifs('mox','ox',*W)}-{sumifs('mox','fee',*W)})"

    def dim(key, sheet, src, dimk, extra_fixed=None):
        S = m.T[src]
        b = B(m, key, sheet, "OUTPUT", "Profitability for the analysis window on Assumptions. Shared fixed costs are allocated by revenue share.", S.gran, S.pk, S.cap, src=src)
        b.l("id", S.col["id"].hdr, f'IF({{{src}.id@0}}="","",{{{src}.id@0}})', "ID"); b.gate = "id"
        b.l("name", S.col["name"].hdr, f'{{{src}.name@0}}&""')
        s = lambda c: sumifs("sm", c, (dimk, "{id}"), *W)
        o = lambda k, h, x, u="CAD": b.l(k, h, G(x), u)
        oc = lambda k, h, x, u="CAD": b.c(k, h, G(x), u)
        if key == "skp":
            b.grp("Standard").l("std", "Standard SKU Cost", 'IF({ssku.bad@0}=0,{ssku.t@0},"INCOMPLETE")', "CAD/SKU")
        b.grp("Forecast"); o("q", "Sales Qty", s("aq"), "SKUs"); o("rev", "Revenue", s("rev")); o("sc", "Sold Manufacturing Cost", s("sc")); o("sp", "Sale Packaging", s("sp")); o("dc", "Direct Cost", s("dc"))
        oc("gp", "Gross Profit", "{rev}-{dc}"); oc("gm", "Gross Margin", 'IF({rev}=0,"N/A",{gp}/{rev})', "%")
        b.grp("Contribution"); o("cm", "Contribution Margin", s("cm"))
        if extra_fixed:
            fx = lambda crit: "(" + sumifs("oxc", "amt", *crit, *W) + "-" + sumifs("oxc", "var", *crit, *W) + ")"
            o("fx", "Direct Fixed Cost", fx(((dimk, "{id}"),))); oc("c2", "Contribution after Direct Fixed", "{cm}-{fx}")
            pool_ = f"({shared}-{fx(((dimk, chr(34)+'?*'+chr(34)),))})"
        else:
            oc("c2", "Contribution after Direct Fixed", "{cm}"); pool_ = shared
        o("sh", "Allocated Shared Fixed Cost", f"IF({tot_rev}=0,0,{pool_}*{{rev}}/{tot_rev})"); oc("fa", "Fully Allocated Profit", "{c2}-{sh}")
        b.grp("Validation").l("raw", "Ungated Revenue for Reconciliation", f"SUMIF({{sm.{dimk}}},{{id}},{{sm.rev}})", "CAD").c("val", "Status", 'IF(Rdy_Fin=1,"OK","NOT READY")', "status").done()

    dim("skp", "SKU Profitability", "sku", "sku")
    dim("chp", "Channel Profitability", "chn", "chn", True)
    dim("acp", "Activity Profitability", "act", "act", True)

    b = B(m, "prp", "Product Profitability", "OUTPUT", "Physical product volumes and costs for the analysis window. Revenue is held at SKU level.", "One physical product", "Physical Product ID", cap("prd"), src="prd")
    b.l("id", "Physical Product ID", '{supc.id@0}', "ID"); b.gate = "id"; b.r("name")
    b.grp("Standard").l("std", "Standard Cost per Sellable Unit", 'IF({supc.bad@0}=0,{supc.u@0},"INCOMPLETE")', "CAD/unit")
    s = lambda t, c: sumifs(t, c, ("prd", "{id}"), *W)
    b.grp("Volumes")
    for k, h in (("gq", "Gross Qty"), ("dq", "Normal Defects"), ("sq", "Sellable Qty"), ("sold", "Sold Qty"), ("disp", "Disposal Qty")):
        b.l(k, h, G(s("qty", k)), "physical units")
    b.c("st", "Sell-through", G('IF({sq}=0,"N/A",{sold}/{sq})'), "%").c("dr", "Defect Rate", G('IF({gq}=0,"N/A",{dq}/{gq})'), "%")
    b.grp("Costs").l("al", "Allocated Manufacturing Cost", G(s("fupc", "al")), "CAD").c("u", "Forecast Cost per Sellable Unit", G('IF({sq}=0,"N/A",{al}/{sq})'), "CAD/unit")
    b.l("sc", "Sold Manufacturing Cost", G(s("pcogs", "sc")), "CAD").l("dc", "Disposal Cost", G(s("pcogs", "dc")), "CAD").done()

    # ---------------- funding
    b = monthly(m, "fund", "Funding Analysis", "Funding gap against the minimum desired cash. The gap is analysis only and adds no funding.")
    b.a = b.a[:2] + ("OUTPUT",) + b.a[3:]
    o = lambda k, h, x, u="CAD": b.l(k, h, f'IF({{i}}>Ctl_Hor,"",{G(x)})', u)
    oc = lambda k, h, x, u="CAD": b.c(k, h, (lambda i, x=x: f'IF({{i}}>Ctl_Hor,"",{G(x(i))})') if callable(x) else f'IF({{i}}>Ctl_Hor,"",{G(x)})', u)
    b.grp("Cash")
    for k in ("oc", "cfo", "cfi", "cff", "cash"):
        o(k, FP.col[k].hdr, f"{{fp.{k}@0}}")
    oc("low", "Lowest Cash to Date", "MIN({cash^})"); oc("burn", "Cash Burn", "MAX(0,-{cfo})"); oc("run", "Runway Months", 'IF({burn}=0,"N/A",MAX(0,{cash})/{burn})', "months")
    o("wcap", "Working Capital", "{fp.ca@0}-{fp.cl@0}")
    b.grp("Funding Gap"); o("min", "Minimum Desired Cash", "Ctl_MinCash"); oc("gap", "Funding Gap", "MAX(0,{min}-{cash})"); oc("peak", "Peak Funding Gap to Date", "MAX({gap^})")
    oc("first", "First Gap Index", roll('IF({gap}>0.005,1,0)', 'IF({first@-1}>0,{first@-1},IF({gap}>0.005,{i},0))'), "index")
    b.grp("Debt"); o("debt", "Total Debt", "{fin.c@0}"); o("cur", "Current Debt", "{fin.cur@0}"); o("ltd", "Long-term Debt", "{fp.ltd@0}"); o("ds", "Debt Service", "{fin.p@0}+{fin.int@0}").done()

    # ---------------- ratios
    f = lambda k, j, t="fp": f"{{{t}.{k}#{j}}}"
    RT = [("Revenue Growth", "Revenue / prior month revenue - 1", lambda j: (f("rev", j, "pt"), f("rev", j - 1, "pt")) if j else None, "g"),
          ("Gross Margin", "Gross profit / revenue", lambda j: (f("gp", j, "pt"), f("rev", j, "pt")), "%"),
          ("EBITDA Margin", "EBITDA / revenue", lambda j: (f("ebitda", j, "pt"), f("rev", j, "pt")), "%"),
          ("EBIT Margin", "EBIT / revenue", lambda j: (f("ebit", j, "pt"), f("rev", j, "pt")), "%"),
          ("Net Margin", "Net income / revenue", lambda j: (f("ni", j), f("rev", j, "pt")), "%"),
          ("Return on Assets", "Monthly net income / closing assets", lambda j: (f("ni", j), f("ta", j)), "%"),
          ("Return on Equity", "Monthly net income / closing equity", lambda j: (f("ni", j), f("te", j)), "%"),
          ("Current Ratio", "Current assets / current liabilities", lambda j: (f("ca", j), f("cl", j)), "x"),
          ("Quick Ratio", "(Cash + receivables) / current liabilities", lambda j: (f"({f('cash',j)}+{f('ar',j)}+{f('par',j)})", f("cl", j)), "x"),
          ("Cash Ratio", "Cash / current liabilities", lambda j: (f("cash", j), f("cl", j)), "x"),
          ("Working Capital", "Current assets - current liabilities", lambda j: f"{f('ca',j)}-{f('cl',j)}", "CAD"),
          ("Debt / Equity", "Total debt / equity", lambda j: (f("c", j, "fin"), f("te", j)), "x"),
          ("Debt / Assets", "Total debt / total assets", lambda j: (f("c", j, "fin"), f("ta", j)), "x"),
          ("Interest Coverage", "EBIT / interest", lambda j: (f("ebit", j, "pt"), f("int", j, "pt")), "x"),
          ("DSCR", "(Cash from operations + interest) / (principal + interest)", lambda j: (f"({f('cfo',j)}+{f('int',j,'fin')})", f"({f('p',j,'fin')}+{f('int',j,'fin')})"), "x")]
    b = B(m, "rat", "Financial Ratios", "OUTPUT", "Monthly ratios. A zero or negative denominator gives N/A.", "One ratio; months across", "Ratio", len(RT) + 1)
    b.s("r", "Ratio", w=20).s("d", "Definition", w=44).grp("Forecast Months")
    for j in range(NM):
        b.l(f"p{j}", f"M{j+1}", None, "ratio", w=11)
    T = b.done(); T.freeze = 3
    T.rows = [{"r": "Period", "d": "", **{f"p{j}": f"={{cal.lab#{j}}}" for j in range(NM)}}]
    for i, (n, d, fn, u) in enumerate(RT, 1):
        r = {"r": n, "d": d}
        for j in range(NM):
            v = fn(j)
            x = '"N/A"' if v is None else v if u == "CAD" else f'IF({v[1]}<=0,"N/A",{v[0]}/{v[1]}' + ("-1)" if u == "g" else ")")
            r[f"p{j}"] = f'=IF({{p{j}#0}}="","",{G(x)})'
            T.cells[(i, f"p{j}")] = ("L", {"g": "pct", "%": "pct", "x": "x", "CAD": "CAD"}[u])
        T.rows.append(r)

    H = "MIN(36,MAX(1,N(Ctl_Hor)))"
    last = lambda t, k: f"INDEX({{{t}.{k}}},{H})"
    tot = lambda t, k: f"SUM(INDEX({{{t}.{k}}},1):INDEX({{{t}.{k}}},{H}))"
    summ = [("Selected Scenario", "=Ctl_Scen", None), ("Forecast Start", "=Ctl_Start", "month"), ("Horizon Months", "=Ctl_Hor", "int")]
    for lab, x in (("Revenue", tot("pt", "rev")), ("COGS", tot("pt", "cogs")), ("Gross Profit", tot("pt", "gp")), ("EBITDA", tot("pt", "ebitda")), ("Net Income", tot("fp", "ni")),
                   ("Closing Cash", last("fp", "cash")), ("Lowest Cash", last("fund", "low")), ("Peak Funding Gap", last("fund", "peak")), ("Closing Debt", last("fin", "c"))):
        summ.append((lab + " (full horizon)", "=" + G(x), "CAD"))
    for key, name, purp, items in (("ssum", "Scenario Summary", "Full-horizon results of the selected scenario. Change the scenario on Assumptions.", summ),
                                   ("rdy", "Model Readiness", "Overall readiness of the model.", [
                                       ("Overall Readiness", '=IF(Rdy_Fin=1,"READY","NOT READY")', None),
                                       ("Operations Readiness", '=IF(Rdy_Ops=1,"READY","NOT READY")', None),
                                       ("Standard Cost Readiness", '=IF(Rdy_Std=1,"READY","NOT READY")', None),
                                       ("Critical Checks Failed", '=COUNTIFS({chk.sev},"CRITICAL",{chk.val},"FAIL")', "int"),
                                       ("Warnings", '=COUNTIFS({chk.sev},"WARNING",{chk.val},"FAIL")', "int"),
                                       ("Build Mode", "=Ctl_Mode", None),
                                       ("External Use", '=IF(Ctl_Mode="DEMO","Illustrative only",IF(Rdy_Fin=1,"Internally consistent; requires accountant review","Not for use"))', None),
                                       ("First Funding Gap Month", "=" + G(f'IF({last("fund","first")}=0,"None",INDEX({{fund.m}},{last("fund","first")}))'), "month"),
                                       ("Lowest Cash", "=" + G(last("fund", "low")), "CAD"), ("Peak Funding Gap", "=" + G(last("fund", "peak")), "CAD")])):
        b = B(m, key, name, "OUTPUT", purp, "One measure", "Measure", len(items))
        b.s("k", "Measure", w=34).l("v", "Value", None, "value", w=44)
        T = b.done()
        for i, (k, v, fm) in enumerate(items):
            T.rows.append({"k": k, "v": v}); T.cells[(i, "v")] = ("L", fm)
