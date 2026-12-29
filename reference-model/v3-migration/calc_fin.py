from calc_ops import *


def monthly(m, key, sheet, purpose, cls="CALC"):
    b = B(m, key, sheet, cls, purpose, "One forecast month", "Month Index", NM, src="cal")
    b.l("i", "Month Index", "{cal.i@0}", "index").l("m", "Forecast Month", "{cal.m@0}", "month")
    return b


def ms(t, k, *extra):
    return sumifs(t, k, ("i", "{i}"), *extra)


def roll(first, p):
    return lambda i: first if i == 0 else p


OBI = {o[0]: i for i, o in enumerate(OB)}
ob = lambda a: f"{{obc.v#{OBI[a]}}}"
obs = lambda a: f"IF({{i}}={{obc.lag#{OBI[a]}}},{ob(a)},0)"


def build_fin(m):
    # ---------------- assets
    b = planm(m, "ac", "Asset Calc", "Depreciation parameters of each asset.", "asset")
    b.r("org").r("cp").grp("Timing").l("ex", "Is Existing", 'IF({org}="Existing",1,0)', "0/1")
    b.c("pi", "Purchase Index", f"IF({{ex}}=1,0,IF(ISNUMBER({{asset.m@0}}),{idx('{asset.m@0}')},0))", "index").c("si", "In-service Index", f"MAX(1,IF(ISNUMBER({{asset.svc@0}}),{idx('{asset.svc@0}')},1))", "index")
    b.c("payi", "Payment Index", "IF({ex}=1,0,{pi}+N({asset.lag@0}))", "index").c("di", "Disposal Index", f"IF(ISNUMBER({{asset.dm@0}}),{idx('{asset.dm@0}')},9999)", "index")
    b.grp("Parameters").c("cost", "Acquisition Cost", "N({asset.cost@0})", "CAD").c("res", "Residual Value", "N({asset.res@0})", "CAD").c("life", "Useful Life Months", "MAX(1,N({asset.life@0}))", "months")
    b.c("oad", "Opening Accumulated Depreciation", "IF({ex}=1,N({asset.oad@0}),0)", "CAD").c("dep", "Depreciable Amount", "MAX(0,{cost}-{res}-{oad})", "CAD").c("md", "Monthly Depreciation", "{dep}/{life}", "CAD")
    b.c("use", "Manufacturing Usage", "N({asset.use@0})", "%").c("nuse", "Non-manufacturing Usage", "1-{use}", "%").c("dp", "Disposal Proceeds", "N({asset.dp@0})", "CAD")
    b.v([srcbad("asset"), ("AND({ex}=0,OR({pi}<1,{pi}>Ctl_Hor))", "OUTSIDE HORIZON"), ("{oad}>{cost}-{res}", "DEPRECIATION EXCEEDS COST"), ("OR({di}<1,{di}<{pi})", "INVALID DISPOSAL MONTH")]).done()

    b = block(m, "dep", "Depreciation Calc", "Monthly straight-line depreciation and asset balances. Existing assets depreciate over the remaining life entered.", "One asset x month", "Asset ID + Month Index", "ac", "Asset ID")
    k = b.blk
    A = lambda c: f"{{ac.{c}{k}}}"
    cum = lambda off: f"MIN({A('dep')},{A('md')}*MAX(0,MIN({{i}}{off},{A('di')}-1)-{A('si')}+1))"
    b.r("cp", mode=k)
    b.grp("Assets").c("acq", "Acquisition", f"IF(AND({A('ex')}=0,{{i}}={A('pi')}),{A('cost')},0)", "CAD").c("g", "Closing Gross", f"IF(AND({{i}}>={A('pi')},{{i}}<{A('di')}),{A('cost')},0)", "CAD")
    b.grp("Depreciation").c("d", "Depreciation", f"{cum('')}-{cum('-1')}", "CAD").c("ad", "Closing Accumulated Depreciation", f"IF({{i}}<{A('di')},{A('oad')}+{cum('')},0)", "CAD").c("nbv", "Closing Net Book Value", "{g}-{ad}", "CAD")
    b.c("mfg", "Manufacturing Depreciation", f"{{d}}*{A('use')}", "CAD").c("non", "Non-manufacturing Depreciation", "{d}-{mfg}", "CAD")
    b.grp("Cash and Disposal").c("cash", "CAPEX Cash Payment", f"IF(AND({A('ex')}=0,{{i}}={A('payi')}),{A('cost')},0)", "CAD").c("pay", "CAPEX Payable", f"IF(AND({A('ex')}=0,{{i}}>={A('pi')},{{i}}<{A('payi')}),{A('cost')},0)", "CAD")
    b.c("proc", "Disposal Proceeds", f"IF({{i}}={A('di')},{A('dp')},0)", "CAD").c("gl", "Gain on Disposal", f"IF({{i}}={A('di')},{A('dp')}-({A('cost')}-{A('oad')}-{cum('')}),0)", "CAD")
    bdone(b)

    # ---------------- overhead
    b = calc(m, "sesc", "Session Calc", "Sessions and kitchen hours by cost pool.", "One production session", "Production Session ID", cap("ses"), src="ses")
    b.l("id", "Production Session ID", 'IF(OR({ses.id@0}="",{ses.st@0}<>"Active"),"",{ses.id@0})', "ID"); b.gate = "id"
    b.r("cp").c("i", "Month Index", f"IF(ISNUMBER({{ses.m@0}}),{idx('{ses.m@0}')},0)", "index").c("used", "In Use", "IF(COUNTIF({pc.ses},{id})>0,1,0)", "0/1")
    b.c("cnt", "Number of Sessions", "{used}*N({ses.cnt@0})", "sessions").c("h", "Kitchen Hours", "{used}*N({ses.h@0})", "hours").done()

    b = block(m, "oh", "Overhead Calc", "Variable and fixed overhead by cost pool and month, absorbed at normal capacity.", "One cost pool x month", "Cost Pool ID + Month Index", "soh", "Cost Pool ID")
    k = b.blk
    R = lambda cls, drv: sumifs("occ", "amt", ("cp", "{id}"), ("cls", f'"{cls}"'), ("drv", f'"{drv}"'), ("f", '"<="&{i}'), ("to", '">="&{i}'))
    b.grp("Drivers").c("nc", "Normal Capacity", f"N({{soh.nc{k}}})", "driver units").l("act", "Actual Driver", ms("pc", "drv", ("cp", "{id}")), "driver units")
    b.l("ns", "Sessions", ms("sesc", "cnt", ("cp", "{id}")), "sessions").l("kh", "Kitchen Hours", ms("sesc", "h", ("cp", "{id}")), "hours")
    b.grp("Variable Overhead").l("vr", "VOH Rate", R("VOH", "Gross units"), "CAD/unit").l("vs", "VOH per Session", R("VOH", "Sessions"), "CAD/session").l("vh", "VOH per Kitchen Hour", R("VOH", "Kitchen hours"), "CAD/hour")
    b.c("voh", "VOH Incurred", "IF({i}>Ctl_Hor,0,{vr}*{act}+{vs}*{ns}+{vh}*{kh})", "CAD").c("vu", "VOH per Driver Unit", "IF({act}>0,{voh}/{act},0)", "CAD/unit")
    b.grp("Fixed Overhead").l("fc", "Fixed Overhead Costs", R("FOH", "Month"), "CAD").l("md", "Manufacturing Depreciation", ms("dep", "mfg", ("cp", "{id}")), "CAD")
    b.c("foh", "Fixed Overhead Incurred", "IF({i}>Ctl_Hor,0,{fc}+{md})", "CAD").c("rate", "Absorption Rate", "IF(MAX({nc},{act})>0,{foh}/MAX({nc},{act}),0)", "CAD/unit")
    b.c("al", "Fixed Overhead Allocated", "{rate}*{act}", "CAD").c("un", "Fixed Overhead Unallocated", "{foh}-{al}", "CAD")
    b.v([("AND({foh}>0,{nc}<=0)", "NO NORMAL CAPACITY")])
    bdone(b)

    # ---------------- forecast UPC
    b = mirror(m, "fupc", "Forecast UPC", "Forecast manufacturing cost of each operational key.", "qty", "FALSE()")
    for c in ("i", "pool", "prd", "cp", "gq", "abq", "sq", "drv"):
        b.r(c)
    b.l("rv", "Recipe Version ID", at("rvc", "id", "{qty.vr@0}"), "ID")
    b.grp("Manufacturing Cost").l("dmu", "Material Cost per Gross Unit", f"IF({{qty.vr@0}}=0,0,INDEX({{rdm.u}},({{qty.vr@0}}-1)*{NM}+MAX(1,MIN({NM},{{i}}))))", "CAD/unit").c("dm", "Direct Materials", "{gq}*{dmu}", "CAD")
    b.l("dl", "Direct Labour", "SUMIF({la.g},{qty.g@0},{la.dir})", "CAD").l("il", "Indirect Labour", "SUMIF({la.g},{qty.g@0},{la.ind})", "CAD")
    ohr = f"({{supc.cr@X}}-1)*{NM}+MAX(1,MIN({NM},{{i}}))".replace("{supc.cr@X}", "INDEX({supc.cr},{qty.pr@0})")
    b.c("voh", "Variable Overhead", f"IF({{drv}}=0,0,{{drv}}*INDEX({{oh.vu}},{ohr}))", "CAD").c("foh", "Fixed Overhead", f"IF({{drv}}=0,0,{{drv}}*INDEX({{oh.rate}},{ohr}))", "CAD")
    b.c("pg", "Pre-inspection Packaging", "IF({gq}=0,0,{gq}*" + ms("prq", "u", ("dk", '{prd}&"|Gross production"')) + ")", "CAD")
    b.c("ps", "Post-inspection Packaging", "IF({sq}=0,0,{sq}*" + ms("prq", "u", ("dk", '{prd}&"|Sellable production"')) + ")", "CAD").c("pk", "Production Packaging", "{pg}+{ps}", "CAD")
    b.c("tot", "Total Manufacturing Cost", "{dm}+{dl}+{il}+{voh}+{foh}+{pk}", "CAD")
    b.grp("Absorption").c("abs", "Abnormal Share", "IF({gq}>0,{abq}/{gq},0)", "%").c("ab", "Abnormal Loss Cost", "({tot}-{ps})*{abs}", "CAD")
    b.c("un", "Unabsorbed Cost", "IF({sq}=0,{tot}-{ab},0)", "CAD").c("al", "Allocated Manufacturing Cost", "{tot}-{ab}-{un}", "CAD").c("u", "Cost per Sellable Unit", "IF({sq}>0,{al}/{sq},0)", "CAD/unit")
    b.grp("Cost per Sellable Unit").c("udm", "DM per Sellable", "IF({sq}>0,{dm}*(1-{abs})/{sq},0)", "CAD/unit").c("udl", "DL per Sellable", "IF({sq}>0,{dl}*(1-{abs})/{sq},0)", "CAD/unit")
    b.c("uoh", "Overhead per Sellable", "IF({sq}>0,({il}+{voh}+{foh})*(1-{abs})/{sq},0)", "CAD/unit").c("upk", "Packaging per Sellable", "{u}-{udm}-{udl}-{uoh}", "CAD/unit").c("uvar", "Variable Cost per Sellable", "IF({sq}>0,{udm}+{voh}*(1-{abs})/{sq}+{upk},0)", "CAD/unit")
    b.v([srcbad("qty")]).done()

    b = mirror(m, "pcogs", "Product COGS Calc", "Splits forecast manufacturing cost between units sold and units disposed.", "fupc", "FALSE()")
    for c in ("i", "pool", "prd", "u"):
        b.r(c)
    b.grp("Disposition").r("sold", src="qty").r("disp", src="qty").c("sc", "Sold Manufacturing Cost", "{sold}*{u}", "CAD").c("dc", "Disposal Cost", "{disp}*{u}", "CAD")
    b.grp("Sold Cost Detail").c("sdm", "Sold DM", "{sold}*{fupc.udm@0}", "CAD").c("sdl", "Sold DL", "{sold}*{fupc.udl@0}", "CAD").c("soh", "Sold Overhead", "{sold}*{fupc.uoh@0}", "CAD").c("spk", "Sold Packaging", "{sold}*{fupc.upk@0}", "CAD")
    b.c("var", "Variable Cost Sold and Disposed", "({sold}+{disp})*{fupc.uvar@0}", "CAD")
    b.v([srcbad("fupc")]).done()

    b = mirror(m, "scogs", "Sales COGS Calc", "Forecast cost of the products consumed by each sales line.", "exp", "FALSE()")
    for c in ("i", "sku", "prd", "ap", "okr"):
        b.r(c)
    b.grp("Cost").l("u", "Cost per Sellable Unit", at("fupc", "u", "{okr}", 0), "CAD/unit").c("sc", "Sold Manufacturing Cost", "{ap}*{u}", "CAD")
    b.c("var", "Variable Cost", f"{{ap}}*{at('fupc','uvar','{okr}',0)}", "CAD").c("sp", "Sale Packaging", "{ap}*" + ms("prq", "u", ("dk", '{prd}&"|Physical units sold"')), "CAD")
    b.v([srcbad("exp")]).done()

    b = mirror(m, "sm", "Sales Margin Calc", "Revenue, cost and margin of each sales line.", "rev", "FALSE()")
    for c in ("i", "act", "chn", "sku", "aq", "rev", "fee"):
        b.r(c)
    E = lambda c: (lambda i: f"SUM({{{c}#{i*S4}}}:{{{c}#{i*S4+S4-1}}})")
    b.grp("Cost").l("sc", "Sold Manufacturing Cost", E("scogs.sc"), "CAD").l("var", "Variable Manufacturing Cost", E("scogs.var"), "CAD")
    b.c("sp", "Sale Packaging", lambda i: E("scogs.sp")(i) + "+N({aq})*" + ms("prq", "u", ("dk", '{sku}&"|SKU units sold"')) + "+{rev.ord@0}*" + ms("prq", "uo", ("dk", '{sku}&"|Orders"')), "CAD")
    b.c("dc", "Direct Cost", "{sc}+{sp}", "CAD").grp("Margin").c("gp", "Gross Profit", "{rev}-{dc}", "CAD").c("cm", "Contribution Margin", "{rev}-{var}-{sp}-{fee}", "CAD").done()

    b = monthly(m, "mcogs", "Monthly COGS", "Monthly manufacturing cost reconciliation and cost of goods sold.")
    b.grp("Revenue").l("rev", "Draft Revenue", ms("rev", "rev"), "CAD").l("rrev", "Requested Revenue", ms("rev", "rrev"), "CAD")
    b.grp("Cost Incurred").l("dm", "Direct Materials Consumed", ms("mrq", "val"), "CAD").l("pay", "Manufacturing Payroll", ms("pay", "mfg"), "CAD")
    b.l("voh", "Variable Overhead Incurred", ms("oh", "voh"), "CAD").l("foh", "Fixed Overhead Incurred", ms("oh", "foh"), "CAD").c("oh", "Overhead Incurred", "{voh}+{foh}", "CAD").l("md", "Manufacturing Depreciation", ms("dep", "mfg"), "CAD")
    b.l("pk", "Production Packaging Consumed", ms("prq", "val", ("stg", '"Production"')), "CAD").c("inc", "Manufacturing Cost Incurred", "{dm}+{pay}+{oh}+{pk}", "CAD")
    b.grp("Cost of Goods Sold").l("sdm", "Sold DM", ms("pcogs", "sdm"), "CAD").l("sdl", "Sold DL", ms("pcogs", "sdl"), "CAD").l("soh", "Sold Overhead", ms("pcogs", "soh"), "CAD").l("spk", "Sold Packaging", ms("pcogs", "spk"), "CAD")
    b.l("sc", "Sold Manufacturing Cost", ms("pcogs", "sc"), "CAD").l("dc", "Disposal Cost", ms("pcogs", "dc"), "CAD").l("ab", "Abnormal Loss Cost", ms("fupc", "ab"), "CAD")
    b.l("uf", "Unallocated Fixed Overhead", ms("oh", "un"), "CAD").l("up", "Unallocated Payroll", ms("pay", "un"), "CAD").l("ub", "Unabsorbed Manufacturing Cost", ms("fupc", "un"), "CAD")
    b.l("sp", "Sale Packaging", ms("prq", "val", ("stg", '"Sale"')), "CAD").l("mdsp", "Material Disposal", ms("inv", "dv"), "CAD")
    b.c("cogs", "Total COGS", "{sc}+{dc}+{ab}+{uf}+{up}+{ub}+{sp}+{mdsp}", "CAD").c("gp", "Gross Profit", "{rev}-{cogs}", "CAD")
    b.grp("Cost Behaviour").l("var", "Variable Cost", ms("pcogs", "var") + "+{sp}+{mdsp}+{ab}", "CAD")
    b.c("fix", "Fixed Manufacturing Cost", "{cogs}-{var}", "CAD")
    b.grp("Reconciliation").c("rd", "Reconciliation Difference", "{inc}-({sc}+{dc}+{ab}+{uf}+{up}+{ub})", "CAD").l("al", "Allocated Manufacturing Cost", ms("fupc", "tot"), "CAD")
    b.c("pd", "Payroll Difference", "{pay}-{up}-" + ms("fupc", "dl") + "-" + ms("fupc", "il"), "CAD")
    b.c("id", "Inventory Issue Difference", ms("inv", "tcv") + "-{dm}-{pk}-{sp}", "CAD")
    b.l("bsc", "Bridge Sold Cost", ms("sm", "sc"), "CAD").c("bd", "Bridge Difference", "ABS({bsc}-{sc})+ABS(" + ms("sm", "sp") + "-{sp})", "CAD")
    b.v([("ABS({rd})>0.01", "RECONCILIATION FAIL"), ("ABS({al}+{uf}+{up}-{inc})>0.01", "ALLOCATION FAIL"), ("ABS({pd})>0.01", "PAYROLL FAIL"), ("ABS({id})>0.01", "INVENTORY FAIL"), ("{bd}>0.01", "BRIDGE FAIL")])
    b.grp("Validated").l("ok", "Operations Ready", "{mr.ops@0}", "0/1").c("vrev", "Validated Revenue", 'IF({ok}=1,{rev},"NOT READY")', "CAD").done()

    # ---------------- opex
    b = planm(m, "oxc", "OPEX Calc", "Resolves each planned expense.", "oxp")
    for c in ("oc", "act", "chn", "type"):
        b.r(c)
    b.grp("Amount").l("cr", "Cost Row", find("occ", "id", "{oc}"), "row").l("cls", "Classification", at("occ", "cls", "{cr}")).l("beh", "Behaviour", at("occ", "beh", "{cr}")).l("ma", "Master Amount", at("occ", "amt", "{cr}", 0), "CAD")
    b.r("q").r("ro").r("fo")
    b.c("rep", "Replaces Recurring", 'IF(OR({type}="Replacement Override",AND({type}="Confirm Recurring",OR({fo}<>"",{ro}<>""))),1,0)', "0/1")
    b.c("amt", "Resolved Amount", 'IF(AND({type}="Confirm Recurring",{rep}=0),0,IF({fo}<>"",{fo},IF({ro}<>"",N({q})*{ro},IF({q}<>"",{q}*N({ma}),N({ma})))))', "CAD")
    b.c("var", "Variable Amount", 'IF({beh}="Variable",{amt},0)', "CAD").c("g", "Cost Grain", '{oc}&"|"&{i}', "key")
    b.v([srcbad("oxp"), ooh(), ("{cr}=0", "COST NOT IN SCOPE"), (f'{at("occ","oh","{cr}",0)}=1', "OVERHEAD NOT ALLOWED"), (f'AND({{type}}<>"Additional",{at("occ","rec","{cr}")}<>"Recurring")', "NOT A RECURRING COST"),
         ('AND({rep}=1,COUNTIFS({g*},{g},{rep*},1)>1)', "DUPLICATE REPLACEMENT")]).done()

    b = block(m, "rox", "Recurring OPEX Calc", "Recurring operating expenses by month.", "One operating cost x month", "Operating Cost ID + Month Index", "occ", "Operating Cost ID")
    k = b.blk
    b.r("cls", mode=k).c("on", "In Effect", f'IF(AND({{occ.oh{k}}}=0,{{occ.rec{k}}}="Recurring",{{i}}>={{occ.f{k}}},{{i}}<={{occ.to{k}}},{{i}}<=Ctl_Hor),1,0)', "0/1")
    b.l("rep", "Replaced", 'IF({on}=0,0,COUNTIFS({oxc.g},{id}&"|"&{i},{oxc.rep},1))', "count").c("amt", "Recurring Amount", f"IF(AND({{on}}=1,{{rep}}=0),N({{occ.amt{k}}}),0)", "CAD")
    b.c("var", "Variable Amount", f'IF({{occ.beh{k}}}="Variable",{{amt}},0)', "CAD")
    bdone(b)

    b = monthly(m, "mox", "Monthly OPEX", "Monthly operating expenses.")
    b.grp("Expenses").l("rec", "Recurring OPEX", ms("rox", "amt"), "CAD").l("pl", "Planned OPEX", ms("oxc", "amt"), "CAD")
    for c, h in (("sell", "Selling Expense"), ("ga", "General and Administrative"), ("oth", "Other Operating Expense")):
        b.l(c, h, ms("rox", "amt", ("cls", f'"{h}"')) + "+" + ms("oxc", "amt", ("cls", f'"{h}"')), "CAD")
    b.l("spay", "Selling Payroll", ms("pay", "tot", ("cls", '"Selling"')), "CAD").l("apay", "Administrative Payroll", ms("pay", "tot", ("cls", '"Administrative"')), "CAD").l("fee", "Processing Fees", ms("rev", "fee"), "CAD")
    b.grp("Totals").c("ox", "OPEX excluding Depreciation", "{rec}+{pl}+{spay}+{apay}+{fee}", "CAD").c("var", "Variable OPEX", ms("rox", "var") + "+" + ms("oxc", "var") + "+{fee}", "CAD")
    b.l("dep", "Non-manufacturing Depreciation", ms("dep", "non"), "CAD").c("tot", "Total OPEX", "{ox}+{dep}", "CAD").done()

    # ---------------- debt
    b = planm(m, "lc", "Loan Calc", "Repayment parameters of each loan.", "loan")
    b.r("org").r("meth").grp("Parameters").c("ex", "Is Existing", 'IF({org}="Existing",1,0)', "0/1").c("di", "Start Index", f"IF({{ex}}=1,1,IF(ISNUMBER({{loan.m@0}}),{idx('{loan.m@0}')},1))", "index")
    b.c("amt", "Principal Amount", "N({loan.amt@0})", "CAD").c("rate", "Annual Interest Rate", "N({loan.rate@0})", "%").c("r", "Monthly Rate", "{rate}/12", "%")
    b.c("term", "Loan Term Months", "MAX(1,N({loan.term@0}))", "months").c("gr", "Principal Grace Months", "N({loan.gr@0})", "months").c("np", "Repayment Months", "MAX(1,{term}-{gr})", "months")
    b.c("pmt", "Level Payment", 'IF({meth}="Equal payment",PMT({r},{np},-{amt}),0)', "CAD").c("fee", "Financing Fees", "N({loan.fee@0})", "CAD").c("capf", "Capitalize Fee", 'IF({loan.ft@0}="Capitalize and Amortize",1,0)', "0/1")
    b.l("sch", "Scheduled Total", "SUMIF({lsc.loan},{id},{lsc.amt})", "CAD")
    b.v([srcbad("loan"), ("AND({ex}=0,OR({di}<1,{di}>Ctl_Hor))", "OUTSIDE HORIZON"), ('AND({meth}="Custom",ABS({sch}-{amt})>0.01)', "SCHEDULE DOES NOT REPAY PRINCIPAL")]).done()

    b = mirror(m, "lsc", "Loan Schedule Calc", "Scheduled custom repayments for loans in scope.", "sched", 'OR({sched.st@0}<>"Active",COUNTIF({lc.id},{sched.loan@0})=0)')
    b.r("loan").r("amt").c("i", "Month Index", f"IF(ISNUMBER({{sched.m@0}}),{idx('{sched.m@0}')},0)", "index")
    b.v([srcbad("sched"), (f"{{i}}<INDEX({{lc.di}},MATCH({{loan}},{{lc.id}},0))", "REPAYMENT BEFORE DRAWDOWN")]).done()

    b = block(m, "debt", "Debt Calc", "Monthly principal, interest and fees for each loan.", "One loan x month", "Loan ID + Month Index", "lc", "Loan ID")
    k = b.blk
    A = lambda c: f"{{lc.{c}{k}}}"

    def bal(off):
        t = f"({{i}}{off}-{A('di')}+1)"
        j = f"MAX(0,MIN({A('np')},{t}-{A('gr')}))"
        return (f'IF({t}<1,0,MAX(0,IF({A("meth")}="Equal principal",{A("amt")}*(1-{j}/{A("np")}),IF({A("meth")}="Equal payment",IF({j}>={A("np")},0,FV({A("r")},{j},{A("pmt")},-{A("amt")})),'
                f'IF({A("meth")}="Interest only",IF({t}>={A("term")},0,{A("amt")}),{A("amt")}-SUMIFS({{lsc.amt}},{{lsc.loan}},{{id}},{{lsc.i}},"<="&{{i}}{off}))))))')
    b.grp("Principal").c("t", "Loan Month", f"{{i}}-{A('di')}+1", "index").c("o", "Opening Principal", f"IF(AND({A('ex')}=1,{{i}}=1),{A('amt')},{bal('-1')})", "CAD")
    b.c("dr", "Drawdown", f"IF(AND({A('ex')}=0,{{t}}=1),{A('amt')},0)", "CAD").c("c", "Closing Principal", bal(""), "CAD").c("p", "Principal Repayment", "{o}+{dr}-{c}", "CAD")
    b.c("cur", "Current Portion", f"{{c}}-{bal('+12')}", "CAD")
    b.grp("Interest and Fees").c("int", "Interest", f"({{o}}+{{dr}})*{A('r')}", "CAD").c("fc", "Fees Paid", f"IF({{t}}=1,{A('fee')},0)", "CAD")
    b.c("am", "Deferred Fee Amortization", f"IF(AND({A('capf')}=1,{{t}}>=1,{{t}}<={A('term')}),{A('fee')}/{A('term')},0)", "CAD").c("fe", "Fee Expense", f"IF({A('capf')}=1,{{am}},{{fc}})", "CAD")
    b.c("df", "Deferred Fees", f"IF(AND({A('capf')}=1,{{t}}>=1),MAX(0,{A('fee')}*(1-{{t}}/{A('term')})),0)", "CAD")
    b.v([("{p}<-0.01", "NEGATIVE REPAYMENT")])
    bdone(b)

    b = planm(m, "ownc", "Owner Financing Calc", "Owner transactions in scope.", "own")
    b.r("type").r("amt").v([srcbad("own"), ooh()]).done()

    b = monthly(m, "fin", "Financing Calc", "Monthly debt and owner financing totals.")
    b.grp("Debt")
    for c, h in (("dr", "Drawdown"), ("p", "Principal Repayment"), ("int", "Interest"), ("c", "Closing Debt"), ("cur", "Current Debt"), ("fc", "Fees Paid"), ("am", "Deferred Fee Amortization"), ("fe", "Fee Expense"), ("df", "Deferred Fees")):
        b.l(c, h, ms("debt", c), "CAD")
    b.grp("Owner").l("con", "Owner Contributions", ms("ownc", "amt", ("type", '"Contribution"')), "CAD").l("dis", "Owner Distributions", ms("ownc", "amt", ("type", '"Distribution"')), "CAD").done()

    # ---------------- opening
    b = calc(m, "obc", "Opening Balance Calc", "Resolved opening balances and settlement timing.", "One opening account", "Account ID", len(OB))
    b.l("id", "Account ID", "{ob.id@0}", "ID").l("name", "Account Category", "{ob.name@0}", w=26).s("sg", "Sign", "index")
    b.grp("Balance").l("inp", "Entered Amount", '{ob.v@0}', "CAD").l("v", "Resolved Amount", None, "CAD").c("sv", "Signed Amount", "{sg}*{v}", "CAD").l("lag", "Settlement Month Index", "N({ob.lag@0})", "index")
    b.v([(miss("inp"), "MISSING AMOUNT"), ('AND({ob.srcn@0}="Entered here",{v}<0,{id}<>"OA-RE",{id}<>"OA-CASH",{id}<>"OA-TAX")', "NEGATIVE AMOUNT"),
         (f'AND({{v}}<>0,{{lag}}=0,OR({{id}}="OA-AR",{{id}}="OA-PAR",{{id}}="OA-AP",{{id}}="OA-TAX",{{id}}="OA-ITAX"))', "MISSING SETTLEMENT MONTH")])
    T = b.done()
    der = {"OA-INV": "=SUM({oinv.v})", "OA-FA": "=SUMIF({ac.ex},1,{ac.cost})", "OA-AD": "=SUM({ac.oad})", "OA-DEBT": "=SUMIF({lc.ex},1,{lc.amt})"}
    for i, (a, n, sg, d, s) in enumerate(OB):
        r = {"sg": sg, "v": der.get(a, "=N({inp})")}
        if d:
            r["inp"] = 0
            T.cells[(i, "inp")] = ("S", "CAD")
        else:
            T.cells[(i, "v")] = ("C", "CAD")
        T.rows.append(r)

    # ---------------- working capital
    b = monthly(m, "wc", "Working Capital Calc", "Monthly receivables, payables and inventory.")
    b.grp("Customer Receivables").c("oar", "Opening Customer AR", roll(ob("OA-AR"), "{ar@-1}"), "CAD").l("inv", "Customer Invoices", ms("rev", "gi", ("proc", "0")), "CAD")
    b.l("col", "Customer Collections", sumifs("rev", "gi", ("ci", "{i}"), ("proc", "0")) + "+" + obs("OA-AR"), "CAD").c("ar", "Customer AR", "{oar}+{inv}-{col}", "CAD")
    b.grp("Processor Receivables").c("opar", "Opening Processor Receivables", roll(ob("OA-PAR"), "{par@-1}"), "CAD").l("pinv", "Processed Sales", ms("rev", "gi", ("proc", "1")), "CAD")
    b.l("pcol", "Processor Settlements", sumifs("rev", "gi", ("ci", "{i}"), ("proc", "1")) + "+" + obs("OA-PAR"), "CAD").c("par", "Processor Receivables", "{opar}+{pinv}-{pcol}", "CAD")
    b.grp("Payables").c("oap", "Opening Accounts Payable", roll(ob("OA-AP"), "{ap@-1}"), "CAD").l("sinv", "Supplier Invoices", ms("pu", "gi"), "CAD")
    b.l("spay", "Supplier Payments", sumifs("pu", "gi", ("pi", "{i}")) + "+" + obs("OA-AP"), "CAD").c("ap", "Accounts Payable", "{oap}+{sinv}-{spay}", "CAD")
    b.grp("Inventory").c("oinv", "Opening Inventory", roll(ob("OA-INV"), "{tinv@-1}"), "CAD").l("pkinv", "Packaging Inventory", ms("inv", "cv", ("type", '"Packaging"')), "CAD")
    b.l("tinv", "Total Inventory", ms("inv", "cv"), "CAD").c("rinv", "Raw Material Inventory", "{tinv}-{pkinv}", "CAD").done()

    b = monthly(m, "pt", "Pre-Tax Profit Calc", "Monthly profit before income tax.")
    b.grp("Profit").r("rev", "Revenue", src="mcogs").r("cogs", src="mcogs").r("gp", src="mcogs").r("ox", src="mox").r("dep", src="mox").r("tot", src="mox")
    b.c("ebit", "EBIT", "{gp}-{tot}", "CAD").r("md", src="mcogs").c("ebitda", "EBITDA", "{ebit}+{dep}+{md}", "CAD")
    b.r("int", "Interest Expense", src="fin").r("fe", "Financing Fee Expense", src="fin").l("gl", "Gain on Disposal", ms("dep", "gl"), "CAD").c("ebt", "EBT", "{ebit}-{int}-{fe}+{gl}", "CAD").done()

    b = monthly(m, "tx", "Tax Calc", "Monthly sales tax and income tax. Income tax accrues on cumulative pre-tax profit.")
    lag = lambda c, L: f"IF({{i}}>{L},INDEX({{{c}*}},{{i}}-{L}),0)"
    b.grp("Sales Tax").l("ot", "Output Tax", ms("rev", "ot"), "CAD").l("rt", "Recoverable Purchase Tax", ms("pu", "rt"), "CAD").l("nt", "Non-recoverable Purchase Tax", ms("pu", "nt"), "CAD")
    b.c("net", "Net Sales Tax", "{ot}-{rt}", "CAD").c("ost", "Opening Sales Tax", roll(ob("OA-TAX"), "{st@-1}"), "CAD").c("rem", "Sales Tax Remittance", lag("net", "Ctl_LagSales") + "+" + obs("OA-TAX"), "CAD").c("st", "Sales Tax Payable", "{ost}+{net}-{rem}", "CAD")
    b.grp("Income Tax").r("ebt", src="pt").c("cum", "Cumulative EBT", roll("{ebt}", "{cum@-1}+{ebt}"), "CAD")
    b.c("ctax", "Cumulative Tax", 'IF(Ctl_Entity="Corporate",MAX(0,{cum})*N(Ctl_TaxInc),0)', "CAD").c("it", "Income Tax Expense", roll("{ctax}", "{ctax}-{ctax@-1}"), "CAD")
    b.c("oit", "Opening Income Tax", roll(ob("OA-ITAX"), "{itp@-1}"), "CAD").c("ipaid", "Income Tax Paid", lag("it", "Ctl_LagInc") + "+" + obs("OA-ITAX"), "CAD").c("itp", "Income Tax Payable", "{oit}+{it}-{ipaid}", "CAD")
    b.c("tt", "Total Tax Payable", "{st}+{itp}", "CAD").done()

    b = monthly(m, "fp", "Financial Position Calc", "Integrates cash flow and balance sheet from the schedules.")
    b.grp("Cash Flow").c("oc", "Opening Cash", roll(ob("OA-CASH"), "{cash@-1}"), "CAD").c("ni", "Net Income", "{pt.ebt@0}-{tx.it@0}", "CAD").c("da", "Depreciation Add-back", "{pt.dep@0}+{pt.md@0}", "CAD")
    b.r("am", src="fin").c("gla", "Less Gain on Disposal", "-{pt.gl@0}", "CAD")
    b.c("dar", "Change in Customer AR", "{wc.oar@0}-{wc.ar@0}", "CAD").c("dpar", "Change in Processor Receivables", "{wc.opar@0}-{wc.par@0}", "CAD").c("dinv", "Change in Inventory", "{wc.oinv@0}-{wc.tinv@0}", "CAD")
    b.c("dap", "Change in Accounts Payable", "{wc.ap@0}-{wc.oap@0}", "CAD").c("dtax", "Change in Tax Payable", "{tx.tt@0}-{tx.ost@0}-{tx.oit@0}", "CAD")
    b.c("cfo", "Cash from Operations", "SUM({ni}:{dtax})", "CAD")
    b.l("capex", "CAPEX Payments", "-" + ms("dep", "cash"), "CAD").l("proc", "Disposal Proceeds", ms("dep", "proc"), "CAD").c("cfi", "Cash from Investing", "{capex}+{proc}", "CAD")
    b.r("dr", "Loan Drawdowns", src="fin").c("prin", "Principal Repayments", "-{fin.p@0}", "CAD").c("dfee", "Capitalized Fees Paid", "{fin.fe@0}-{fin.am@0}-{fin.fc@0}", "CAD")
    b.r("con", src="fin").c("dis", "Owner Distributions", "-{fin.dis@0}", "CAD").c("cff", "Cash from Financing", "SUM({dr}:{dis})", "CAD")
    b.c("ncc", "Net Cash Change", "{cfo}+{cfi}+{cff}", "CAD").c("cash", "Closing Cash", "{oc}+{ncc}", "CAD")
    b.c("direct", "Direct Cash Check", "{wc.col@0}+{wc.pcol@0}-{wc.spay@0}-{mcogs.pay@0}-({mcogs.oh@0}-{mcogs.md@0})-{pt.ox@0}-{pt.int@0}-({fin.fe@0}-{fin.am@0})-{tx.rem@0}-{tx.ipaid@0}-{cfo}", "CAD")
    b.grp("Assets").r("ar", src="wc").r("par", src="wc").r("rinv", src="wc").r("pkinv", src="wc").c("ca", "Current Assets", "{cash}+{ar}+{par}+{rinv}+{pkinv}", "CAD")
    b.l("gfa", "Gross Fixed Assets", ms("dep", "g"), "CAD").l("ad", "Accumulated Depreciation", "-" + ms("dep", "ad"), "CAD").c("nfa", "Net Fixed Assets", "{gfa}+{ad}", "CAD").r("df", src="fin").c("ta", "Total Assets", "{ca}+{nfa}+{df}", "CAD")
    b.grp("Liabilities").r("ap", src="wc").l("cpay", "CAPEX Payable", ms("dep", "pay"), "CAD").r("st", src="tx").r("itp", src="tx").r("cur", src="fin")
    b.c("cl", "Current Liabilities", "SUM({ap}:{cur})", "CAD").c("ltd", "Long-term Debt", "{fin.c@0}-{cur}", "CAD").c("tl", "Total Liabilities", "{cl}+{ltd}", "CAD")
    b.grp("Equity").c("eq", "Contributed Capital", roll(ob("OA-EQUITY") + "+{con}", "{eq@-1}+{con}"), "CAD").c("re", "Retained Earnings", roll(ob("OA-RE") + "+{ni}+{dis}", "{re@-1}+{ni}+{dis}"), "CAD")
    b.c("te", "Total Equity", "{eq}+{re}", "CAD").c("tle", "Total Liabilities and Equity", "{tl}+{te}", "CAD").c("diff", "Balance Difference", "{ta}-{tle}", "CAD")
    b.v([("ABS({diff})>0.01", "BALANCE SHEET OUT OF BALANCE"), ("ABS({direct})>0.01", "CASH FLOW MISMATCH")]).done()
