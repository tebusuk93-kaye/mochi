from calc_ops import *


def monthly(m, key, sheet, purpose, cls="CALC"):
    b = B(m, key, sheet, cls, purpose, "One forecast month", "Month Index", NM, src="cal")
    b.l("i", "Month Index", "{cal.i@0}", "index").l("m", "Forecast Month", "{cal.m@0}", "month")
    return b


def ms(t, k, *extra):
    return sumifs(t, k, ("i", "{i}"), *extra)


def pkm(c, t, d):
    return f'SUMIF({{prq.dk}},{{{t}}}&"|{d}|"&{{i}},{{prq.{c}}})'


def roll(first, p):
    return lambda i: first if i == 0 else p


OBI = {o[0]: i for i, o in enumerate(OB)}
RATIOS = [("Revenue Growth", "Revenue / prior month revenue - 1", ("pt.rev", "pt.rev"), "g"),
          ("Gross Margin", "Gross profit / revenue", ("pt.gp", "pt.rev"), "%"),
          ("EBITDA Margin", "EBITDA / revenue", ("pt.ebitda", "pt.rev"), "%"),
          ("EBIT Margin", "EBIT / revenue", ("pt.ebit", "pt.rev"), "%"),
          ("Net Margin", "Net income / revenue", ("fp.ni", "pt.rev"), "%"),
          ("Return on Assets", "Monthly net income / closing assets", ("fp.ni", "fp.ta"), "%"),
          ("Return on Equity", "Monthly net income / closing equity", ("fp.ni", "fp.te"), "%"),
          ("Current Ratio", "Current assets / current liabilities", ("fp.ca", "fp.cl"), "x"),
          ("Quick Ratio", "(Cash + receivables) / current liabilities", ("anl.qa", "fp.cl"), "x"),
          ("Cash Ratio", "Cash / current liabilities", ("fp.cash", "fp.cl"), "x"),
          ("Working Capital", "Current assets - current liabilities", ("fp.ca", "fp.cl"), "CAD"),
          ("Debt / Equity", "Total debt / equity", ("fin.c", "fp.te"), "x"),
          ("Debt / Assets", "Total debt / total assets", ("fin.c", "fp.ta"), "x"),
          ("Interest Coverage", "EBIT / interest", ("pt.ebit", "pt.int"), "x"),
          ("DSCR", "(Cash from operations + interest paid) / (principal + interest paid)", ("anl.dsa", "anl.ds"), "x")]
obk = lambda a, k: f'SUMIF({{obc.id}},"{a}",{{obc.{k}}})'
ob = lambda a: obk(a, "v")
obs = lambda a: f"IF({{i}}={obk(a, 'lag')},{ob(a)},0)"
obd = lambda a: f"IF({{i}}={obk(a, 'lag')},{obk(a, 'inp')},0)+" + sumifs("oidc", "amt", ("i", "{i}"), ("type", '"' + {x: y for y, x in OINV_ACC}[a] + '"'))


def expense(b, base):
    """Tax and payment timing of an expense. Needs tr, trs, lag, days, adv, d."""
    b.c("rt", "Recoverable Tax", f"{{{base}}}*{{tr}}*{{trs}}", "CAD").c("nt", "Non-recoverable Tax", f"{{{base}}}*{{tr}}-{{rt}}", "CAD")
    b.c("amt", "Expense Amount", f"{{{base}}}+{{nt}}", "CAD").c("gross", "Gross Payable", "{amt}+{rt}", "CAD")
    b.c("pi", "Payment Index", f'IF(N({{adv}})>0,{{i}}-{{adv}},IF(N({{days}})>0,{idx("({d}+{days})")},{{i}}+N({{lag}})))', "index")


def build_fin(m):
    # ---------------- assets
    b = planm(m, "ac", "Asset Calc", "Depreciation parameters of each asset.", "asset")
    b.r("org").r("cp").grp("Timing").c("ex", "Is Existing", 'IF({org}="Existing",1,0)', "0/1")
    b.c("pi", "Purchase Index", f"IF({{ex}}=1,0,IF(ISNUMBER({{asset.m@0}}),{idx('{asset.m@0}')},0))", "index").c("si", "In-service Index", f"MAX(1,IF(ISNUMBER({{asset.svc@0}}),{idx('{asset.svc@0}')},1))", "index")
    b.l("d", "Purchase Date", 'IF(ISNUMBER({asset.dt@0}),{asset.dt@0},IF(ISNUMBER({asset.m@0}),{asset.m@0},""))', "date").l("tmr", "Terms Row", 'IF({asset.terms@0}="",0,' + find("terms", "id", "{asset.terms@0}") + ")", "row")
    b.l("lag", "Lag Months", f'IF({{tmr}}=0,N({{asset.lag@0}}),N(INDEX({{terms.lag}},{{tmr}})))', "months").l("days", "Settlement Days", atn("terms", "days", "{tmr}"), "days")
    b.c("payi", "Payment Index", f"IF({{ex}}=1,0,IF(ISNUMBER({{days}}),{idx('(N({d})+{days})')},{{pi}}+{{lag}}))", "index").c("di", "Disposal Index", f"IF(ISNUMBER({{asset.dm@0}}),{idx('{asset.dm@0}')},9999)", "index")
    b.grp("Tax").r("tax"); taxlook(b, "tax", "{d}")
    b.c("net", "Cost before Tax", "N({asset.cost@0})", "CAD").c("rt", "Recoverable Tax", "IF({ex}=1,0,{net}*{tr}*{trs})", "CAD").c("nt", "Non-recoverable Tax", "IF({ex}=1,0,{net}*{tr}-{rt})", "CAD")
    b.grp("Parameters").c("cost", "Acquisition Cost", "{net}+{nt}", "CAD").c("res", "Residual Value", "N({asset.res@0})", "CAD").c("life", "Useful Life Months", "MAX(1,N({asset.life@0}))", "months")
    b.c("oad", "Opening Accumulated Depreciation", "IF({ex}=1,N({asset.oad@0}),0)", "CAD").c("dep", "Depreciable Amount", "MAX(0,{cost}-{res}-{oad})", "CAD").c("md", "Monthly Depreciation", "{dep}/{life}", "CAD")
    b.c("use", "Manufacturing Usage", "N({asset.use@0})", "%").c("nuse", "Non-manufacturing Usage", "1-{use}", "%").c("dp", "Disposal Proceeds", "N({asset.dp@0})", "CAD")
    b.c("smd", "Standard Manufacturing Depreciation", "IF(AND(Ctl_AsOfI>={si},Ctl_AsOfI<{si}+{life},Ctl_AsOfI<{di}),{md}*{use},0)", "CAD")
    b.v([srcbad("asset"), (f'IF(AND({{ex}}=0,ISNUMBER({{asset.dt@0}})),{idx("{d}")}<>{{pi}},FALSE())', "DATE OUTSIDE MONTH"), (f'AND({{tax}}<>"",{at("tax","st","{txr}")}<>"Active")', "INVALID TAX TREATMENT"), (f'N({at("terms","adv","{tmr}",0)})>0', "ADVANCE TERMS NOT FOR CAPEX"), ("AND({ex}=0,OR({pi}<1,{pi}>Ctl_Hor))", "OUTSIDE HORIZON"), ("{oad}>{cost}-{res}", "DEPRECIATION EXCEEDS COST"), ("OR({di}<1,{di}<{pi})", "INVALID DISPOSAL MONTH")]).done()

    b = block(m, "dep", "Depreciation Calc", "Monthly straight-line depreciation and asset balances. Existing assets depreciate over the remaining life entered.", "One asset x month", "Asset ID + Month Index", "ac", "Asset ID")
    k = b.blk
    A = lambda c: f"{{ac.{c}{k}}}"
    cum = lambda off: f"MIN({A('dep')},{A('md')}*MAX(0,MIN({{i}}{off},{A('di')}-1)-{A('si')}+1))"
    b.r("cp", mode=k)
    b.grp("Assets").c("og", "Opening Gross", f"IF(AND({{i}}>{A('pi')},{{i}}<={A('di')}),{A('cost')},0)", "CAD").c("acq", "Acquisition", f"IF(AND({A('ex')}=0,{{i}}={A('pi')}),{A('cost')},0)", "CAD").c("g", "Closing Gross", f"IF(AND({{i}}>={A('pi')},{{i}}<{A('di')}),{A('cost')},0)", "CAD")
    b.grp("Depreciation").c("oa", "Opening Accumulated Depreciation", f"IF({{i}}<={A('di')},{A('oad')}+{cum('-1')},0)", "CAD").c("d", "Depreciation", f"{cum('')}-{cum('-1')}", "CAD").c("ad", "Closing Accumulated Depreciation", f"IF({{i}}<{A('di')},{A('oad')}+{cum('')},0)", "CAD").c("nbv", "Closing Net Book Value", "{g}-{ad}", "CAD")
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
    R = lambda cls, drv: sumifs("rox", "rate", ("i", "{i}"), ("cp", "{id}"), ("cls", f'"{cls}"'), ("drv", f'"{drv}"'))
    b.grp("Drivers").c("nc", "Normal Capacity", f"N({{soh.nc{k}}})", "driver units").l("act", "Actual Driver", ms("pc", "drv", ("cp", "{id}")), "driver units")
    b.l("ns", "Sessions", ms("sesc", "cnt", ("cp", "{id}")), "sessions").l("kh", "Kitchen Hours", ms("sesc", "h", ("cp", "{id}")), "hours")
    b.grp("Variable Overhead").l("vr", "VOH Rate", R("VOH", "Gross units"), "CAD/unit")
    b.l("voh", "VOH Incurred", ms("rox", "amt", ("cp", "{id}"), ("cls", '"VOH"')), "CAD").c("vu", "VOH per Driver Unit", "IF({act}>0,{voh}/{act},0)", "CAD/unit")
    b.grp("Fixed Overhead").l("fc", "Fixed Overhead Costs", ms("rox", "amt", ("cp", "{id}"), ("cls", '"FOH"')), "CAD").l("md", "Manufacturing Depreciation", ms("dep", "mfg", ("cp", "{id}")), "CAD")
    b.c("foh", "Fixed Overhead Incurred", "{fc}+{md}", "CAD").c("rate", "Absorption Rate", "IF(MAX({nc},{act})>0,{foh}/MAX({nc},{act}),0)", "CAD/unit")
    b.c("al", "Fixed Overhead Allocated", "{rate}*{act}", "CAD").c("un", "Fixed Overhead Unallocated", "{foh}-{al}", "CAD")
    b.v([("AND({foh}>0,{nc}<=0)", "NO NORMAL CAPACITY")])
    bdone(b)

    b = block(m, "rox", "Recurring Cost Calc", "Each recurring overhead and operating cost by month, with tax and payment timing.", "One operating cost x month", "Operating Cost ID + Month Index", "occ", "Operating Cost ID")
    k = b.blk
    O = lambda c: f"{{occ.{c}{k}}}"
    b.r("cls", mode=k).r("cp", mode=k).r("drv", mode=k).r("oh", mode=k)
    b.grp("Window").c("on", "In Effect", f"IF(AND({{i}}>={O('f')},{{i}}<={O('to')},OR({{i}}<{O('rf')},{{i}}>{O('rt')}),{{i}}<=N(Ctl_Hor)),1,0)", "0/1")
    row = f"({O('cr')}-1)*{NM}+{{i}}"
    b.grp("Amount").l("dq", "Driver Qty", f'IF({{on}}=0,0,IF(OR({{oh}}=0,{{drv}}="Month"),1,IF({{drv}}="Sessions",INDEX({{oh.ns}},{row}),IF({{drv}}="Kitchen hours",INDEX({{oh.kh}},{row}),INDEX({{oh.act}},{row})))))', "driver units")
    b.l("rep", "Replaced", 'IF(OR({on}=0,{oh}=1),0,COUNTIFS({oxc.g},{id}&"|"&{i},{oxc.rep},1))', "count").r("amt0", "Master Amount", mode=k, sk="amt")
    b.c("rate", "Rate in Effect", "{on}*N({amt0})", "CAD/unit").c("repl", "Replaced Amount", "IF({rep}=0,0,{rate}*{dq})", "CAD").c("base", "Amount before Tax", "IF({rep}=0,{rate}*{dq},0)", "CAD")
    b.grp("Tax and Payment").l("d", "Effective Date", f"{{cal.m%{NM}}}", "date").l("txc", "Rate Change Row", f'IF(OR({{base}}=0,{O("txr")}=0),0,{selcode("txc_c", O("tax"), "{d}")})', "row")
    b.l("tr", "Tax Rate", f"IF({{txc}}>0,INDEX({{txc_c.rate}},{{txc}}),{O('tr')})", "%").l("trs", "Recoverable Share", f"IF({{txc}}>0,INDEX({{txc_c.ers}},{{txc}}),{O('trs')})", "%")
    b.r("lag", "Payment Offset Months", mode=k, sk="off").r("days", mode=k)
    b.c("rtx", "Recoverable Tax", "{base}*{tr}*{trs}", "CAD").c("nt", "Non-recoverable Tax", "{base}*{tr}-{rtx}", "CAD").c("amt", "Expense Amount", "{base}+{nt}", "CAD").c("gross", "Gross Payable", "{amt}+{rtx}", "CAD")
    b.c("pi", "Payment Index", f'IF(AND(N({{days}})>0,ISNUMBER({{d}})),{idx("({d}+{days})")},{{i}}+{{lag}})', "index")
    b.r("beh", mode=k).c("var", "Variable Amount", 'IF(AND({oh}=0,{beh}="Variable"),{amt},0)', "CAD")
    b.grp("Validation").c("bad", "Failure Flag", "IF(AND({gross}<>0,{pi}<1),1,0)", "0/1")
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
    b.c("pg", "Pre-inspection Packaging", "IF({gq}=0,0,{gq}*" + pkm("u", "prd", "Gross production") + ")", "CAD")
    b.c("ps", "Post-inspection Packaging", "IF({sq}=0,0,{sq}*" + pkm("u", "prd", "Sellable production") + ")", "CAD").c("pk", "Production Packaging", "{pg}+{ps}", "CAD")
    b.c("tot", "Total Manufacturing Cost", "{dm}+{dl}+{il}+{voh}+{foh}+{pk}", "CAD")
    b.grp("Absorption").c("abs", "Abnormal Share", "IF({gq}>0,{abq}/{gq},0)", "%").c("ab", "Abnormal Loss Cost", "({tot}-{ps})*{abs}", "CAD")
    b.c("un", "Unabsorbed Cost", "IF({sq}=0,{tot}-{ab},0)", "CAD").c("al", "Allocated Manufacturing Cost", "{tot}-{ab}-{un}", "CAD").c("u", "Cost per Sellable Unit", "IF({sq}>0,{al}/{sq},0)", "CAD/unit")
    b.grp("Cost per Sellable Unit").c("udm", "DM per Sellable", "IF({sq}>0,{dm}*(1-{abs})/{sq},0)", "CAD/unit").c("udl", "DL per Sellable", "IF({sq}>0,{dl}*(1-{abs})/{sq},0)", "CAD/unit")
    b.c("uoh", "Overhead per Sellable", "IF({sq}>0,({il}+{voh}+{foh})*(1-{abs})/{sq},0)", "CAD/unit").c("upk", "Packaging per Sellable", "{u}-{udm}-{udl}-{uoh}", "CAD/unit").c("ufoh", "FOH per Sellable", "IF({sq}>0,{foh}*(1-{abs})/{sq},0)", "CAD/unit").c("uvar", "Variable Cost per Sellable", "IF({sq}>0,{udm}+{voh}*(1-{abs})/{sq}+{upk},0)", "CAD/unit")
    b.v([srcbad("qty")]).done()

    b = mirror(m, "pcogs", "Product COGS Calc", "Splits forecast manufacturing cost between units sold and units disposed.", "fupc", "FALSE()")
    for c in ("i", "pool", "prd", "u"):
        b.r(c)
    b.grp("Disposition").r("sold", src="qty").r("disp", src="qty").c("sc", "Sold Manufacturing Cost", "{sold}*{u}", "CAD").c("dc", "Disposal Cost", "{disp}*{u}", "CAD")
    b.grp("Sold Cost Detail").c("sdm", "Sold DM", "{sold}*{fupc.udm@0}", "CAD").c("sdl", "Sold DL", "{sold}*{fupc.udl@0}", "CAD").c("soh", "Sold Overhead", "{sold}*{fupc.uoh@0}", "CAD").c("spk", "Sold Packaging", "{sold}*{fupc.upk@0}", "CAD")
    b.c("var", "Variable Cost Sold and Disposed", "({sold}+{disp})*{fupc.uvar@0}", "CAD")
    b.v([srcbad("fupc")]).done()

    b = mirror(m, "scogs", "Sales COGS Calc", "Forecast cost of the products consumed by each sales line.", "exp", "FALSE()")
    for c in ("i", "sku", "prd", "ap"):
        b.r(c)
    b.grp("Cost").l("u", "Cost per Sellable Unit", "IF({exp.okr@0}=0,0,INDEX({fupc.u},{exp.okr@0}))", "CAD/unit").c("sc", "Sold Manufacturing Cost", "{ap}*{u}", "CAD")
    b.l("ufoh", "FOH per Sellable", "IF({exp.okr@0}=0,0,INDEX({fupc.ufoh},{exp.okr@0}))", "CAD/unit").c("sfoh", "Allocated FOH in Sold Cost", "{ap}*{ufoh}", "CAD")
    b.c("var", "Variable Cost", "IF({exp.okr@0}=0,0,{ap}*INDEX({fupc.uvar},{exp.okr@0}))", "CAD").c("sp", "Sale Packaging", "IF({ap}=0,0,{ap}*" + pkm("u", "prd", "Physical units sold") + ")", "CAD")
    b.v([srcbad("exp")]).done()

    b = mirror(m, "sm", "Sales Margin Calc", "Revenue, cost and margin of each sales line.", "rev", "FALSE()")
    for c in ("i", "act", "chn", "sku", "aq", "rev", "fee"):
        b.r(c)
    E = lambda c: (lambda i: f"SUM({{{c}#{i*S4}}}:{{{c}#{i*S4+S4-1}}})")
    b.grp("Cost").l("sc", "Sold Manufacturing Cost", E("scogs.sc"), "CAD").l("var", "Variable Manufacturing Cost", E("scogs.var"), "CAD")
    b.l("spp", "Product Sale Packaging", E("scogs.sp"), "CAD").c("sp", "Sale Packaging", "{spp}+N({aq})*" + pkm("u", "sku", "SKU units sold") + "+IF({rev.ord@0}=0,0,{rev.ord@0}*" + pkm("uo", "sku", "Orders") + ")", "CAD")
    b.c("dc", "Direct Cost", "{sc}+{sp}", "CAD").grp("Margin").c("gp", "Gross Profit", "{rev}-{dc}", "CAD").c("cm", "Contribution Margin", "{rev}-{var}-{sp}-{fee}", "CAD").done()

    b = monthly(m, "mcogs", "Monthly COGS", "Monthly manufacturing cost reconciliation and cost of goods sold.")
    b.grp("Revenue").l("srev", "Sales Revenue", ms("rev", "rev"), "CAD").l("orev", "Opening Deferred Revenue Earned", obs("OA-DEFREV"), "CAD").c("rev", "Draft Revenue", "{srev}+{orev}", "CAD").l("rrev", "Requested Revenue", ms("rev", "rrev"), "CAD")
    b.grp("Cost Incurred").l("dm", "Direct Materials Consumed", ms("mrq", "val"), "CAD").l("pay", "Manufacturing Payroll", ms("pay", "mfg"), "CAD")
    b.l("voh", "Variable Overhead Incurred", ms("oh", "voh"), "CAD").l("foh", "Fixed Overhead Incurred", ms("oh", "foh"), "CAD").c("oh", "Overhead Incurred", "{voh}+{foh}", "CAD").l("md", "Manufacturing Depreciation", ms("dep", "mfg"), "CAD")
    b.l("pk", "Production Packaging Consumed", ms("prq", "val", ("stg", '"Production"')), "CAD").c("inc", "Manufacturing Cost Incurred", "{dm}+{pay}+{oh}+{pk}", "CAD")
    b.grp("Cost of Goods Sold").l("sdm", "Sold DM", ms("pcogs", "sdm"), "CAD").l("sdl", "Sold DL", ms("pcogs", "sdl"), "CAD").l("soh", "Sold Overhead", ms("pcogs", "soh"), "CAD").l("spk", "Sold Packaging", ms("pcogs", "spk"), "CAD")
    b.l("sc", "Sold Manufacturing Cost", ms("pcogs", "sc"), "CAD").l("dc", "Disposal Cost", ms("pcogs", "dc"), "CAD").l("ab", "Abnormal Loss Cost", ms("fupc", "ab"), "CAD")
    b.l("uf", "Unallocated Fixed Overhead", ms("oh", "un"), "CAD").l("up", "Unallocated Payroll", ms("pay", "un"), "CAD").l("ub", "Unabsorbed Manufacturing Cost", ms("fupc", "un"), "CAD")
    b.l("sp", "Sale Packaging", ms("prq", "val", ("stg", '"Sale"')), "CAD").l("mdsp", "Material Disposal", ms("inv", "dv"), "CAD")
    b.c("cogs", "Total COGS", "{sc}+{dc}+{ab}+{uf}+{up}+{ub}+{sp}+{mdsp}", "CAD").c("gp", "Gross Profit", "{rev}-{cogs}", "CAD")
    b.grp("Cost Behaviour").c("var", "Variable Cost", ms("pcogs", "var") + "+{sp}+{mdsp}+{ab}", "CAD")
    b.c("fix", "Fixed Manufacturing Cost", "{cogs}-{var}", "CAD")
    b.grp("Reconciliation").c("rd", "Reconciliation Difference", "{inc}-({sc}+{dc}+{ab}+{uf}+{up}+{ub})", "CAD").l("al", "Allocated Manufacturing Cost", ms("fupc", "tot"), "CAD")
    b.c("pd", "Payroll Difference", "{pay}-{up}-" + ms("fupc", "dl") + "-" + ms("fupc", "il"), "CAD")
    b.c("id", "Inventory Issue Difference", ms("inv", "tcv") + "-{dm}-{pk}-{sp}", "CAD")
    b.l("bsc", "Bridge Sold Cost", ms("sm", "sc"), "CAD").l("bsp", "Bridge Sale Packaging", ms("sm", "sp"), "CAD").c("bd", "Bridge Difference", "ABS({bsc}-{sc})+ABS({bsp}-{sp})", "CAD")
    b.v([("ABS({rd})>0.01", "RECONCILIATION FAIL"), ("ABS({al}+{uf}+{up}-{inc})>0.01", "ALLOCATION FAIL"), ("ABS({pd})>0.01", "PAYROLL FAIL"), ("ABS({id})>0.01", "INVENTORY FAIL"), ("{bd}>0.01", "BRIDGE FAIL")])
    b.grp("Validated").l("ok", "Operations Ready", "{mr.ops@0}", "0/1").c("vrev", "Validated Revenue", 'IF({ok}=1,{rev},"NOT READY")', "CAD").done()

    # ---------------- opex
    b = planm(m, "oxc", "OPEX Calc", "Resolves each planned expense.", "oxp")
    for c in ("oc", "act", "chn", "type"):
        b.r(c)
    txdate(b, "oxp")
    b.grp("Amount").l("cr0", "Entered Cost Row", find("occ", "id", "{oc}"), "row")
    b.c("cr", "Cost Row", 'IF({cr0}=0,0,IF(AND({i}>=INDEX({occ.rf},{cr0}),{i}<=INDEX({occ.rt},{cr0})),INDEX({occ.rid},{cr0}),{cr0}))', "row").l("roc", "Resolved Cost ID", at("occ", "id", "{cr}"), "ID").l("cls", "Classification", at("occ", "cls", "{cr}")).l("beh", "Behaviour", at("occ", "beh", "{cr}")).l("ma", "Master Amount", at("occ", "amt", "{cr}", 0), "CAD")
    b.r("q").r("ro").r("fo")
    b.c("rep", "Replaces Recurring", 'IF(OR({type}="Replacement Override",AND({type}="Confirm Recurring",OR({fo}<>"",{ro}<>""))),1,0)', "0/1")
    b.c("base", "Resolved Amount", 'IF(AND({type}="Confirm Recurring",{rep}=0),0,IF({fo}<>"",{fo},IF({ro}<>"",N({q})*{ro},IF({q}<>"",{q}*N({ma}),N({ma})))))', "CAD")
    b.grp("Tax and Payment").c("terms", "Payment Terms ID", f'IF({{oxp.to@0}}="",{at("occ","terms","{cr}")},{{oxp.to@0}})', "ID").c("tax", "Tax Treatment ID", f'IF({{oxp.txo@0}}="",{at("occ","tax","{cr}")},{{oxp.txo@0}})', "ID")
    b.l("tmr", "Terms Row", 'IF({terms}="",0,' + find("terms", "id", "{terms}") + ")", "row")
    b.l("lag", "Settlement Lag Months", at("terms", "lag", "{tmr}", 0), "months").l("days", "Settlement Days", at("terms", "days", "{tmr}", 0), "days").l("adv", "Advance Payment Months", at("terms", "adv", "{tmr}", 0), "months")
    taxlook(b, "tax", "{d}")
    expense(b, "base")
    b.c("var", "Variable Amount", 'IF({beh}="Variable",{amt},0)', "CAD").c("fxa", "Fixed Amount", "{amt}-{var}", "CAD").c("g", "Cost Grain", '{roc}&"|"&{i}', "key")
    b.v([srcbad("oxp"), ooh(), DTC, ("AND({gross}<>0,{pi}<1)", "PREPAYMENT BEFORE FORECAST"), (f'AND({{tax}}<>"",{at("tax","st","{txr}")}<>"Active")', "INVALID TAX TREATMENT"), ("{cr}=0", "COST NOT IN SCOPE"), (f'{at("occ","oh","{cr}",0)}=1', "OVERHEAD NOT ALLOWED"), (f'AND({{type}}<>"Additional",{at("occ","rec","{cr}")}<>"Recurring")', "NOT A RECURRING COST"),
         ('AND({rep}=1,COUNTIFS({g*},{g},{rep*},1)>1)', "DUPLICATE REPLACEMENT")]).done()

    b = planm(m, "woc", "Write-off Calc", "Receivable write-offs in scope.", "wo")
    b.r("amt").r("cm").c("ci", "Cancelled Collection Index", f"IF(ISNUMBER({{cm}}),{idx('{cm}')},0)", "index")
    b.v([srcbad("wo"), ooh(), ("{ci}<{i}", "COLLECTION BEFORE WRITE-OFF")]).done()

    b = monthly(m, "mox", "Monthly OPEX", "Monthly operating expenses.")
    b.grp("Expenses").l("rec", "Recurring OPEX", ms("rox", "amt", ("oh", "0")), "CAD").l("repl", "Replaced Recurring OPEX", ms("rox", "repl"), "CAD").l("pl", "Planned OPEX", ms("oxc", "amt"), "CAD").l("orel", "Opening Prepayments Released", obs("OA-PREP"), "CAD").l("wo", "Receivable Write-offs", ms("woc", "amt"), "CAD")
    for c, h in (("sell", "Selling Expense"), ("ga", "General and Administrative"), ("oth", "Other Operating Expense")):
        b.c(c, h, ms("rox", "amt", ("cls", f'"{h}"')) + "+" + ms("oxc", "amt", ("cls", f'"{h}"')) + ("+{orel}+{wo}" if c == "oth" else ""), "CAD")
    b.l("spay", "Selling Payroll", ms("pay", "tot", ("cls", '"Selling"')), "CAD").l("apay", "Administrative Payroll", ms("pay", "tot", ("cls", '"Administrative"')), "CAD").l("fee", "Processing Fees", ms("rev", "fee"), "CAD")
    b.grp("Totals").c("ox", "OPEX excluding Depreciation", "{rec}+{pl}+{orel}+{wo}+{spay}+{apay}+{fee}", "CAD").c("var", "Variable OPEX", ms("rox", "var") + "+" + ms("oxc", "var") + "+{fee}", "CAD")
    b.l("dep", "Non-manufacturing Depreciation", ms("dep", "non"), "CAD").c("tot", "Total OPEX", "{ox}+{dep}", "CAD").done()

    # ---------------- debt
    b = planm(m, "lc", "Loan Calc", "Repayment parameters of each loan.", "loan")
    b.r("org").r("meth").grp("Parameters").c("ex", "Is Existing", 'IF({org}="Existing",1,0)', "0/1").c("di", "Start Index", f"IF({{ex}}=1,1,IF(ISNUMBER({{loan.m@0}}),{idx('{loan.m@0}')},1))", "index")
    b.c("amt", "Principal Amount", "N({loan.amt@0})", "CAD").c("rate", "Annual Interest Rate", "N({loan.rate@0})", "%").c("r", "Monthly Rate", "{rate}/12", "%")
    b.c("term", "Loan Term Months", "MAX(1,N({loan.term@0}))", "months").c("gr", "Principal Grace Months", "N({loan.gr@0})", "months").c("np", "Repayment Months", "MAX(1,{term}-{gr})", "months")
    b.c("fq", "Payment Interval Months", "MAX(1,N({loan.fq@0}))", "months").c("nper", "Number of Payments", "{np}/{fq}", "count").c("pr_", "Rate per Payment Period", "{r}*{fq}", "%")
    b.c("pmt", "Level Payment", 'IF({meth}="Equal payment",PMT({pr_},{nper},-{amt}),0)', "CAD").c("fee", "Financing Fees", "N({loan.fee@0})", "CAD").c("capf", "Capitalize Fee", 'IF({loan.ft@0}="Capitalize and Amortize",1,0)', "0/1")
    b.l("sch", "Scheduled Total", "SUMIF({lsc.loan},{id},{lsc.amt})", "CAD")
    b.c("itm", "Interest Timing Code", 'IF({loan.it@0}="Pay following month",1,IF({loan.it@0}="Pay at maturity",2,0))', "index").c("oai", "Opening Accrued Interest", "IF({ex}=1,N({loan.oai@0}),0)", "CAD")
    b.l("lastp", "Last Scheduled Index", 'IF({meth}="Custom",MAXIFS({lsc.i},{lsc.loan},{id},{lsc.amt},">0"),0)', "index").c("mat", "Maturity Index", 'IF({meth}="Custom",{lastp},{di}+{term}-1)', "index")
    b.v([srcbad("loan"), ("AND({ex}=0,OR({di}<1,{di}>Ctl_Hor))", "OUTSIDE HORIZON"), ('AND({meth}="Custom",ABS({sch}-{amt})>0.01)', "SCHEDULE DOES NOT REPAY PRINCIPAL")]).done()

    b = mirror(m, "lsc", "Loan Schedule Calc", "Scheduled custom repayments for loans in scope.", "sched", 'OR({sched.st@0}<>"Active",COUNTIF({lc.id},{sched.loan@0})=0)')
    b.r("loan").r("amt").r("si").c("has", "Has Scheduled Interest", "IF(ISNUMBER({si}),1,0)", "0/1").c("i", "Month Index", f"IF(ISNUMBER({{sched.m@0}}),{idx('{sched.m@0}')},0)", "index")
    b.v([srcbad("sched"), (f"{{i}}<INDEX({{lc.di}},MATCH({{loan}},{{lc.id}},0))", "REPAYMENT BEFORE DRAWDOWN")]).done()

    b = block(m, "debt", "Debt Calc", "Monthly principal, interest and fees for each loan.", "One loan x month", "Loan ID + Month Index", "lc", "Loan ID")
    k = b.blk
    A = lambda c: f"{{lc.{c}{k}}}"

    def bal(off):
        t = f"({{i}}{off}-{A('di')}+1)"
        j = f"INT(MAX(0,MIN({A('np')},{t}-{A('gr')}))/{A('fq')})"
        return (f'IF({t}<1,0,MAX(0,IF({A("meth")}="Equal principal",{A("amt")}*(1-{j}/{A("nper")}),IF({A("meth")}="Equal payment",IF({j}>={A("nper")},0,FV({A("pr_")},{j},{A("pmt")},-{A("amt")})),'
                f'IF({A("meth")}="Interest only",IF({t}>={A("term")},0,{A("amt")}),{A("amt")}-SUMIFS({{lsc.amt}},{{lsc.loan}},{{id}},{{lsc.i}},"<="&{{i}}{off}))))))')
    b.grp("Principal").c("t", "Loan Month", f"{{i}}-{A('di')}+1", "index").c("o", "Opening Principal", lambda i: f"IF({A('ex')}=1,{A('amt')},{bal('-1')})" if i % NM == 0 else "{c@-1}", "CAD")
    b.c("dr", "Drawdown", f"IF(AND({A('ex')}=0,{{t}}=1),{A('amt')},0)", "CAD").c("c", "Closing Principal", bal(""), "CAD").c("p", "Principal Repayment", "{o}+{dr}-{c}", "CAD")
    b.c("cur", "Current Portion", f"{{c}}-{bal('+12')}", "CAD")
    b.grp("Interest").l("ns", "Scheduled Interest Rows", f'IF({A("meth")}="Custom",COUNTIFS({{lsc.loan}},{{id}},{{lsc.i}},{{i}},{{lsc.has}},1),0)', "count")
    b.l("sint", "Scheduled Interest", "IF({ns}=0,0,SUMIFS({lsc.si},{lsc.loan},{id},{lsc.i},{i}))", "CAD").c("int", "Interest", f"IF({{ns}}>0,{{sint}},({{o}}+{{dr}})*{A('r')})", "CAD")
    b.c("oi", "Opening Interest Payable", lambda i: A("oai") if i % NM == 0 else "{ip@-1}", "CAD")
    b.c("due", "Payment Due", f"IF(MOD({{t}},{A('fq')})=0,1,0)", "0/1")
    b.c("ipd", "Interest Paid", f"IF({{i}}>={A('mat')},{{oi}}+{{int}},{{due}}*CHOOSE({A('itm')}+1,{{oi}}+{{int}},{{oi}},0))", "CAD").c("ip", "Closing Interest Payable", "{oi}+{int}-{ipd}", "CAD")
    b.grp("Fees").c("fc", "Fees Paid", f"IF({{t}}=1,{A('fee')},0)", "CAD")
    b.c("am", "Deferred Fee Amortization", f"IF(AND({A('capf')}=1,{{t}}>=1,{{t}}<={A('term')}),{A('fee')}/{A('term')},0)", "CAD").c("fe", "Fee Expense", f"IF({A('capf')}=1,{{am}},{{fc}})", "CAD")
    b.c("df", "Deferred Fees", f"IF(AND({A('capf')}=1,{{t}}>=1),MAX(0,{A('fee')}*(1-{{t}}/{A('term')})),0)", "CAD")
    b.v([("{p}<-0.01", "NEGATIVE REPAYMENT")])
    bdone(b)

    b = planm(m, "ownc", "Owner Financing Calc", "Owner transactions in scope.", "own")
    b.r("type").r("amt").v([srcbad("own"), ooh()]).done()

    b = monthly(m, "fin", "Financing Calc", "Monthly debt and owner financing totals.")
    b.grp("Debt")
    for c, h in (("dr", "Drawdown"), ("p", "Principal Repayment"), ("int", "Interest"), ("ipd", "Interest Paid"), ("oi", "Opening Accrued Interest"), ("ip", "Accrued Interest"), ("c", "Closing Debt"), ("cur", "Current Debt"), ("fc", "Fees Paid"), ("am", "Deferred Fee Amortization"), ("fe", "Fee Expense"), ("df", "Deferred Fees")):
        b.l(c, h, ms("debt", c), "CAD")
    b.grp("Owner").l("con", "Owner Contributions", ms("ownc", "amt", ("type", '"Contribution"')), "CAD").l("dis", "Owner Distributions", ms("ownc", "amt", ("type", '"Distribution"')), "CAD").done()

    # ---------------- opening
    b = planm(m, "oidc", "Opening Invoice Calc", "Opening invoices in scope. Settlement may fall after the horizon.", "oic_d")
    b.r("type").r("amt").v([srcbad("oic_d"), ("{i}<1", "SETTLEMENT BEFORE FORECAST")]).done()
    # ---------------- opening
    b = calc(m, "obc", "Opening Balance Calc", "Resolved opening balances and settlement timing.", "One opening account", "Account ID", len(OB))
    b.s("id", "Account ID", "ID").s("name", "Account Category", w=26).s("sg", "Sign", "index").s("srcn", "Source", w=18)
    crit = '{obo.a},{id},{obo.scen},Ctl_Scen,{obo.st},"Active"'
    b.grp("Balance").c("row", "Opening Balances Row", find("ob", "id", "{id}"), "row").l("base", "Base Amount", atn("ob", "v", "{row}"), "CAD").l("nov", "Override Count", f"COUNTIFS({crit})", "count").l("ovv", "Override Amount", f"SUMIFS({{obo.v}},{crit})", "CAD")
    b.l("st", "Status", f'IF({{row}}=0,"",INDEX({{ob.st}},{{row}})&"")').c("inp", "Entered Amount", 'IF({srcn}<>"Entered here",0,IF({nov}>0,{ovv},IF({st}="Inactive",0,{base})))', "CAD").l("ndet", "Detail Rows", None, "count").l("det", "Detail Amount", None, "CAD").l("v", "Resolved Amount", None, "CAD").c("sv", "Signed Amount", "{sg}*{v}", "CAD")
    b.l("blag", "Base Settlement Index", "N(IF({row}=0,0,INDEX({ob.lag},{row})))", "index").l("olag", "Override Settlement Index", f"SUMIFS({{obo.lag}},{crit})", "index").c("lag", "Settlement Month Index", "IF({nov}>0,{olag},{blag})", "index")
    b.v([("COUNTIF({ob.id},{id})<>1", "ACCOUNT ROW MISSING OR DUPLICATED"), (notin("st", STATUS), "MISSING STATUS"), ('AND({srcn}<>"Entered here",{base}<>"")', "DERIVED ACCOUNT MUST BE BLANK"), (miss("inp"), "MISSING INPUT"), ("AND({ndet}>0,{inp}<>0)", "ENTER DETAIL OR SUMMARY"), ('AND({srcn}="Entered here",{v}<0,{id}<>"OA-RE",{id}<>"OA-CASH",{id}<>"OA-TAX")', "NEGATIVE AMOUNT"),
         ('AND({v}<>0,{ndet}=0,{lag}=0,OR(' + ",".join(f'{{id}}="{o[0]}"' for o in OB if o[4]) + '))', "MISSING SETTLEMENT MONTH")])
    T = b.done(); T.sref = True
    der = {"OA-INV": "=SUM({oic.v})", "OA-ACCINT": "=SUM({lc.oai})", "OA-FA": "=SUMIF({ac.ex},1,{ac.cost})", "OA-AD": "=SUM({ac.oad})", "OA-DEBT": "=SUMIF({lc.ex},1,{lc.amt})"}
    for i, (a, n, sg, d, s) in enumerate(OB):
        r = {"id": a, "name": n, "srcn": m.T["ob"].rows[i]["srcn"], "sg": sg, "v": der.get(a, "=N({inp})"), "ndet": 0, "det": 0}
        acc = {x: y for y, x in OINV_ACC}.get(a)
        if acc:
            r.update(ndet=f'=COUNTIF({{oidc.type}},"{acc}")', det=f'=SUMIF({{oidc.type}},"{acc}",{{oidc.amt}})', v="=N({inp})+{det}")
        else:
            T.cells[(i, "ndet")] = ("S", "int"); T.cells[(i, "det")] = ("S", "CAD")
        T.rows.append(r)

    # ---------------- working capital
    b = monthly(m, "wc", "Working Capital Calc", "Monthly receivables, payables and inventory.")
    b.grp("Customer Receivables").c("oar", "Opening Customer AR", roll(ob("OA-AR"), "{ar@-1}"), "CAD").l("inv", "Customer Invoices", ms("rev", "bal", ("proc", "0")), "CAD")
    b.c("scol", "Scheduled Customer Collections", sumifs("rev", "bal", ("ci", "{i}"), ("proc", "0")) + "+" + obd("OA-AR"), "CAD").l("ccol", "Collections Cancelled by Write-offs", sumifs("woc", "amt", ("ci", "{i}")), "CAD").c("col", "Customer Collections", "{scol}-{ccol}", "CAD").r("wo", src="mox").c("ar", "Customer AR", "{oar}+{inv}-{col}-{wo}", "CAD")
    b.grp("Processor Receivables").c("opar", "Opening Processor Receivables", roll(ob("OA-PAR"), "{par@-1}"), "CAD").l("pinv", "Processed Sales", ms("rev", "bal", ("proc", "1")), "CAD")
    b.c("pcol", "Processor Settlements", sumifs("rev", "bal", ("ci", "{i}"), ("proc", "1")) + "+" + obd("OA-PAR"), "CAD").c("par", "Processor Receivables", "{opar}+{pinv}-{pcol}", "CAD")
    b.grp("Payables").c("oap", "Opening Accounts Payable", roll(ob("OA-AP"), "{ap@-1}"), "CAD").c("sinv", "Supplier Invoices", ms("pu", "gi") + "+" + sumifs("ac", "rt", ("pi", "{i}")), "CAD")
    b.c("spay", "Supplier Payments", sumifs("pu", "gi", ("pi", "{i}")) + "+" + sumifs("ac", "rt", ("payi", "{i}")) + "+" + obd("OA-AP"), "CAD").c("ap", "Accounts Payable", "{oap}+{sinv}-{spay}", "CAD")
    b.grp("Inventory").c("oinv", "Opening Inventory", roll(ob("OA-INV"), "{tinv@-1}"), "CAD").l("pkinv", "Packaging Inventory", ms("inv", "cv", ("type", '"Packaging"')), "CAD")
    b.l("tinv", "Total Inventory", ms("inv", "cv"), "CAD").c("rinv", "Raw Material Inventory", "{tinv}-{pkinv}", "CAD")
    EX = ("rox", "oxc")
    ex = lambda f: "+".join(f(t) for t in EX)
    b.grp("Payroll").c("oapy", "Opening Accrued Payroll", roll(ob("OA-ACCPAY"), "{apy@-1}"), "CAD").l("pyi", "Payroll Incurred", ms("pay", "tot"), "CAD")
    b.c("pyp", "Payroll Paid", sumifs("pay", "tot", ("pi", "{i}")) + "+" + obs("OA-ACCPAY"), "CAD").c("apy", "Accrued Payroll", "{oapy}+{pyi}-{pyp}", "CAD")
    b.grp("Expenses").c("exi", "Expenses Incurred", ex(lambda t: ms(t, "gross")), "CAD").c("exp_", "Expenses Paid", ex(lambda t: sumifs(t, "gross", ("pi", "{i}"))) + "+" + obs("OA-ACCEXP"), "CAD")
    b.c("oacc", "Opening Accrued Expenses", roll(ob("OA-ACCEXP"), "{acc@-1}"), "CAD")
    b.c("acc", "Accrued Expenses", ex(lambda t: sumifs(t, "gross", ("i", '"<="&{i}'), ("pi", '">"&{i}'))) + f"+IF({{i}}<{obk('OA-ACCEXP', 'lag')},{ob('OA-ACCEXP')},0)", "CAD")
    b.c("opre", "Opening Prepaid Expenses", roll(ob("OA-PREP"), "{pre@-1}"), "CAD")
    b.c("pre", "Prepaid Expenses", ex(lambda t: sumifs(t, "gross", ("pi", '"<="&{i}'), ("i", '">"&{i}'))) + f"+IF({{i}}<{obk('OA-PREP', 'lag')},{ob('OA-PREP')},0)", "CAD")
    b.grp("Deferred Revenue").c("odef", "Opening Deferred Revenue", roll(ob("OA-DEFREV"), "{dfr@-1}"), "CAD").l("drec", "Deposits Received", sumifs("rev", "dep", ("dpi", "{i}")), "CAD")
    b.c("drel", "Deposits Applied", ms("rev", "dep") + "+" + obs("OA-DEFREV"), "CAD").c("dfr", "Deferred Revenue", "{odef}+{drec}-{drel}", "CAD").v([("OR(AND({wo}>0,{ar}<-0.01),AND({ccol}>0,{col}<-0.01))", "WRITE-OFF EXCEEDS RECEIVABLES")]).done()

    b = monthly(m, "pt", "Pre-Tax Profit Calc", "Monthly profit before income tax.")
    b.grp("Profit").r("rev", "Revenue", src="mcogs").r("cogs", src="mcogs").r("gp", src="mcogs").r("ox", src="mox").r("dep", src="mox").r("tot", src="mox")
    b.c("ebit", "EBIT", "{gp}-{tot}", "CAD").r("md", src="mcogs").c("ebitda", "EBITDA", "{ebit}+{dep}+{md}", "CAD")
    b.r("int", "Interest Expense", src="fin").r("fe", "Financing Fee Expense", src="fin").l("gl", "Gain on Disposal", ms("dep", "gl"), "CAD").c("ebt", "EBT", "{ebit}-{int}-{fe}+{gl}", "CAD").done()

    b = planm(m, "tajc", "Tax Adjustment Calc", "Income tax adjustments in scope.", "tadj")
    b.r("amt").v([srcbad("tadj"), ooh()]).done()

    b = planm(m, "icfc", "Investment Cash Flow Calc", "Incremental investment cash flows in scope.", "icf")
    b.r("amt").v([srcbad("icf"), ooh()]).done()

    b = monthly(m, "tx", "Tax Calc", "Monthly sales tax and income tax under the selected income tax basis.")
    lag = lambda c, L: f"IF({{i}}>N({L}),INDEX({{{c}*}},MAX(1,{{i}}-N({L}))),0)"
    allx = lambda c: "+".join([ms("pu", c), ms("oxc", c), ms("rox", "rtx" if c == "rt" else c)] + [sumifs("ac", c, ("pi", "{i}"))])
    b.grp("Sales Tax").l("reg", "Registration Status", "Ctl_TaxReg").l("ns", "Net Sales", ms("rev", "rev"), "CAD").l("gi", "Gross Invoices", ms("rev", "gi"), "CAD").l("ot", "Output Tax", ms("rev", "ot"), "CAD").c("rt", "Recoverable Purchase Tax", allx("rt"), "CAD").c("nt", "Non-recoverable Purchase Tax", allx("nt"), "CAD")
    b.c("net", "Net Sales Tax", "{ot}-{rt}", "CAD").c("ssi", "Sales Tax Settlement Index", "{i}+N(Ctl_LagSales)", "index").c("ost", "Opening Sales Tax", roll(ob("OA-TAX"), "{st@-1}"), "CAD").c("rem", "Sales Tax Remittance", lag("net", "Ctl_LagSales") + "+" + obs("OA-TAX"), "CAD").c("st", "Sales Tax Payable", "{ost}+{net}-{rem}", "CAD")
    FY = 'Ctl_TaxMeth="Fiscal year with loss carryforward"'
    b.grp("Income Tax").r("fy", src="cal").r("ebt", src="pt").l("adj", "Tax Adjustments", ms("tajc", "amt"), "CAD").c("ti", "Taxable Income before Losses", "{ebt}+{adj}", "CAD")
    b.l("trc", "Rate Change Row", selcode("txc_c", '"INCOME"', "{m}"), "row").l("chg", "Changed Rate", at("txc_c", "rate", "{trc}", 0), "%").c("rate", "Income Tax Rate", 'IF(Ctl_Entity<>"Corporate",0,IF({trc}>0,{chg},N(Ctl_TaxInc)))', "%")
    b.c("newy", "New Fiscal Year", roll("1", "IF({fy}<>{fy@-1},1,0)"), "0/1").c("ytd", "Year-to-date Taxable Income", roll("{ti}", "IF({newy}=1,{ti},{ytd@-1}+{ti})"), "CAD")
    b.c("lo", "Losses Available for Year", roll("N(Ctl_LossOpen)", "IF({newy}=1,{lc@-1},{lo@-1})"), "CAD").c("lu", "Losses Used Year to Date", "MIN({lo},MAX(0,{ytd})*N(Ctl_LossLim))", "CAD")
    b.c("lc", "Loss Carryforward", f"IF({FY},{{lo}}-{{lu}}+MAX(0,-{{ytd}}),{{lo}})", "CAD").c("base", "Taxable Base", f"IF({FY},MAX(0,{{ytd}})-{{lu}},MAX(0,{{ti}}))", "CAD")
    b.c("ytax", "Year-to-date Tax", "IF(" + FY + ",{base}*{rate},0)", "CAD")
    b.c("it", "Income Tax Expense", roll("{base}*{rate}", f"IF(AND({FY},{{newy}}=0),{{ytax}}-{{ytax@-1}},{{base}}*{{rate}})"), "CAD")
    b.c("isi", "Income Tax Settlement Index", "{i}+N(Ctl_LagInc)", "index")
    b.c("oit", "Opening Income Tax", roll(ob("OA-ITAX"), "{itp@-1}"), "CAD").c("ipaid", "Income Tax Paid", lag("it", "Ctl_LagInc") + "+" + obs("OA-ITAX"), "CAD").c("itp", "Income Tax Payable", "{oit}+{it}-{ipaid}", "CAD")
    b.c("tt", "Total Tax Payable", "{st}+{itp}", "CAD").v([("OR({rate}<0,{rate}>1)", "INVALID RATE")]).done()

    b = monthly(m, "fp", "Financial Position Calc", "Integrates cash flow and balance sheet from the schedules.")
    b.grp("Cash Flow").c("oc", "Opening Cash", roll(ob("OA-CASH"), "{cash@-1}"), "CAD").c("ni", "Net Income", "{pt.ebt@0}-{tx.it@0}", "CAD").c("da", "Depreciation Add-back", "{pt.dep@0}+{pt.md@0}", "CAD")
    b.r("am", src="fin").c("gla", "Less Gain on Disposal", "-{pt.gl@0}", "CAD")
    b.c("dar", "Change in Customer AR", "{wc.oar@0}-{wc.ar@0}", "CAD").c("dpar", "Change in Processor Receivables", "{wc.opar@0}-{wc.par@0}", "CAD").c("dinv", "Change in Inventory", "{wc.oinv@0}-{wc.tinv@0}", "CAD")
    b.c("dpre", "Change in Prepaid Expenses", "{wc.opre@0}-{wc.pre@0}", "CAD").c("dap", "Change in Accounts Payable", "{wc.ap@0}-{wc.oap@0}", "CAD")
    b.c("dapy", "Change in Accrued Payroll", "{wc.apy@0}-{wc.oapy@0}", "CAD").c("dacc", "Change in Accrued Expenses", "{wc.acc@0}-{wc.oacc@0}", "CAD").c("dint", "Change in Accrued Interest", "{fin.ip@0}-{fin.oi@0}", "CAD").c("ddfr", "Change in Deferred Revenue", "{wc.dfr@0}-{wc.odef@0}", "CAD").c("dtax", "Change in Tax Payable", "{tx.tt@0}-{tx.ost@0}-{tx.oit@0}", "CAD")
    b.c("cfo", "Cash from Operations", "{" + "}+{".join("ni da am gla dar dpar dinv dpre dap dapy dacc dint ddfr dtax".split()) + "}", "CAD")
    b.c("capex", "CAPEX Payments", "-" + ms("dep", "cash"), "CAD").l("proc", "Disposal Proceeds", ms("dep", "proc"), "CAD").c("cfi", "Cash from Investing", "{capex}+{proc}", "CAD")
    b.r("dr", "Loan Drawdowns", src="fin").c("prin", "Principal Repayments", "-{fin.p@0}", "CAD").c("dfee", "Capitalized Fees Paid", "{fin.fe@0}-{fin.am@0}-{fin.fc@0}", "CAD")
    b.r("con", src="fin").c("dis", "Owner Distributions", "-{fin.dis@0}", "CAD").c("cff", "Cash from Financing", "{dr}+{prin}+{dfee}+{con}+{dis}", "CAD")
    b.c("ncc", "Net Cash Change", "{cfo}+{cfi}+{cff}", "CAD").c("cash", "Closing Cash", "{oc}+{ncc}", "CAD")
    b.c("direct", "Direct Cash Check", "{wc.col@0}+{wc.pcol@0}+{wc.drec@0}-{wc.spay@0}-{wc.pyp@0}-{wc.exp_@0}-" + ms("rev", "fnow") + "-{fin.ipd@0}-({fin.fe@0}-{fin.am@0})-{tx.rem@0}-{tx.ipaid@0}-{cfo}", "CAD")
    b.grp("Assets").r("ar", src="wc").r("par", src="wc").r("rinv", src="wc").r("pkinv", src="wc").r("pre", src="wc").c("ca", "Current Assets", "{cash}+{ar}+{par}+{rinv}+{pkinv}+{pre}", "CAD")
    b.l("gfa", "Gross Fixed Assets", ms("dep", "g"), "CAD").c("ad", "Accumulated Depreciation", "-" + ms("dep", "ad"), "CAD").c("nfa", "Net Fixed Assets", "{gfa}+{ad}", "CAD").r("df", src="fin").c("ta", "Total Assets", "{ca}+{nfa}+{df}", "CAD")
    b.grp("Liabilities").r("ap", src="wc").r("apy", src="wc").r("acc", src="wc").r("ip", src="fin").r("dfr", src="wc").l("cpay", "CAPEX Payable", ms("dep", "pay"), "CAD").r("st", src="tx").r("itp", src="tx").r("cur", src="fin")
    b.c("cl", "Current Liabilities", "{" + "}+{".join("ap apy acc ip dfr cpay st itp cur".split()) + "}", "CAD").c("ltd", "Long-term Debt", "{fin.c@0}-{cur}", "CAD").c("tl", "Total Liabilities", "{cl}+{ltd}", "CAD")
    b.grp("Equity").c("eq", "Contributed Capital", roll(ob("OA-EQUITY") + "+{con}", "{eq@-1}+{con}"), "CAD").c("re", "Retained Earnings", roll(ob("OA-RE") + "+{ni}+{dis}", "{re@-1}+{ni}+{dis}"), "CAD")
    b.c("te", "Total Equity", "{eq}+{re}", "CAD").c("tle", "Total Liabilities and Equity", "{tl}+{te}", "CAD").c("diff", "Balance Difference", "{ta}-{tle}", "CAD")
    b.v([("ABS({diff})>0.01", "BALANCE SHEET OUT OF BALANCE"), ("ABS({direct})>0.01", "CASH FLOW MISMATCH")]).done()

    b = monthly(m, "anl", "Analysis Base Calc", "Monthly amounts used by the profitability, funding and ratio outputs.")
    b.grp("Profitability").c("dir", "Direct Cost", "{mcogs.sc@0}+{mcogs.sp@0}", "CAD").c("var", "Variable Cost", "{mcogs.var@0}+{mox.var@0}", "CAD")
    b.c("ffoh", "Fixed Manufacturing Overhead", "{mcogs.fix@0}-{mcogs.pay@0}", "CAD").c("fox", "Fixed OPEX", "{mox.ox@0}-{mox.var@0}", "CAD")
    b.c("shf", "Shared Fixed Cost before Direct Fixed", "{mcogs.cogs@0}-{mcogs.orev@0}-" + ms("sm", "var") + "-" + ms("sm", "sp") + "+{mox.ox@0}-{mox.fee@0}", "CAD")
    for dk, dh in (("chn", "Channel"), ("act", "Activity")):
        b.c("d" + dk, f"{dh} Direct Fixed Cost", ms("oxc", "amt", (dk, '"?*"')) + "-" + ms("oxc", "var", (dk, '"?*"')), "CAD")
        b.c("p" + dk, f"{dh} Shared Fixed Cost", f"{{shf}}-{{d{dk}}}", "CAD")
    b.grp("Funding").c("wcap", "Working Capital", "{fp.ca@0}-{fp.cl@0}", "CAD").c("ds", "Debt Service", "{fin.p@0}+{fin.ipd@0}", "CAD")
    b.grp("Ratios").c("qa", "Quick Assets", "{fp.cash@0}+{fp.ar@0}+{fp.par@0}", "CAD").c("dsa", "Cash Available for Debt Service", "{fp.cfo@0}+{fin.ipd@0}", "CAD")
    for n, (name, _, (a, d), u) in enumerate(RATIOS):
        if u == "CAD":
            continue
        num, den = f"{{{a}@0}}", f"{{{d}@0}}"
        if u == "g":
            x = roll('"N/A"', f'IF({{{d}@-1}}<=0,"N/A",{num}/{{{d}@-1}}-1)')
        else:
            x = f'IF({den}<=0,"N/A",{num}/{den})'
        b.c(f"r{n}", name, x, {"g": "%", "x": "ratio"}.get(u, u), fmt={"g": "pct", "x": "x", "%": "pct", "CAD": "CAD"}[u])
    b.done()
