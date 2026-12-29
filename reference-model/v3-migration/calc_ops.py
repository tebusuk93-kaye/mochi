from calc_std import *

S4 = cap("slots")


def refst(*lasts):
    c = ",".join(f"{{i}}>{x}" for x in lasts)
    return f'IF(OR({c}),"AFTER DEACTIVATION","CURRENT")' if len(lasts) > 1 else f'IF({c},"AFTER DEACTIVATION","CURRENT")'


def hist(b, refs):
    """refs: list of (calc table, row token, master table)."""
    after = ",".join(f'{{i}}>{at(t, "last", r, 9999)}' for t, r, _ in refs)
    ina = ",".join(f'{at(mt, "st", r)}="Inactive"' for _, r, mt in refs)
    b.c("ref", "Reference Status", f'IF(OR({after}),"AFTER DEACTIVATION",IF(OR({ina}),"HISTORICAL","CURRENT"))', "status")


def poolchk(b):
    b.l("plr", "Supply Pool Row", find("pool", "id", "{pool}"), "row")
    b.l("pli", "Supply Pool Index", f'IF({{plr}}=0,0,IF(ISNUMBER(INDEX({{pool.d}},{{plr}})),{idx("INDEX({pool.d},{plr})")},0))', "index")


POOLC = [("{pli}<>{i}", "SUPPLY POOL MONTH MISMATCH"), (f'{at("pool","st","{plr}")}<>"Active"', "INACTIVE SUPPLY POOL")]
GRAIN = '{i}&"|"&{pool}&"|"&{prd}'


def block(m, key, sheet, purpose, gran, pk, src, idh, idk="id"):
    n = m.T[src].cap
    b = calc(m, key, sheet, purpose, gran, pk, n * NM, src)
    b.l("id", idh, f"{{{src}.{idk}~{NM}}}", "ID")
    b.gate = "id"
    b.s("i", "Month Index", "index")
    b.blk = f"~{NM}"
    return b


def bdone(b):
    T = b.done()
    T.rows = [{"i": i % NM + 1} for i in range(T.cap)]
    return T


def build_ops(m):
    # ---------------- revenue
    b = planm(m, "rev", "Revenue Calc", "Prices each sales line and derives revenue, tax, fees and collection timing.", "sales")
    for k in ("pool", "act", "chn", "cust", "sku"):
        b.r(k)
    b.grp("Lookups"); poolchk(b)
    b.l("kr", "SKU Row", find("ssku", "id", "{sku}"), "row").l("ar", "Activity Row", find("act", "id", "{act}"), "row")
    b.c("aok", "Within Activity Dates", f'IF({{ar}}=0,0,IF(OR(AND(ISNUMBER(INDEX({{act.f}},{{ar}})),{{i}}<{idx("INDEX({act.f},{ar})")}),AND(ISNUMBER(INDEX({{act.to}},{{ar}})),{{i}}>{idx("INDEX({act.to},{ar})")})),0,1))', "0/1")
    hist(b, [("ssku", "{kr}", "sku")])
    b.grp("Price").r("rq").r("aq").c("pkey", "Price Key", '{sku}&"|"&{chn}', "key").l("code", "Selection Code", selcode("cpc", "{pkey}", "{i}"), "code", fmt="int").c("pr", "Price Record No", decode("{code}"), "row")
    b.l("dp", "Default Price", at("cpc", "p", "{pr}"), "CAD/SKU").c("ep", "Entered Unit Price", 'IF({sales.po@0}="",{dp},{sales.po@0})', "CAD/SKU")
    b.c("basis", "Price Basis", f'IF({{sales.bo@0}}<>"",{{sales.bo@0}},{at("cpc","basis","{pr}","Ctl_Basis")})')
    b.c("tax", "Tax Treatment ID", f'IF({{sales.txo@0}}<>"",{{sales.txo@0}},{atn("cpc","tax","{pr}",at("ssku","tax","{kr}"))})', "ID")
    b.l("tr", "Tax Rate", f'IFERROR(INDEX({{tax.rate}},MATCH({{tax}},{{tax.id}},0)),"")', "%")
    b.c("np", "Net Unit Price", '(IF({basis}="Tax Inclusive",N({ep})/(1+N({tr})),N({ep})))*(1-N({sales.disc@0}))', "CAD/SKU")
    b.grp("Revenue").c("rrev", "Requested Revenue", "N({rq})*{np}", "CAD").c("rev", "Draft Revenue", "N({aq})*{np}", "CAD").c("urev", "Unfulfilled Revenue", "{rrev}-{rev}", "CAD")
    b.c("ot", "Output Tax", "{rev}*N({tr})", "CAD").c("gi", "Gross Invoice", "{rev}+{ot}", "CAD")
    b.grp("Settlement").l("ct", "Customer Terms ID", 'IF({cust}="","",IFERROR(INDEX({cust.terms},MATCH({cust},{cust.id},0))&"",""))', "ID")
    b.l("terms", "Payment Terms ID", 'IF({sales.to@0}<>"",{sales.to@0},IF({ct}<>"",{ct},IFERROR(INDEX({chn.terms},MATCH({chn},{chn.id},0)),"")))', "ID")
    b.l("tmr", "Terms Row", find("terms", "id", "{terms}"), "row").l("stype", "Settlement Type", at("terms", "type", "{tmr}")).l("lag", "Settlement Lag Months", at("terms", "lag", "{tmr}", 0), "months")
    b.c("ci", "Collection Index", "{i}+N({lag})", "index").c("proc", "Is Processor", 'IF({stype}="Processor",1,0)', "0/1")
    b.c("ord", "Order Count", "N({sales.ord@0})", "orders")
    b.l("fr", "Fee Percentage", at("terms", "fp", "{tmr}", 0), "%").l("ff", "Fixed Fee per Order", at("terms", "ff", "{tmr}", 0), "CAD/order")
    b.c("fee", "Processing Fees", "{gi}*N({fr})+{ord}*N({ff})", "CAD")
    b.v([srcbad("sales"), ooh()] + POOLC + [("{aok}=0", "OUTSIDE ACTIVITY DATES"), ('{ref}="AFTER DEACTIVATION"', "SKU DEACTIVATED"), (f'{at("ssku","nc","{kr}",0)}=0', "NO COMPOSITION"),
         (f'({at("sku","pkg","{kr}")}="Configured")<>({at("ssku","np","{kr}",0)}>0)', "PACKAGING SETUP MISMATCH"),
         (neg("ep"), "NO APPLICABLE PRICE"), (miss("tr"), "MISSING TAX RATE"), ('COUNTIFS({tax.id},{tax},{tax.st},"Active")=0', "INACTIVE TAX TREATMENT"),
         ('OR({tmr}=0,{stype}="Supplier Credit")', "INVALID TERMS"), ('AND(OR(N({ff})>0,COUNTIF({pkc.dk},{sku}&"|Orders")>0),{sales.ord@0}="")', "MISSING ORDER COUNT")]).done()

    # ---------------- expansion
    b = calc(m, "exp", "Sales Quantity Expansion", "Converts each sales line into the physical products it consumes.", "One sales line x composition slot", "Sales Plan ID + Slot", cap("sales") * S4, "rev")
    md = f"~{S4}"
    b.s("slot", "Slot", "index").l("cr", "Composition Row", f'IF({{rev.id{md}}}="",0,{find("scc","key","{rev.sku"+md+"}&\"|\"&{slot}")})', "row", wrap=False)
    b.l("id", "Sales Plan ID", f'IF({{cr}}=0,"",{{rev.id{md}}})', "ID"); b.gate = "id"
    b.r("i", mode=md).r("pool", mode=md).r("sku", mode=md)
    b.grp("Demand").l("prd", "Physical Product ID", "INDEX({scc.prd},{cr})", "ID").l("q", "Qty per SKU", "N(INDEX({scc.q},{cr}))", "physical units")
    b.r("rq", mode=md).r("aq", mode=md).c("rp", "Requested Physical Qty", "N({rq})*{q}", "physical units").c("ap", "Approved Physical Qty", "N({aq})*{q}", "physical units")
    b.grp("Coverage").c("g", "Operational Grain", GRAIN, "key", w=24).l("okr", "Operational Key Row", find("qty", "g", "{g}"), "row")
    b.v([("{okr}=0", "NO OPERATIONAL KEY")])
    T = b.done(); T.rows = [{"slot": i % S4 + 1} for i in range(T.cap)]

    # ---------------- production
    b = planm(m, "pc", "Production Calc", "Resolves yield, recipe version and output of each production line.", "prod")
    b.r("pool").r("ses").r("prd")
    b.grp("Lookups"); poolchk(b); b.c("g", "Operational Grain", GRAIN, "key", w=24).l("pr", "Product Row", find("supc", "id", "{prd}"), "row")
    b.l("meth", "Production Method", at("supc", "meth", "{pr}")).l("cp", "Cost Pool ID", at("supc", "cp", "{pr}"), "ID").l("rm", "Recipe ID", at("supc", "rm", "{pr}"), "ID")
    b.l("code", "Selection Code", selcode("rvc", "{rm}", "{i}"), "code", fmt="int").c("vr", "Version Row", decode("{code}"), "row").l("rv", "Recipe Version ID", at("rvc", "id", "{vr}"), "ID")
    b.l("sr", "Session Row", find("ses", "id", "{ses}"), "row")
    hist(b, [("supc", "{pr}", "prd")])
    b.grp("Quantity").l("y", "Effective Yield", f'IF({{prod.yo@0}}="",{at("supc","y","{pr}")},{{prod.yo@0}})', "%").r("q").r("ab")
    b.l("dem", "Approved Demand for Grain", 'IF({meth}="Made to order",SUMIF({exp.g},{g},{exp.ap}),0)', "physical units")
    b.c("gq", "Gross Qty", 'IF({meth}="Made to order",IF(N({y})>0,ROUNDUP({dem}/{y}-0.000000001,0)+N({ab}),0),N({q}))', "physical units")
    b.c("abq", "Abnormal Qty", "MIN(N({ab}),{gq})", "physical units").c("sq", "Sellable Qty", "ROUNDDOWN(({gq}-{abq})*N({y})+0.000000001,0)", "physical units").c("dq", "Normal Defects", "{gq}-{abq}-{sq}", "physical units")
    b.c("drv", "Overhead Driver", f'{{gq}}*{at("supc","wt","{pr}",1)}', "driver units")
    b.grp("Allocation Keys").c("k1", "Session Key", 'IF({ses}="","-",{i}&"|S|"&{ses})', "key").c("k2", "Product Key", '{i}&"|P|"&{ses}&"|"&{prd}', "key").c("k3", "Pool Product Key", '{i}&"|Q|"&{pool}&"|"&{prd}', "key").c("k4", "Month Product Key", '{i}&"|M|"&{prd}', "key")
    b.l("okr", "Operational Key Row", find("qty", "g", "{g}"), "row")
    b.v([srcbad("prod"), ooh()] + POOLC + [('{ref}="AFTER DEACTIVATION"', "PRODUCT DEACTIVATED"), ("{vr}=0", "NO APPLICABLE RECIPE"), (f'{{i}}>{at("rvc","last","{vr}",9999)}', "RECIPE DEACTIVATED"),
         (f'{at("ruc","u","{vr}")}<>{at("prd","u","{pr}")}', "UNIT MISMATCH"), (badyield("y"), "INVALID YIELD"), ('AND({meth}="Batch",{q}="")', "MISSING GROSS QTY"),
         ('AND({meth}="Made to order",OR({q}<>"",COUNTIF({g*},{g})>1))', "MADE TO ORDER CONFLICT"), ("N({ab})>{gq}", "LOSS EXCEEDS GROSS"),
         (f'AND({{sr}}>0,{idx("INDEX({ses.m},MAX(1,{sr}))")}<>{{i}})', "SESSION MONTH MISMATCH"),
         (f'({at("prd","pkg","{pr}")}="Configured")<>({at("supc","np","{pr}",0)}>0)', "PACKAGING SETUP MISMATCH"), ("{okr}=0", "NO OPERATIONAL KEY")]).done()

    # ---------------- quantity
    b = planm(m, "qty", "Product Quantity Calc", "Reconciles supply and demand inside each supply pool.", "opk")
    b.r("pool").r("prd").c("g", "Operational Grain", GRAIN, "key", w=24).c("gc", "Grain Count", "COUNTIF({g*},{g})", "count")
    b.l("pr", "Product Row", find("supc", "id", "{prd}"), "row").l("rm", "Recipe ID", at("supc", "rm", "{pr}"), "ID").l("cp", "Cost Pool ID", at("supc", "cp", "{pr}"), "ID")
    b.l("code", "Selection Code", selcode("rvc", "{rm}", "{i}"), "code", fmt="int").c("vr", "Version Row", decode("{code}"), "row")
    S = lambda k: f"SUMIF({{pc.g}},{{g}},{{pc.{k}}})"
    b.grp("Supply").l("gq", "Gross Qty", S("gq"), "physical units").l("abq", "Abnormal Qty", S("abq"), "physical units").l("dq", "Normal Defects", S("dq"), "physical units").l("sq", "Sellable Qty", S("sq"), "physical units").l("drv", "Overhead Driver", S("drv"), "driver units")
    b.c("y", "Effective Yield", 'IF({gq}-{abq}>0,{sq}/({gq}-{abq}),"")', "%")
    b.grp("Demand").l("rd", "Requested Demand", "SUMIF({exp.g},{g},{exp.rp})", "physical units").l("ad", "Approved Demand", "SUMIF({exp.g},{g},{exp.ap})", "physical units")
    b.c("req", "Required Gross Qty", f'IF(N({at("supc","y","{pr}",0)})>0,ROUNDUP({{ad}}/{at("supc","y","{pr}",1)}-0.000000001,0),0)', "physical units")
    b.grp("Reconciliation").c("unf", "Unfulfilled Demand", "MAX(0,{rd}-{sq})", "physical units").c("sh", "Shortage Qty", "MAX(0,{ad}-{sq})", "physical units").c("sold", "Sold Qty", "MIN({ad},{sq})", "physical units")
    b.c("disp", "Disposal Qty", "{sq}-{sold}", "physical units").c("close", "Closing Qty", "{sq}-{sold}-{disp}", "physical units")
    b.v([srcbad("opk"), ooh(), ("{gc}>1", "DUPLICATE GRAIN"), ("{sh}>0", "SHORTAGE")]).done()

    # ---------------- purchases
    b = planm(m, "pu", "Purchase Calc", "Values each purchase and derives tax and payment timing.", "purch")
    b.r("mat").grp("Lookups").l("mr", "Material Row", find("muc", "id", "{mat}"), "row").l("sup", "Supplier ID", f'IF({{purch.sup@0}}="",{at("muc","sup","{mr}")},{{purch.sup@0}})', "ID")
    hist(b, [("muc", "{mr}", "mat")])
    b.grp("Price").r("q").l("pu", "Purchase Unit", at("muc", "pu", "{mr}"), "unit").l("conv", "Base Units per Purchase Unit", at("muc", "conv", "{mr}", 0), "factor").l("y", "Usable Yield", at("muc", "y", "{mr}", 0), "%")
    b.c("pkey", "Price Key", '{mat}&"|"&{sup}', "key").l("code", "Selection Code", selcode("pa", "{pkey}", "{i}"), "code", fmt="int").c("pr", "Price Record No", decode("{code}"), "row")
    b.l("lp", "List Price per Base Unit", at("pa", "up", "{pr}"), "CAD/base unit").r("po").c("up", "Effective Unit Price", 'IF({po}="",IF({pr}=0,"",{lp}*N({conv})),{po})', "CAD/purchase unit")
    b.grp("Receipt").c("net", "Net Cost", "N({q})*N({up})", "CAD").l("txr", "Tax Row", find("tax", "id", at("muc", "tax", "{mr}")), "row")
    b.c("rt", "Recoverable Tax", f'{{net}}*N({at("tax","rate","{txr}",0)})*N({at("tax","rec","{txr}",0)})', "CAD").c("nt", "Non-recoverable Tax", f'{{net}}*N({at("tax","rate","{txr}",0)})-{{rt}}', "CAD")
    b.c("rq", "Usable Receipt Qty", "N({q})*N({conv})*N({y})", "base units").c("rv", "Receipt Value", "{net}+{nt}", "CAD").c("gi", "Gross Invoice", "{rv}+{rt}", "CAD")
    b.grp("Settlement").l("terms", "Payment Terms ID", 'IF({purch.to@0}<>"",{purch.to@0},IFERROR(INDEX({sup.terms},MATCH({sup},{sup.id},0)),""))', "ID")
    b.l("lag", "Settlement Lag Months", 'IFERROR(INDEX({terms.lag},MATCH({terms},{terms.id},0)),"")', "months").c("pi", "Payment Index", "{i}+N({lag})", "index")
    b.c("g", "Inventory Grain", '{mr}&"|"&{i}', "key")
    b.v([srcbad("purch"), ooh(), ('{ref}="AFTER DEACTIVATION"', "MATERIAL DEACTIVATED"), ("N({conv})<=0", "INVALID UNIT"), (badyield("y"), "INVALID YIELD"), (neg("up"), "NO APPLICABLE PRICE"),
         (f'{at("tax","st","{txr}")}<>"Active"', "INVALID TAX TREATMENT"), (miss("lag"), "MISSING TERMS")]).done()

    b = planm(m, "dc", "Material Disposal Calc", "Material disposals in scope.", "disp")
    b.r("mat").r("q").c("g", "Inventory Grain", f'{find("muc","id","{mat}")}&"|"&{{i}}', "key")
    b.v([srcbad("disp"), ooh()]).done()

    # ---------------- recipe demand and material requirements
    b = block(m, "rdm", "Recipe Demand Calc", "Monthly output required from each recipe version and its forecast material cost.", "One recipe version x month", "Recipe Version ID + Month Index", "rvc", "Recipe Version ID")
    k = b.blk
    b.r("type", mode=k).c("vr", "Version Row", lambda i: str(i // NM + 1), "row")
    b.grp("Demand").l("fd", "Finished Demand", 'IF({type}="Component",0,SUMIFS({pc.gq},{pc.vr},{vr},{pc.i},{i}))', "output units")
    b.l("cd", "Component Demand", 'IF({type}="Component",SUMIFS({mrq.cd},{mrq.cr},{vr},{mrq.i},{i}),0)', "output units").c("d", "Output Demand", "{fd}+{cd}", "output units")
    b.grp("Forecast Cost").l("dm", "Direct Material Value", "IF({d}=0,0,SUMIFS({mrq.val},{mrq.vr},{vr},{mrq.i},{i}))", "CAD")
    b.c("cu", "Component Cost per Unit", 'IF(AND({type}="Component",{d}>0),{dm}/{d},0)', "CAD/unit")
    b.l("cm", "Component Material Value", 'IF(OR({type}="Component",{d}=0),0,SUMIFS({mrq.cval},{mrq.vr},{vr},{mrq.i},{i}))', "CAD")
    b.c("u", "Material Cost per Unit", "IF({d}>0,({dm}+{cm})/{d},0)", "CAD/unit")
    b.l("f", "Line Failures", "IF({d}=0,0,SUMIFS({mrq.bad},{mrq.vr},{vr},{mrq.i},{i}))", "count").l("nl", "Line Count", "IF({d}=0,1,COUNTIF({rlc.vr},{vr}))", "count")
    b.v([("{f}>0", "INVALID MATERIAL LINE"), ("{nl}=0", "NO RECIPE LINES")])
    bdone(b)

    b = block(m, "mrq", "Material Requirements", "Monthly material consumption of each recipe line, valued at the inventory issue rate.", "One recipe line x month", "Recipe Line ID + Month Index", "rlc", "Recipe Line ID")
    k = b.blk
    b.r("vr", mode=k).r("inp", mode=k).r("per", mode=k)
    b.grp("Component Demand").l("ccode", "Component Selection Code", f'IF({{rlc.type{k}}}="Component",{selcode("rvc","{inp}","{i}")},0)', "code", fmt="int").c("cr", "Component Version Row", decode("{ccode}"), "row")
    b.l("fd", "Finished Demand", f"IF({{rlc.ptype{k}}}=\"Component\",0,INDEX({{rdm.fd}},({{vr}}-1)*{NM}+{{i}}))", "output units")
    b.c("cd", "Component Demand", f'IF({{cr}}=0,0,{{fd}}*{{per}}*IF({{rlc.isb{k}}}=1,INDEX({{rvc.q}},{{cr}}),1))', "output units")
    b.grp("Material").l("d", "Output Demand", f'IF({{rlc.ptype{k}}}="Component",INDEX({{rdm.cd}},({{vr}}-1)*{NM}+{{i}}),{{fd}})', "output units")
    b.c("mq", "Material Qty", f'IF({{rlc.type{k}}}="Material",{{d}}*{{per}},0)', "base units").c("g", "Inventory Grain", f'{{rlc.ir{k}}}&"|"&{{i}}', "key")
    b.grp("Valuation").l("rate", "Issue Rate", f'IF({{mq}}=0,0,INDEX({{inv.rate}},({{rlc.ir{k}}}-1)*{NM}+{{i}}))', "CAD/unit").c("val", "Material Value", "{mq}*{rate}", "CAD")
    b.c("cval", "Component Value", f"IF({{cd}}=0,0,{{cd}}*INDEX({{rdm.cu}},({{cr}}-1)*{NM}+{{i}}))", "CAD")
    b.grp("Validation").c("bad", "Failure Flag", f'IF({{d}}=0,0,IFERROR(IF(OR({{rlc.bad@X}}=1,N({{rlc.cf{k}}})<=0,AND({{rlc.type{k}}}="Component",OR({{cr}}=0,{{rlc.ptype{k}}}="Component",{{i}}>INDEX({{rvc.last}},MAX(1,{{cr}})))),AND({{rlc.type{k}}}="Material",{{i}}>INDEX({{muc.last}},{{rlc.ir{k}}}))),1,0),1))'.replace("{rlc.bad@X}", f"{{rl.bad{k}}}"), "0/1")
    bdone(b)

    b = block(m, "prq", "Packaging Requirements", "Monthly packaging consumption of each packaging line, valued at the inventory issue rate.", "One packaging line x month", "Packaging Composition ID + Month Index", "pkc", "Packaging Composition ID")
    k = b.blk
    b.r("tgt", mode=k).r("mat", mode=k).r("stg", mode=k).r("q", mode=k)
    d = f"{{pkc.drv{k}}}"
    b.grp("Consumption").l("dq", "Driver Qty", f'IF({d}="Gross production",SUMIFS({{qty.gq}},{{qty.prd}},{{tgt}},{{qty.i}},{{i}}),IF({d}="Sellable production",SUMIFS({{qty.sq}},{{qty.prd}},{{tgt}},{{qty.i}},{{i}}),IF({d}="Physical units sold",SUMIFS({{qty.ad}},{{qty.prd}},{{tgt}},{{qty.i}},{{i}}),IF({d}="Orders",SUMIFS({{rev.ord}},{{rev.sku}},{{tgt}},{{rev.i}},{{i}}),SUMIFS({{rev.aq}},{{rev.sku}},{{tgt}},{{rev.i}},{{i}})))))', "driver units")
    b.c("pq", "Packaging Qty", "{dq}*N({q})", "base units").c("g", "Inventory Grain", f'{{pkc.mr{k}}}&"|"&{{i}}', "key")
    b.grp("Valuation").l("rate", "Issue Rate", f'IF({{pq}}=0,0,INDEX({{inv.rate}},({{pkc.mr{k}}}-1)*{NM}+{{i}}))', "CAD/unit").c("val", "Packaging Value", "{pq}*{rate}", "CAD")
    b.c("u", "Cost per Driver Unit", f'IF(OR({d}="Orders",{{dq}}=0),0,{{val}}/{{dq}})', "CAD/unit").c("uo", "Cost per Order", f'IF(AND({d}="Orders",{{dq}}>0),{{val}}/{{dq}},0)', "CAD/order")
    b.r("dk", mode=k)
    b.grp("Validation").c("bad", "Failure Flag", f'IF({{dq}}=0,0,IF(OR({{pk.bad{k}}}=1,{{i}}>{{pkc.last{k}}}),1,0))', "0/1")
    bdone(b)

    # ---------------- inventory
    b = block(m, "inv", "Inventory Calc", "Monthly weighted-average roll-forward of each material in usable base units.", "One material x month", "Material ID + Month Index", "muc", "Material ID")
    k = b.blk
    b.r("type", mode=k).c("g", "Inventory Grain", lambda i: f'"{i // NM + 1}|{i % NM + 1}"', "key")
    prev = lambda first, p: (lambda i: first if i % NM == 0 else p)
    b.grp("Opening").c("oq", "Opening Qty", prev("SUMIF({oinv.id},{id},{oinv.q})", "{cq@-1}"), "base units").c("ov", "Opening Value", prev("SUMIF({oinv.id},{id},{oinv.v})", "{cv@-1}"), "CAD")
    b.grp("Available").l("rq", "Receipt Qty", "SUMIF({pu.g},{g},{pu.rq})", "base units").l("rv", "Receipt Value", "SUMIF({pu.g},{g},{pu.rv})", "CAD")
    b.c("aq", "Available Qty", "{oq}+{rq}", "base units").c("av", "Available Value", "{ov}+{rv}", "CAD").c("rate", "Issue Rate", "IF({aq}>0,{av}/{aq},0)", "CAD/unit")
    b.grp("Issues").l("rc", "Recipe Consumption", "SUMIF({mrq.g},{g},{mrq.mq})", "base units").l("pkq", "Packaging Consumption", "SUMIF({prq.g},{g},{prq.pq})", "base units").c("tc", "Total Consumption", "{rc}+{pkq}", "base units")
    b.l("dq", "Disposal Qty", "SUMIF({dc.g},{g},{dc.q})", "base units").c("tcv", "Consumption Value", "{tc}*{rate}", "CAD").c("dv", "Disposal Value", "{dq}*{rate}", "CAD")
    b.grp("Closing").c("sh", "Shortage Qty", "MAX(0,ROUND({tc}+{dq}-{aq},6))", "base units").c("cq", "Closing Qty", "{aq}-{tc}-{dq}", "base units").c("cv", "Closing Value", "{av}-{tcv}-{dv}", "CAD")
    b.v([("{sh}>0", "MATERIAL SHORTAGE")])
    bdone(b)

    # ---------------- payroll
    b = planm(m, "pay", "Payroll Calc", "Cost of each paid shift, counted once.", "shift")
    for c in ("ses", "pool", "act", "prd", "lab"):
        b.r(c)
    b.grp("Rate").l("lr", "Role Row", find("lab", "id", "{lab}"), "row").l("cls", "Classification", f'IF({{shift.co@0}}="",{at("lab","cls","{lr}")},{{shift.co@0}})')
    b.c("ref", "Reference Status", f'IF({{lr}}=0,"CURRENT",IF(INDEX({{lab.st}},{{lr}})<>"Inactive","CURRENT",IF(AND(ISNUMBER(INDEX({{lab.off}},{{lr}})),{{i}}>={idx("INDEX({lab.off},{lr})")}),"AFTER DEACTIVATION","HISTORICAL")))', "status")
    b.r("e").r("h").r("rep").c("ph", "Paid Person-Hours", "N({e})*N({h})*N({rep})", "person-hours")
    b.l("code", "Selection Code", selcode("wa", "{lab}", "{i}"), "code", fmt="int").c("wr", "Wage Record No", decode("{code}"), "row")
    b.l("w", "Hourly Wage", f'IF({{shift.wo@0}}="",{at("wa","w","{wr}")},{{shift.wo@0}})', "CAD/hour").r("bo").l("bur", "Effective Burden", f'IF({{bo}}="",{at("wa","bur","{wr}","Ctl_Burden")},{{bo}})', "%")
    b.c("lw", "Loaded Hourly Cost", "N({w})*(1+N({bur}))", "CAD/hour")
    b.grp("Payroll").c("base", "Base Payroll", "{ph}*N({w})", "CAD").c("bc", "Burden Cost", "{base}*N({bur})", "CAD").c("tot", "Loaded Payroll", "{base}+{bc}", "CAD")
    b.c("mfg", "Manufacturing Payroll", 'IF(OR({cls}="Direct Production",{cls}="Indirect Manufacturing"),{tot},0)', "CAD")
    b.grp("Allocation").c("kt", "Allocation Basis", 'IF(AND({cls}<>"Direct Production",{cls}<>"Indirect Manufacturing"),0,IF({prd}="",IF({ses}="",0,1),IF({ses}<>"",2,IF({pool}<>"",3,4))))', "index")
    b.c("key", "Allocation Key", 'CHOOSE({kt}+1,"-",{i}&"|S|"&{ses},{i}&"|P|"&{ses}&"|"&{prd},{i}&"|Q|"&{pool}&"|"&{prd},{i}&"|M|"&{prd})', "key", w=24)
    b.l("drv", "Allocation Driver", "CHOOSE({kt}+1,0," + ",".join(f"SUMIF({{pc.k{j}}},{{key}},{{pc.gq}})" for j in range(1, 5)) + ")", "physical units")
    b.c("al", "Allocated Payroll", "IF({drv}>0,{mfg},0)", "CAD").c("un", "Unallocated Payroll", "{mfg}-{al}", "CAD")
    b.c("rate", "Payroll per Driver Unit", "IF({drv}>0,{al}/{drv},0)", "CAD/unit").c("irate", "Indirect per Driver Unit", 'IF({cls}="Indirect Manufacturing",{rate},0)', "CAD/unit")
    b.v([srcbad("shift"), ooh(), ('{ref}="AFTER DEACTIVATION"', "ROLE DEACTIVATED"), (notin("cls", LCLASS), "INVALID CLASSIFICATION"), (neg("w"), "NO APPLICABLE WAGE"), (neg("bur"), "MISSING BURDEN")]).done()

    b = mirror(m, "la", "Labour Allocation Calc", "Share of session and product payroll carried by each production line.", "pc", "FALSE()")
    for c in ("i", "pool", "prd", "ses", "g", "gq"):
        b.r(c)
    b.grp("Allocation").l("sd", "Session Driver", "SUMIF({pc.k1},{pc.k1@0},{pc.gq})", "physical units").l("pd", "Product Driver", "SUMIF({pc.k2},{pc.k2@0},{pc.gq})", "physical units")
    b.c("sa", "Session Payroll Allocated", "{gq}*SUMIF({pay.key},{pc.k1@0},{pay.rate})", "CAD")
    b.c("pa", "Product Payroll Allocated", "{gq}*(" + "+".join(f"SUMIF({{pay.key}},{{pc.k{j}@0}},{{pay.rate}})" for j in (2, 3, 4)) + ")", "CAD")
    b.c("al", "Allocated Payroll", "{sa}+{pa}", "CAD").c("ind", "Indirect Labour", "{gq}*(" + "+".join(f"SUMIF({{pay.key}},{{pc.k{j}@0}},{{pay.irate}})" for j in (1, 2, 3, 4)) + ")", "CAD").c("dir", "Direct Labour", "{al}-{ind}", "CAD")
    b.v([]).done()
