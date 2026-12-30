from dsl import *
from data_sheets import *

NM = 36


def calc(m, key, sheet, purpose, gran, pk, n, src=None, note=""):
    return B(m, key, sheet, "CALC", purpose, gran, pk, n, src=src, note=note)


def mirror(m, key, sheet, purpose, src, cond=None, note=""):
    S = m.T[src]
    b = calc(m, key, sheet, purpose, S.gran, S.pk, S.cap, src, note)
    c = f'{{{src}.id@0}}=""'
    if cond is None:
        cond = f'{{{src}.st@0}}<>"Active"'
    b.l("id", S.col["id"].hdr, f'IF(OR({c},{cond}),"",{{{src}.id@0}})', "ID", w=S.col["id"].w)
    b.gate = "id"
    return b


def planm(m, key, sheet, purpose, src):
    b = mirror(m, key, sheet, purpose, src, f'OR({{{src}.st@0}}<>"Active",{{{src}.scen@0}}<>Scn_{src})')
    b.r("scen")
    if "m" in m.T[src].col and src not in ("asset", "loan"):
        b.l("m", m.T[src].col["m"].hdr, f"{{{src}.m@0}}", "month")
        b.c("i", "Month Index", f"IF(ISNUMBER({{m}}),{idx('{m}')},0)", "index")
    return b


def txdate(b, src, pooled=False):
    """Effective transaction date: entered date, else the day of a daily supply pool, else the first of the month."""
    b.r("dt", src=src)
    dflt = "N({m})"
    if pooled:
        b.l("pgr", "Supply Pool Granularity", at("pool", "gran", "{plr}"))
        dflt = 'IF(AND({pgr}="Day",ISNUMBER({pdt}),{pli}={i}),{pdt},N({m}))'
    b.c("d", "Effective Date", f"IF(ISNUMBER({{dt}}),{{dt}},{dflt})", "date")


DTC = (f'IF(ISNUMBER({{dt}}),{idx("{dt}")}<>{{i}},FALSE())', "DATE OUTSIDE MONTH")


def taxlook(b, key, d, rec=True, reg=True):
    """Resolve the tax rate in force on date d for treatment column key."""
    k = "{" + key + "}"
    b.l("txr", "Tax Row", f'IF({k}="",0,{find("tax", "id", k)})', "row")
    b.l("txc", "Rate Change Row", f'IF({{txr}}=0,0,{selcode("txc_c", k, d)})', "row")
    b.l("txb", "Scheduled Tax Rate", f'IF({{txc}}>0,INDEX({{txc_c.rate}},{{txc}}),{at("tax", "rate", "{txr}")})', "%")
    if rec:
        b.l("txs", "Scheduled Recoverable Share", f'IF({{txc}}>0,INDEX({{txc_c.rec}},{{txc}}),{at("tax", "rec", "{txr}", 0)})', "%")
        b.c("tr", "Tax Rate", "N({txb})", "%").c("trs", "Recoverable Share", 'IF(Ctl_TaxReg="Registered",N({txs}),0)', "%")
    else:
        b.c("tr", "Tax Rate", 'IF({txb}="","",IF(Ctl_TaxReg="Registered",{txb},0))', "%")


def settle(b, out, h):
    b.l("lag", "Settlement Lag Months", at("terms", "lag", "{tmr}", 0), "months").l("days", "Settlement Days", atn("terms", "days", "{tmr}"), "days")
    b.c("sd", "Settlement Date", 'IF(ISNUMBER({days}),{d}+{days},"")', "date")
    b.c(out, h, f'IF(ISNUMBER({{sd}}),{idx("{sd}")},{{i}}+N({{lag}}))', "index")


def ooh():
    return ("OR({i}<1,{i}>Ctl_Hor)", "OUTSIDE HORIZON")


def srcbad(src):
    return (f"{{{src}.bad@0}}=1", "INVALID INPUT")


def life(b, src):
    """Deactivation boundary for a master."""
    b.c("last", "Last Valid Index", f'IF(AND({{{src}.st@0}}="Inactive",ISNUMBER({{{src}.off@0}})),{idx("{" + src + ".off@0}")}-1,9999)', "index")


def build_controls(m):
    # ---------------- dropdown lists derived from Category Master
    n_cat = cap("cat")
    b = calc(m, "catx", "Category List Calc", "Gives each Category Master value its position in its own list, whatever the row order.", "One Category Master row", "Category + Allowed Value", n_cat, src="cat")
    b.r("cat").r("v")
    b.grp("Position").c("key", "List Key", 'IF(OR({cat}="",{v}=""),"",{cat}&"|"&COUNTIFS({cat^},{cat},{v^},"<>"))', "key", w=26).done()

    lists = [(n, c, n_cat) for n, c in CATS] + [("txt", "Tax Rate Change Target", cap("tax") + 1)]
    b = calc(m, "ddl", "Dropdown Lists", "Read-only support lists for dropdowns. Each list gathers its values from Category Master or Tax Treatment Master in any row order.", "One position in one dropdown list", "List + Position", sum(x[2] for x in lists))
    b.s("lst", "List", w=24).s("pos", "Position", "index").grp("Value").l("v", "Allowed Value", None, w=26)
    T = b.done()
    col = f"{T.name}[Allowed Value]"
    for n, c, size in lists:
        s = len(T.rows) + 1
        for j in range(size):
            if n == "txt":
                f = '="INCOME"' if j == 0 else f'={{tax.id#{j-1}}}&""'
            else:
                f = f'=IFERROR(INDEX({{catx.v}},MATCH({{lst}}&"|"&{{pos}},{{catx.key}},0))&"","")'
            T.rows.append({"lst": c, "pos": j + 1, "v": f})
        m.lists["Rng_" + n] = ("ddl", "v")
        blk = f"INDEX({col},{s}):INDEX({col},{s + size - 1})"
        m.listf["Rng_" + n] = blk if n == "txt" else f'INDEX({col},{s}):INDEX({col},{s - 1}+MAX(1,SUMPRODUCT(--({blk}<>""))))'

    extra = [("CTL-HASSTART", "HasStart", "Forecast Start Entered"), ("CTL-Y", "Y", "Start Year"), ("CTL-M", "M", "Start Month Number"), ("CTL-ASOF", "AsOfI", "As-Of Month Index"),
             ("CTL-AF", "AF", "Analysis From Index"), ("CTL-AT", "AT", "Analysis To Index"), ("CTL-MODE", "Mode", "Build Mode"), ("CTL-OINV", "OInv", "Opening Inventory Scenario")]
    n = len(ASM) + len(extra)
    for i, a in enumerate(ASM):
        m.names["Ctl_" + a[1]] = ("ctl", "v", i)
    for j, e in enumerate(extra):
        m.names["Ctl_" + e[1]] = ("ctl", "v", len(ASM) + j)
    AID = {a[1]: a[0] for a in ASM}
    b = calc(m, "ctl", "Resolved Assumptions", "Effective value of every assumption for the selected scenario, with completeness checks.", "One assumption or derived control", "Assumption ID", n)
    b.s("id", "Assumption ID", "ID", w=24).s("name", "Name", w=46)
    b.grp("Resolution").c("row", "Assumptions Row", None, "row").l("base", "Base Value", None, "value", w=22).l("st", "Status", None).l("ov", "Override Count", None, "count").l("ovv", "Override Value", None, "value").c("v", "Resolved Value", None, "value", w=22)
    b.grp("Validation").c("val", "Validation", None, "status").c("bad", "Failure Flag", 'IF({val}="OK",0,1)', "0/1")
    T = b.done(); T.sref = True
    src = lambda k: f'IFERROR(INDEX({{asm.v}},MATCH("{AID[k]}",{{asm.id}},0))&"","")'
    srcn = lambda k: f'IFERROR(INDEX({{asm.v}},MATCH("{AID[k]}",{{asm.id}},0)),"")'
    chk = {"nonneg": neg("v"), "yield": badyield("v"), "ratio": badratio("v"), "date": 'OR(NOT(ISNUMBER({v})),{v}<36526)',
           "odate": 'AND({v}<>"",NOT(ISNUMBER({v})))', "lag": 'OR(NOT(ISNUMBER({v})),{v}<0,{v}>12,INT({v})<>{v})',
           "hor": 'OR(NOT(ISNUMBER({v})),{v}<1,{v}>36,INT({v})<>{v})', "fye": 'OR(NOT(ISNUMBER({v})),{v}<1,{v}>12)',
           "entity": notin("v", ["Corporate", "Pass-through"]), "basis": notin("v", BASIS), "text": '{v}=""',
           "costing": '{v}<>"Periodic Weighted Average"', "class": '{v}<>IF(Ctl_Mode="DEMO","DEMO","FORECAST")',
           "scen": 'OR({v}="",COUNTIFS({cat.cat},"Scenario",{cat.v},{v})=0)', "zero": f'AND({{v}}<>"",{{v}}<>"{ZERO}")',
           "oratio": f'AND({{v}}<>"",{badratio("v")})', **{k: notin("v", v) for k, v in ENUMS.items()}}
    for i, (a, k, c, lab, u, kind, o, d) in enumerate(ASM):
        r = {"id": a, "name": lab, "row": "=" + find("asm", "id", "{id}"), "base": "=" + atn("asm", "v", "{row}"), "st": f'=IF({{row}}=0,"",INDEX({{asm.st}},{{row}})&"")'}
        if o:
            crit = f"{{ovr.a}},{{id}},{{ovr.scen}},{src('Scen')}"
            r["ov"] = f"=COUNTIFS({crit})"
            r["ovv"] = f"=SUMIFS({{ovr.v}},{crit})"
            r["v"] = "=IF({ov}>0,{ovv},{base})"
        else:
            r["ov"], r["ovv"], r["v"] = 0, "-", "={base}"
            T.cells[(i, "ov")] = ("S", "int"); T.cells[(i, "ovv")] = ("S", None)
        conds = [('COUNTIF({asm.id},{id})<>1', "ASSUMPTION ROW MISSING OR DUPLICATED")]
        conds += [] if kind in OPTIONAL else [('{v}=""', "MISSING INPUT")]
        conds.append((chk[kind], "INVALID"))
        if kind not in OPTIONAL:
            conds.append(('AND({st}<>"CONFIRMED",{st}<>"ESTIMATED",OR({st}<>"DEMO",Ctl_Mode<>"DEMO"))', "NOT CONFIRMED"))
        r["val"] = "=" + chain(conds)
        T.rows.append(r)
        f = {"%": "pct", "date": "date", "month": "month", "CAD": "CAD"}.get(u)
        T.cells[(i, "base")] = ("L", f); T.cells[(i, "v")] = ("C", f)
        if o:
            T.cells[(i, "ovv")] = ("C", f)
    st, ao, af, at_, sc = (srcn(k) for k in ("Start", "AsOf", "AFrom", "ATo", "Scen"))
    has = f"AND(ISNUMBER({st}),N({st})>=36526)"
    ix = lambda d: f"IF(AND(ISNUMBER({d}),{has}),(YEAR({d})-YEAR({st}))*12+MONTH({d})-MONTH({st})+1,1)"
    vals = [f"=IF({has},1,0)", f'=IF({has},YEAR({st}),"")', f'=IF({has},MONTH({st}),"")', "=" + ix(ao), "=" + ix(af),
            f"=IF(ISNUMBER({at_}),{ix(at_)},36)", m.mode,
            f'=IF(AND({sc}<>"",COUNTIF({{oinv.scen}},{sc})>0),{sc},"Base")']
    for (a, k, lab), v in zip(extra, vals):
        T.rows.append({"id": a, "name": "Derived control: " + lab, "row": "-", "base": "-", "st": "-", "ov": "-", "ovv": "-", "v": v, "val": "OK"})
        for c in ("row", "base", "st", "ov", "ovv", "val") + (("v",) if k == "Mode" else ()):
            T.cells[(len(T.rows) - 1, c)] = ("S", None)

    b = calc(m, "cal", "Forecast Calendar", "Forecast months derived from the start month, horizon and fiscal year end. Months stay blank until the start month is entered.", "One forecast month", "Month Index", NM)
    b.s("i", "Month Index", "index")
    b.grp("Calendar").c("m", "Forecast Month", 'IF(Ctl_HasStart=1,DATE(Ctl_Y,Ctl_M+{i}-1,1),"")', "month").c("on", "In Horizon", "IF(NOT(ISNUMBER(Ctl_Hor)),1,IF({i}<=Ctl_Hor,1,0))", "0/1")
    b.c("fy", "Fiscal Year", 'IF(AND({m}<>"",ISNUMBER(Ctl_FYE)),YEAR({m})+IF(MONTH({m})>Ctl_FYE,1,0),"")', "year", fmt="int").c("fyn", "Fiscal Year No", 'IF({fy}="","",{fy}-{fy#0}+1)', "index")
    b.c("lab", "Month Label", 'IF(OR({on}=0,{m}="",NOT(ISNUMBER(Ctl_Hor))),"",TEXT({m},"mmm yyyy"))').c("pick", "Selectable Month", 'IF({lab}="","",{m})', "month")
    T = b.done(); T.sref = True
    T.rows = [{"i": i + 1} for i in range(NM)]
    m.lists["Rng_month"] = ("cal", "pick")
    col = f"{T.name}[Selectable Month]"
    m.listf["Rng_month"] = f"INDEX({col},1):INDEX({col},MAX(1,COUNT({col})))"

    b = calc(m, "scn", "Scenario Resolution", "For each plan, the selected scenario's own rows replace Base when it has any active rows.", "One plan family", "Plan Family", len(FAMILIES))
    b.s("fam", "Plan Family", w=24, link=True).l("sel", "Selected Scenario", "Ctl_Scen")
    b.grp("Resolution").l("own", "Selected Scenario Rows", None, "count").l("base", "Base Rows", None, "count").c("eff", "Effective Scenario", 'IF({own}>0,{sel},"Base")').c("res", "Resolution", 'IF({sel}="Base","BASE",IF({own}>0,"OWN PLAN","INHERITS BASE"))', "status")
    b.c("use", "Rows in Use", "IF({own}>0,{own},{base})", "count")
    b.grp("Diagnostics").c("blk", "Blocking Input Failures", None, "count").c("oth", "Other Scenario Failures", None, "count")
    T = b.done(); T.sref = True
    for i, (k, s) in enumerate(FAMILIES):
        m.names["Scn_" + k] = ("scn", "eff", i)
        T.rows.append({"fam": s, "own": f'=IF({{sel}}="",0,COUNTIFS({{{k}.scen}},{{sel}},{{{k}.st}},"Active"))', "base": f'=COUNTIFS({{{k}.scen}},"Base",{{{k}.st}},"Active")',
                       "blk": f"=SUM({{{k}.bad}})", "oth": f"=SUM({{{k}.oth}})"})


def eff(m, key, sheet, purpose, src, pre, keyf, keyh="Price Key"):
    b = mirror(m, key, sheet, purpose, src, f'OR({{{src}.st@0}}<>"Active",AND({{{src}.scen@0}}<>"Base",{{{src}.scen@0}}<>Ctl_Scen))')
    pre(b)
    b.grp("Effectivity").r("scen")
    b.c("key", keyh, keyf, "key")
    b.c("f", "Window Start", f"IF(ISNUMBER({{{src}.f@0}}),INT({{{src}.f@0}}),99999)", "date")
    b.c("to", "Window End", f"IF(ISNUMBER({{{src}.to@0}}),INT({{{src}.to@0}}),99999)", "date")
    b.c("code", "Selection Code", 'IF({scen}="Base",{n},{n}*1000)', "code", fmt="int")
    b.c("ovl", "Overlapping Records", 'COUNTIFS({key*},{key},{scen*},{scen},{f*},"<="&{to},{to*},">="&{f})-1', "count")
    return b


EFFC = lambda src: [srcbad(src), ("{ovl}>0", "OVERLAPPING RECORDS")]


def build_std(m):
    b = mirror(m, "txc_c", "Tax Rate Change Calc", "Effective windows of dated tax rate changes.", "txc")
    b.r("tgt").grp("Rate").r("rate").c("rec", "Recoverable Share", "N({txc.rec@0})", "%").c("ers", "Effective Recoverable Share", 'IF(Ctl_TaxReg="Registered",{rec},0)', "%")
    b.grp("Effectivity").c("key", "Rate Key", "{tgt}", "key").c("f", "Window Start", "IF(ISNUMBER({txc.f@0}),INT({txc.f@0}),99999)", "date").c("to", "Window End", "IF(ISNUMBER({txc.to@0}),INT({txc.to@0}),99999)", "date")
    b.c("code", "Selection Code", "{n}", "code", fmt="int").c("ovl", "Overlapping Records", 'COUNTIFS({key*},{key},{f*},"<="&{to},{to*},">="&{f})-1', "count")
    b.v(EFFC("txc")).done()

    # ---- prices
    def pre(b):
        b.r("mat").r("sup").grp("Price").r("q").r("p")
        b.l("mr", "Material Row", find("mat", "id", "{mat}"), "row")
        b.l("conv", "Base Units per Purchase Unit", at("muc", "conv", "{mr}", 0), "factor")
        b.c("up", "Price per Base Unit", 'IF(AND(N({q})>0,N({conv})>0,ISNUMBER({p})),{p}/({q}*{conv}),"")', "CAD/base unit")
    b = eff(m, "pa", "Price Applicability Calc", "Price records eligible for the selected scenario, with their effective window.", "price", pre, '{mat}&"|"&{sup}')
    b.v(EFFC("price") + [("N({conv})<=0", "INVALID UNIT")]).done()

    b = mirror(m, "muc", "Material Unit Cost", "Standard cost per usable unit of each material at the as-of date.", "mat", "FALSE()")
    b.r("name").r("type").r("pu").r("bu").r("sup").r("tax")
    b.grp("Units").l("ur", "Purchase Unit Row", find("unit", "id", "{pu}"), "row").l("br", "Base Unit Row", find("unit", "id", "{bu}"), "row")
    b.c("conv", "Base Units per Purchase Unit", f'IF(OR({{ur}}=0,{{br}}=0),0,IF({at("unit","base","{ur}")}={at("unit","base","{br}")},{at("unit","f","{ur}",0)}/{at("unit","f","{br}",1)},N({{mat.pack@0}})))', "factor")
    life(b, "mat")
    b.grp("Selected Price").l("asof", "As-Of Date", "Ctl_AsOf", "date").l("code", "Selection Code", selcode("pa", '{id}&"|"&{sup}', "{asof}"), "code", fmt="int").c("pr", "Price Record No", decode("{code}"), "row")
    b.l("q", "Purchase Qty", at("pa", "q", "{pr}"), "purchase units").l("p", "Purchase Price", at("pa", "p", "{pr}"), "CAD").r("y")
    b.grp("Unit Cost").c("uq", "Usable Qty", 'IF(OR({pr}=0,{conv}<=0,N({y})<=0,NOT(ISNUMBER({p}))),"",N({q})*{conv}*{y})', "base units")
    b.c("cb", "Cost per Base Unit", 'IF({uq}="","",N({p})/(N({q})*{conv}))', "CAD/base unit").c("cu", "Cost per Usable Unit", 'IF({uq}="","",N({p})/{uq})', "CAD/usable unit")
    b.c("ps", "Price Status", 'IF(OR({pr}=0,NOT(ISNUMBER({p}))),"MISSING INPUT",IF({p}=0,"CONFIRMED ZERO","OK"))', "status")
    b.grp("Usage").c("npu", "Purchase Lines", "COUNTIF({pu.mr},{n})", "count").c("nrl", "Recipe Lines", 'COUNTIFS({rlc.ir},{n},{rlc.type},"Material")', "count").c("npk", "Packaging Lines", "COUNTIF({pkc.mr},{n})", "count")
    b.v([srcbad("mat"), ("{conv}<=0", "INVALID UNIT"), (badyield("y"), "INVALID YIELD"), ('AND({pr}=0,{mat.st@0}="Active")', "NO APPLICABLE PRICE"), ("AND({pr}>0,NOT(ISNUMBER({p})))", "MISSING INPUT")]).done()

    # ---- labour
    def pre(b):
        b.r("lab").grp("Wage").r("w").r("bo").c("bur", "Effective Burden", 'IF({bo}="",Ctl_Burden,{bo})', "%")
    b = eff(m, "wa", "Wage Applicability Calc", "Wage records eligible for the selected scenario.", "wage", pre, "{lab}", "Wage Key")
    b.v(EFFC("wage") + [(neg("bur"), "MISSING BURDEN")]).done()

    b = mirror(m, "sl", "Standard Labour Calc", "Standard labour cost of each task mapped to a recipe.", "ram", 'OR({ram.st@0}<>"Active",{ram.scope@0}=0)')
    b.r("rm").r("rv").r("sa").c("lk", "Labour Key", 'IF({rv}="","R|"&{rm},"V|"&{rv})', "key").grp("Hours").l("sr", "Activity Row", find("sa", "id", "{sa}"), "row").l("lab", "Labour Role ID", at("sa", "lab", "{sr}"), "ID")
    b.r("q").l("h", "Hours per Driver Unit", at("sa", "h", "{sr}", 0), "person-hours").c("hrs", "Standard Labour Hours", "N({q})*N({h})", "person-hours")
    b.grp("Rate").l("asof", "As-Of Date", "Ctl_AsOf", "date").l("code", "Selection Code", selcode("wa", "{lab}", "{asof}"), "code", fmt="int").c("wr", "Wage Record No", decode("{code}"), "row")
    b.l("w", "Hourly Wage", at("wa", "w", "{wr}"), "CAD/hour").l("bur", "Effective Burden", at("wa", "bur", "{wr}"), "%").c("lw", "Loaded Hourly Cost", 'IF(OR(NOT(ISNUMBER({w})),NOT(ISNUMBER({bur}))),"",{w}*(1+{bur}))', "CAD/hour")
    b.grp("Cost").c("cost", "Standard Activity Cost", 'IF({lw}="","",{hrs}*{lw})', "CAD")
    b.v([srcbad("ram"), (f'{at("sa","st","{sr}")}<>"Active"', "INACTIVE ACTIVITY"), ("{wr}=0", "NO APPLICABLE WAGE"), ('{lw}=""', "MISSING INPUT"), ('AND({rv}<>"",COUNTIFS({rv.id},{rv},{rv.rm},{rm})=0)', "VERSION OF ANOTHER RECIPE")]).done()

    # ---- recipe versions
    def pre(b):
        b.r("rm").r("type").r("q").l("rr", "Recipe Row", find("rm", "id", "{rm}"), "row").l("u", "Output Unit", at("rm", "u", "{rr}"), "unit")
    b = eff(m, "rvc", "Recipe Version Calc", "Recipe versions eligible for the selected scenario.", "rv", pre, "{rm}", "Version Key")
    b.l("mst", "Recipe Status", at("rm", "st", "{rr}")).l("moff", "Recipe Inactive From", atn("rm", "off", "{rr}"), "month")
    b.c("last", "Last Valid Index", f'IF(AND({{mst}}="Inactive",ISNUMBER({{moff}})),{idx("{moff}")}-1,9999)', "index")
    b.l("own", "Version Labour Rows", 'COUNTIF({sl.lk},"V|"&{id})', "count").c("lk", "Labour Key", 'IF({own}>0,"V|"&{id},"R|"&{rm})', "key")
    b.c("nl", "Recipe Lines", "COUNTIF({rlc.vr},{n})", "count")
    b.v(EFFC("rv")).done()

    b = mirror(m, "rlc", "Recipe Line Calc", "Normalizes each recipe line to base units and costs it at standard rates.", "rl", 'OR({rl.st@0}<>"Active",{rl.scope@0}=0)')
    b.r("rv").r("type").r("inp")
    b.grp("Parent").l("vr", "Version Row", find("rv", "id", "{rv}"), "row").l("ptype", "Parent Type", at("rv", "type", "{vr}")).l("bq", "Batch Output Qty", at("rv", "q", "{vr}", 0), "output units")
    b.grp("Quantity").r("q").r("u")
    b.l("ir", "Input Row", f'IF({{type}}="Component",{find("rm","id","{inp}")},{find("muc","id","{inp}")})', "row")
    b.l("ibu", "Input Base Unit", f'IF({{type}}="Component",{at("rm","u","{ir}")},{at("muc","bu","{ir}")})', "unit")
    b.l("ur", "Unit Row", find("unit", "id", "{u}"), "row").l("br", "Input Unit Row", find("unit", "id", "{ibu}"), "row")
    b.c("cf", "Conversion Factor", f'IF(OR({{ur}}=0,{{br}}=0),0,IF(AND({{type}}="Component",{{u}}="batch"),1,IF(ISNUMBER({{rl.cf@0}}),{{rl.cf@0}},IF({at("unit","base","{ur}")}={at("unit","base","{br}")},{at("unit","f","{ur}",0)}/{at("unit","f","{br}",1)},0))))', "factor")
    b.c("nq", "Normalized Qty", "N({q})*{cf}", "input units").c("per", "Qty per Output Unit", "IF(N({bq})>0,{nq}/{bq},0)", "input units", fmt="rate")
    b.c("isb", "Batch Basis", 'IF(AND({type}="Component",{u}="batch"),1,0)', "0/1")
    b.grp("Direct Material").l("mc", "Material Unit Cost", f'IF({{type}}="Material",{at("muc","cu","{ir}")},"")', "CAD/unit").c("mx", "Direct Material Cost", 'IF({type}="Material",{nq}*N({mc}),0)', "CAD")
    b.c("mbad", "Line Failure", 'IFERROR(IF(OR({rl.bad@0}=1,{ir}=0,{cf}<=0,N({bq})<=0,AND({type}="Material",NOT(ISNUMBER({mc}))),AND({type}="Component",OR({ptype}="Component",IF(AND({type}="Component",{ir}>0),INDEX({rm.type},{ir}),"")<>"Component"))),1,0),1)', "0/1")
    b.grp("Component").l("ccode", "Component Selection Code", f'IF({{type}}="Component",{selcode("rvc","{inp}","Ctl_AsOf")},0)', "code", fmt="int").c("cr", "Component Version Row", decode("{ccode}"), "row")
    b.l("uc", "Unit Cost", f'IF({{type}}="Material",{{mc}},IF({{isb}}=1,{at("cc","bm","{cr}")},{at("cc","um","{cr}")}))', "CAD/unit")
    b.c("x", "Extended Cost", "{nq}*N({uc})", "CAD")
    b.l("ul", "Component Labour Rate", f'IF({{isb}}=1,{at("cc","bl","{cr}",0)},{at("cc","ul","{cr}",0)})', "CAD/unit").c("xl", "Extended Component Labour", "{nq}*N({ul})", "CAD")
    b.v([("{mbad}=1", "INVALID LINE OR UNIT"), ('AND({type}="Component",{cr}=0)', "NO COMPONENT VERSION"), (f'{at("cc","bad","{cr}",0)}=1', "INVALID COMPONENT")]).done()

    b = mirror(m, "cc", "Component Cost Calc", "Standard batch and unit cost of each component recipe version.", "rvc", '{rvc.type@0}<>"Component"')
    b.r("rm").l("name", "Recipe Name", at("rm", "name", "{rvc.rr@0}")).r("u").r("q")
    b.grp("Materials").l("nl", "Line Count", "COUNTIF({rlc.rv},{id})", "count").l("bm", "Batch Material Cost", "SUMIF({rlc.rv},{id},{rlc.mx})", "CAD").c("um", "Material Cost per Unit", "IF(N({q})>0,{bm}/{q},0)", "CAD/unit")
    b.grp("Labour").l("bl", "Batch Labour Cost", "SUMIF({sl.lk},{rvc.lk@0},{sl.cost})", "CAD").c("ul", "Labour Cost per Unit", "IF(N({q})>0,{bl}/{q},0)", "CAD/unit")
    b.c("lf", "Input Failures", "SUMIF({rlc.rv},{id},{rlc.mbad})+SUMIF({sl.lk},{rvc.lk@0},{sl.bad})", "count")
    b.v([srcbad("rvc"), ("{nl}=0", "NO RECIPE LINES"), ("{lf}>0", "INVALID INPUT LINE")]).done()

    b = mirror(m, "ruc", "Recipe Unit Cost", "Standard material and labour cost of each finished recipe version.", "rvc", '{rvc.type@0}<>"Finished Product"')
    b.r("rm").r("u").r("q")
    b.grp("Materials").l("nl", "Line Count", "COUNTIF({rlc.rv},{id})", "count").l("bm", "Batch Material Cost", "SUMIF({rlc.rv},{id},{rlc.x})", "CAD").c("um", "Material Cost per Unit", "IF(N({q})>0,{bm}/{q},0)", "CAD/unit")
    b.grp("Labour").l("ol", "Own Batch Labour", "SUMIF({sl.lk},{rvc.lk@0},{sl.cost})", "CAD").l("cl", "Component Batch Labour", "SUMIF({rlc.rv},{id},{rlc.xl})", "CAD").c("ul", "Labour Cost per Unit", "IF(N({q})>0,({ol}+{cl})/{q},0)", "CAD/unit")
    b.c("lf", "Input Failures", "SUMIF({rlc.rv},{id},{rlc.bad})+SUMIF({sl.lk},{rvc.lk@0},{sl.bad})", "count")
    b.v([srcbad("rvc"), ("{nl}=0", "NO RECIPE LINES"), ("{lf}>0", "INVALID INPUT LINE")]).done()

    # ---- overhead standards
    b = mirror(m, "occ", "Operating Cost Calc", "Operating costs in scope, with effective windows and standard rates.", "oc", 'OR({oc.st@0}<>"Active",AND({oc.scen@0}<>"Base",{oc.scen@0}<>Ctl_Scen))')
    b.r("name").r("cls").r("beh").r("drv").r("cp").r("rec").r("scen")
    b.grp("Window").c("f", "From Index", f"IF({{rec}}<>\"Recurring\",99999,IF(ISNUMBER({{oc.f@0}}),{idx('{oc.f@0}')},-9999))", "index").c("to", "To Index", f"IF(ISNUMBER({{oc.to@0}}),{idx('{oc.to@0}')},9999)", "index")
    b.c("oh", "Is Overhead", 'IF(OR({cls}="VOH",{cls}="FOH"),1,0)', "0/1")
    b.r("rpl").c("rr", "Replaced By Row", 'IF({scen}="Base",IFERROR(MATCH({id},{rpl*},0),0),0)', "row")
    b.c("rf", "Replaced From Index", "IF({rr}=0,99999,INDEX({f*},{rr}))", "index").c("rt", "Replaced To Index", "IF({rr}=0,-99999,INDEX({to*},{rr}))", "index")
    b.c("rid", "Resolved Cost Row", "IF({rr}=0,{n},{rr})", "row")
    b.grp("Payment and Tax").r("terms").r("tax").l("tmr", "Terms Row", 'IF({terms}="",0,' + find("terms", "id", "{terms}") + ")", "row")
    b.l("lag", "Settlement Lag Months", at("terms", "lag", "{tmr}", 0), "months").l("days", "Settlement Days", at("terms", "days", "{tmr}", 0), "days").l("adv", "Advance Payment Months", at("terms", "adv", "{tmr}", 0), "months").c("off", "Payment Offset Months", "N({lag})-N({adv})", "months")
    b.grp("Rates").r("amt", u="CAD").l("cr", "Cost Pool Row", find("cpool", "id", "{cp}"), "row").l("nc", "Normal Capacity", at("cpool", "nc", "{cr}", 0), "driver units")
    b.l("nd", "Normal Driver per Month", f'IF({{drv}}="Sessions",{atn("cpool","ns","{cr}")},IF({{drv}}="Kitchen hours",{atn("cpool","nh","{cr}")},""))', "driver units")
    taxlook(b, "tax", "Ctl_AsOf")
    b.c("load", "Standard Cost Load", "1+{tr}*(1-{trs})", "factor")
    b.c("std", "Standard Allocation Rate", 'IF({oh}=0,0,IF({drv}="Gross units",N({amt}),IF(N({nc})<=0,0,IF({drv}="Month",N({amt}),N({amt})*N({nd}))/{nc}))*{load})', "CAD/unit")
    b.c("smiss", "Normal Driver Missing", 'IF(AND({oh}=1,OR({drv}="Sessions",{drv}="Kitchen hours"),NOT(ISNUMBER({nd}))),1,0)', "0/1")
    b.c("now", "Applies at As-Of", "IF(AND({f}<=Ctl_AsOfI,{to}>=Ctl_AsOfI,OR(Ctl_AsOfI<{rf},Ctl_AsOfI>{rt})),1,0)", "0/1")
    b.v([srcbad("oc"), (f'AND({{oh}}=1,{at("cpool","type","{cr}")}<>"Overhead")', "INVALID COST POOL"), (f'AND({{tax}}<>"",{at("tax","st","{txr}")}<>"Active")', "INVALID TAX TREATMENT"),
         (f'AND({{rpl}}<>"",COUNTIFS({{oc.id}},{{rpl}},{{oc.cls}},{{cls}},{{oc.rec}},{{rec}})=0)', "REPLACEMENT MISMATCH")]).done()

    b = mirror(m, "soh", "Standard Overhead Rates", "Standard overhead per driver unit for each cost pool.", "cpool", "FALSE()")
    b.r("type").r("nc").grp("Standard Rates")
    b.l("v", "Std VOH Rate", sumifs("occ", "std", ("cp", "{id}"), ("cls", '"VOH"'), ("now", "1")), "CAD/unit")
    b.l("fc", "Std FOH Rate excluding Depreciation", sumifs("occ", "std", ("cp", "{id}"), ("cls", '"FOH"'), ("now", "1")), "CAD/unit")
    b.l("md", "Standard Manufacturing Depreciation", "SUMIF({ac.cp},{id},{ac.smd})", "CAD")
    b.c("f", "Std FOH Rate", "{fc}+IF(N({nc})>0,{md}/{nc},0)", "CAD/unit")
    b.l("smiss", "Missing Normal Drivers", sumifs("occ", "smiss", ("cp", "{id}"), ("now", "1")), "count")
    b.v([srcbad("cpool")]).done()

    # ---- packaging
    b = mirror(m, "pkc", "Packaging Line Calc", "Stage and standard cost of each packaging line.", "pk")
    b.r("type").r("tgt").r("mat").r("drv").r("q")
    b.grp("Classification").c("stg", "Stage", 'IF(OR({drv}="Gross production",{drv}="Sellable production"),"Production","Sale")')
    b.c("dk", "Driver Key", '{tgt}&"|"&{drv}', "key").c("sk", "Stage Key", '{tgt}&"|"&{stg}', "key")
    b.grp("Standard Cost").l("mr", "Material Row", find("muc", "id", "{mat}"), "row").l("uc", "Material Unit Cost", at("muc", "cu", "{mr}"), "CAD/unit").c("x", "Standard Cost per Driver Unit", "N({q})*N({uc})", "CAD/unit")
    b.l("last", "Last Valid Index", at("muc", "last", "{mr}", 9999), "index")
    b.c("used", "Target Used in Plans", 'IF({type}="Selling SKU",COUNTIF({rev.sku},{tgt}),COUNTIF({qty.prd},{tgt}))', "count")
    b.v([srcbad("pk"), (miss("uc"), "MISSING MATERIAL COST"), (f'{at("muc","type","{mr}")}="Ingredient"', "NOT A PACKAGING MATERIAL")]).done()

    # ---- standard UPC
    b = mirror(m, "supc", "Standard UPC", "Standard unit production cost of each physical product at normal capacity.", "prd", "FALSE()")
    b.r("name").r("rm").r("cp").r("meth")
    b.grp("Inputs").l("code", "Selection Code", selcode("rvc", "{rm}", "Ctl_AsOf"), "code", fmt="int").c("vr", "Version Row", decode("{code}"), "row")
    b.c("y", "Standard Production Yield", 'IF({prd.yo@0}="",Ctl_Yield,{prd.yo@0})', "%").c("wt", "Driver Weight", 'IF({prd.wt@0}="",1,{prd.wt@0})', "factor")
    b.l("cr", "Cost Pool Row", find("soh", "id", "{cp}"), "row"); life(b, "prd")
    b.grp("Per Gross Unit").l("dm", "Standard DM per Gross Unit", at("ruc", "um", "{vr}", 0), "CAD/unit").l("dl", "Standard DL per Gross Unit", at("ruc", "ul", "{vr}", 0), "CAD/unit")
    b.c("voh", "Standard VOH per Gross Unit", f'{at("soh","v","{cr}",0)}*{{wt}}', "CAD/unit").c("foh", "Standard FOH per Gross Unit", f'{at("soh","f","{cr}",0)}*{{wt}}', "CAD/unit")
    b.l("pg", "Packaging per Gross Unit", 'SUMIF({pkc.dk},{id}&"|Gross production",{pkc.x})', "CAD/unit").c("g", "Standard Cost per Gross Unit", "{dm}+{dl}+{voh}+{foh}+{pg}", "CAD/unit")
    b.grp("Per Sellable Unit").l("ps", "Packaging per Sellable Unit", 'SUMIF({pkc.dk},{id}&"|Sellable production",{pkc.x})', "CAD/unit").c("u", "Standard Cost per Sellable Unit", 'IF(AND(N({y})>0,{vr}>0),{g}/{y}+{ps},"")', "CAD/unit")
    b.l("sp", "Sale Packaging per Unit Sold", 'SUMIF({pkc.dk},{id}&"|Physical units sold",{pkc.x})', "CAD/unit")
    b.l("np", "Packaging Lines", "COUNTIF({pkc.tgt},{id})", "count").l("pf", "Packaging Failures", "SUMIF({pkc.tgt},{id},{pkc.bad})", "count")
    b.v([srcbad("prd"), ('AND({prd.st@0}="Active",{vr}=0)', "NO APPLICABLE RECIPE"), (f'AND({{vr}}>0,{at("ruc","bad","{vr}",1)}=1)', "INVALID RECIPE COST"), (f'AND({{vr}}>0,{at("ruc","u","{vr}")}<>{{prd.u@0}})', "UNIT MISMATCH"), (badyield("y"), "INVALID YIELD"),
         ('({prd.pkg@0}="Configured")<>({np}>0)', "PACKAGING SETUP MISMATCH"), ("{pf}>0", "INVALID PACKAGING"), (f'{at("soh","smiss","{cr}",0)}>0', "MISSING NORMAL DRIVER")]).done()

    b = mirror(m, "scc", "SKU Composition Calc", "Assigns each active composition line a slot and costs it at standard rates.", "sc")
    b.r("sku").r("prd").r("q")
    b.grp("Slot").c("slot", "Slot", "COUNTIF({sku^},{sku})", "index").c("key", "Slot Key", '{sku}&"|"&{slot}', "key")
    b.grp("Standard Cost").l("pr", "Product Row", find("supc", "id", "{prd}"), "row").l("u", "Standard Unit Cost", at("supc", "u", "{pr}", 0), "CAD/unit").c("x", "Extended Cost", "N({q})*N({u})", "CAD")
    b.c("sp", "Extended Sale Packaging", f'N({{q}})*{at("supc","sp","{pr}",0)}', "CAD")
    b.v([srcbad("sc"), (f'{at("supc","bad","{pr}",1)}=1', "INVALID PRODUCT COST")]).done()

    b = mirror(m, "ssku", "Standard SKU Cost", "Standard cost of each selling SKU. The reference price is the channel price in force at the as-of date, net of tax; with several channels the first Channel ID in alphabetical order is used.", "sku", "FALSE()")
    b.r("name").r("tax"); life(b, "sku")
    b.grp("Composition").l("nc", "Component Count", "COUNTIF({scc.sku},{id})", "count").l("pcs", "Physical Units", "SUMIF({scc.sku},{id},{scc.q})", "physical units").c("type", "SKU Type", 'IF(AND({nc}=1,{pcs}=1),"Single","Bundle")')
    b.grp("Standard Cost").l("c", "Component Cost", "SUMIF({scc.sku},{id},{scc.x})", "CAD")
    b.c("p", "Sale Packaging Cost", 'SUMIF({scc.sku},{id},{scc.sp})+SUMIF({pkc.dk},{id}&"|SKU units sold",{pkc.x})', "CAD").c("t", "Standard SKU Cost", "{c}+{p}", "CAD")
    b.grp("Reference Price").l("ro_", "Reference Order", "MINIFS({cpc.now},{cpc.sku},{id})", "index").c("rp", "Reference Price Row", "IF({ro_}>=99999,0,MOD({ro_},100))", "row")
    b.l("rch", "Reference Channel ID", at("cpc", "chn", "{rp}"), "ID").l("rpr", "Reference Channel Price", at("cpc", "np", "{rp}"), "CAD/SKU")
    b.c("rgp", "Standard Gross Profit", 'IF({rp}=0,"N/A",N({rpr})-{t})', "CAD/SKU").c("rgm", "Standard Gross Margin", 'IF(N({rpr})=0,"N/A",{rgp}/{rpr})', "%")
    b.grp("Inputs").l("np", "Packaging Lines", "COUNTIF({pkc.tgt},{id})", "count").c("f", "Input Failures", "SUMIF({scc.sku},{id},{scc.bad})+SUMIF({pkc.tgt},{id},{pkc.bad})", "count")
    b.v([srcbad("sku"), ('AND({sku.st@0}="Active",{nc}=0)', "NO COMPOSITION"), (f'{{nc}}>{cap("slots")}', "TOO MANY COMPONENTS"), ('AND({sku.st@0}="Active",({sku.pkg@0}="Configured")<>({np}>0))', "PACKAGING SETUP MISMATCH"), ("{f}>0", "INVALID COMPONENT COST")]).done()

    def pre(b):
        b.r("sku").r("chn").grp("Price").r("p").c("basis", "Price Basis", 'IF({cprice.basis@0}="",Ctl_Basis,{cprice.basis@0})').r("tax")
    b = eff(m, "cpc", "Channel Price Calc", "Channel prices eligible for the selected scenario.", "cprice", pre, '{sku}&"|"&{chn}')
    b.grp("Standard Price").c("live", "In Force at As-Of", "IF(AND({f}<=N(Ctl_AsOf),{to}>=N(Ctl_AsOf)),1,0)", "0/1")
    b.c("now", "Reference Order", 'IF({live}=1,IF({scen}="Base",10000,0)+100*COUNTIFS({sku*},{sku},{live*},1,{chn*},"<"&{chn})+{n},99999)', "index")
    b.l("etax", "Effective Tax Treatment ID", 'IF({tax}<>"",{tax},IFERROR(INDEX({sku.tax},MATCH({sku},{sku.id},0)),""))', "ID")
    taxlook(b, "etax", "Ctl_AsOf", rec=False)
    b.c("np", "Net Price", 'IF({basis}="Tax Inclusive",N({p})/(1+N({tr})),N({p}))', "CAD/SKU")
    b.v(EFFC("cprice")).done()
