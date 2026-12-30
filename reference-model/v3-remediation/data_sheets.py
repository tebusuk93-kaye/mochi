from dsl import *
from ids import FAM

# key: (V3 capacity, V2 capacity or None, basis)
CAP = {
    "sales": (800, 800, "Owner mandate"), "prod": (400, 400, "Owner mandate"), "shift": (400, 400, "Owner mandate"),
    "purch": (400, 400, "Owner mandate"), "opk": (800, 800, "Owner mandate"), "oxp": (200, 200, "Owner mandate"),
    "mat": (40, 40, "Owner mandate"), "rl": (100, 100, "Owner mandate"), "pk": (50, 50, "Owner mandate"),
    "slots": (4, 4, "Owner mandate (>=4)"), "months": (36, 36, "Owner mandate"),
    "asset": (24, 24, "V2 register"), "loan": (20, 20, "V2 register"), "cpool": (12, 12, "V2 register"),
    "oinv": (50, 50, "V2 register"), "ob": (20, 20, "V2 register"), "pool": (36, 36, "V2 register"),
    "price": (80, 40, "Raised so 40 materials can carry price changes"),
    "rm": (30, 30, "V2 DATA window"), "rv": (40, 30, "Raised to allow recipe versions"),
    "prd": (30, 30, "V2 DATA window"), "sku": (30, 30, "V2 DATA window"),
    "cprice": (60, 40, "Raised to allow price changes"), "sc": (60, 40, "Raised for assorted SKUs"),
    "lab": (20, 20, "V2 DATA window"), "wage": (30, 30, "V2 DATA window"), "sa": (30, 30, "V2 DATA window"),
    "ram": (40, 20, "Raised to match recipe count"), "oc": (30, 30, "V2 DATA window"),
    "chn": (10, None, "New"), "cust": (30, None, "New"), "sup": (20, None, "New"), "terms": (20, None, "New"),
    "tax": (10, None, "New"), "act": (40, None, "New"), "ses": (400, 400, "Matches Production Plan"),
    "disp": (50, None, "New"), "sched": (240, None, "New"), "own": (40, None, "New"), "ovr": (30, None, "New"),
    "cat": (80, None, "New"), "unit": (30, None, "New"),
    "txc": (30, None, "New"), "tadj": (60, None, "New"), "obo": (30, None, "New"), "icf": (40, None, "New"), "oic_d": (60, None, "New"), "wo": (40, None, "New"),
}


def cap(k):
    return CAP[k][0]


# id, name, category, label, unit, kind, overridable, demo
import datetime as dt
D = dt.date
ASM = [
    ("ASM-CURRENCY", "Currency", "Reporting", "Reporting Currency", "text", "text", 0, "CAD"),
    ("ASM-SCENARIO", "Scen", "Scenario", "Active Scenario", "text", "scen", 0, "Base"),
    ("ASM-CLASSIFICATION", "Class", "Classification", "Data Classification", "text", "class", 0, "DEMO"),
    ("ASM-COSTING", "Costing", "Costing", "Inventory Costing Method", "text", "costing", 0, "Periodic Weighted Average"),
    ("ASM-BURDEN", "Burden", "Labour", "Default Employer Burden", "%", "nonneg", 1, 0),
    ("ASM-YIELD", "Yield", "Yield", "Default Production Yield", "%", "yield", 1, 0.9),
    ("ASM-ASOF", "AsOf", "Costing", "Standard Cost As-Of Date", "date", "date", 0, D(2026, 1, 1)),
    ("ASM-ENTITY", "Entity", "Tax", "Income Tax Treatment of Entity", "text", "entity", 0, "Corporate"),
    ("ASM-TAX-INCOME", "TaxInc", "Tax", "Income Tax Rate", "%", "ratio", 1, 0),
    ("ASM-TAX-REMIT", "LagSales", "Tax", "Sales Tax Remittance Lag Months", "months", "lag", 0, 0),
    ("ASM-TAX-INCOME-PAY-LAG", "LagInc", "Tax", "Income Tax Payment Lag Months", "months", "lag", 0, 0),
    ("ASM-TAX-BASIS", "Basis", "Tax", "Default Price Tax Basis", "text", "basis", 0, "Tax Exclusive"),
    ("ASM-MIN-CASH", "MinCash", "Liquidity", "Minimum Desired Cash", "CAD", "nonneg", 1, 500),
    ("ASM-FORECAST-START", "Start", "Horizon", "Forecast Start Month", "month", "date", 0, D(2026, 1, 1)),
    ("ASM-HORIZON", "Hor", "Horizon", "Forecast Horizon Months", "months", "hor", 0, 36),
    ("ASM-FYE", "FYE", "Horizon", "Fiscal Year End Month", "month no", "fye", 0, 12),
    ("ASM-ANALYSIS-FROM", "AFrom", "Analysis", "Profitability Analysis From Month (blank = start)", "month", "odate", 0, None),
    ("ASM-ANALYSIS-TO", "ATo", "Analysis", "Profitability Analysis To Month (blank = end)", "month", "odate", 0, None),
    ("ASM-TAX-REG", "TaxReg", "Tax", "Sales Tax Registration", "text", "reg", 0, "Registered"),
    ("ASM-TAX-METHOD", "TaxMeth", "Tax", "Income Tax Basis", "text", "tmeth", 0, "Fiscal year with loss carryforward"),
    ("ASM-TAX-LOSS-OPEN", "LossOpen", "Tax", "Opening Tax Loss Carryforward", "CAD", "nonneg", 1, 0),
    ("ASM-TAX-LOSS-LIMIT", "LossLim", "Tax", "Maximum Share of Taxable Income Offset by Losses", "%", "ratio", 0, 1),
    ("ASM-PAYROLL-LAG", "LagPay", "Labour", "Payroll Payment Lag Months", "months", "lag", 0, 0),
    ("ASM-ALLOC", "Alloc", "Analysis", "Shared Fixed Cost Allocation", "text", "alloc", 0, "Revenue share"),
    ("ASM-DISCOUNT", "Disc", "Analysis", "Investment Discount Rate per Year (blank = not evaluated)", "%", "oratio", 0, None),
    ("ASM-ZERO-ACTIVITY", "Zero", "Planning", "Zero-Activity Plan Confirmation (blank = activity expected)", "text", "zero", 0, None),
]
OPTIONAL = ("odate", "oratio", "zero")
ZERO = "Confirmed zero activity"
CATS = [("scen", "Scenario"), ("mcat", "Material Category"), ("pcat", "Product Category"), ("dep", "Department"), ("acat", "Activity Type")]
NAMEH = {"terms": "Payment Terms Name", "tax": "Tax Treatment Name", "sup": "Supplier Name", "chn": "Channel Name", "cust": "Customer Name",
         "mat": "Material Name", "rm": "Recipe Name", "rv": "Recipe Name", "lab": "Labour Role Name", "sa": "Standard Activity Name",
         "cpool": "Cost Pool Name", "oc": "Operating Cost Name", "prd": "Product Name", "sku": "SKU Name", "act": "Activity Name",
         "pool": "Supply Pool Name", "ses": "Session Name", "loan": "Lender", "ob": "Account Name", "asm": "Assumption Name"}
KNOWN = lambda x: f'COUNTIFS({{cat.cat}},"Scenario",{{cat.v}},{x})>0'


def filled(cols):
    """Count of filled input cells on the row; formula columns are skipped."""
    seg, cur = [], []
    for c in cols:
        if c.kind == "I":
            cur.append(c.key)
        elif cur:
            seg.append(cur); cur = []
    if cur:
        seg.append(cur)
    return "COUNTA(" + ",".join(f"{{{s[0]}}}" if len(s) == 1 else f"{{{s[0]}}}:{{{s[-1]}}}" for s in seg) + ")"


def lookup(t, x, col=None):
    col = col or {"rv": "rn", "ses": "lbl"}.get(t, "name")
    return f'IFERROR(INDEX({{{t}.{col}}},MATCH({x},{{{t}.id}},0))&"","NOT FOUND")' 
BASIS = ["Tax Exclusive", "Tax Inclusive"]
LCLASS = ["Direct Production", "Indirect Manufacturing", "Selling", "Administrative"]
OCLASS = ["VOH", "FOH", "Selling Expense", "General and Administrative", "Other Operating Expense"]
ODRIVER = ["Gross units", "Sessions", "Kitchen hours", "Month", "Plan input"]
PDRIVER = ["Gross production", "Sellable production", "Physical units sold", "SKU units sold", "Orders"]
SETTLE = ["Cash", "Customer Credit", "Processor", "Supplier Credit"]
LOANM = ["Equal principal", "Equal payment", "Interest only", "Custom"]
ENUMS = {"reg": ["Registered", "Not registered"], "tmeth": ["Monthly positive income", "Fiscal year with loss carryforward"], "alloc": ["Revenue share", "Leave unallocated"]}
DS_OPT = ("price", "rv", "oc")
DS_ALL = ("mat", "rm", "lab", "prd", "sku", "tax") + DS_OPT
ITIMING = ["Accrue and pay in month", "Pay following month", "Pay at maturity"]
FAMILIES = [("sales", "Sales Plan"), ("prod", "Production Plan"), ("shift", "Shift Plan"), ("purch", "Purchase Plan"),
            ("oxp", "OPEX Plan"), ("asset", "CAPEX Plan"), ("loan", "Loan Terms"),
            ("own", "Owner Financing"), ("disp", "Material Disposal Plan"), ("tadj", "Income Tax Adjustments"), ("icf", "Investment Cash Flows"), ("oic_d", "Opening Invoices"), ("wo", "Receivable Write-offs")]
OINV_ACC = [("Customer AR", "OA-AR"), ("Processor Receivables", "OA-PAR"), ("Supplier AP", "OA-AP")]
OB = [("OA-CASH", "Cash", 1, 0, 0), ("OA-AR", "Customer AR", 1, 0, 1), ("OA-PAR", "Processor Receivables", 1, 0, 1),
      ("OA-INV", "Materials Inventory", 1, 1, 0), ("OA-PREP", "Prepaid Expenses", 1, 0, 1), ("OA-FA", "Gross Fixed Assets", 1, 1, 0),
      ("OA-AD", "Accumulated Depreciation", -1, 1, 0), ("OA-AP", "Supplier AP", -1, 0, 1), ("OA-ACCPAY", "Accrued Payroll", -1, 0, 1), ("OA-ACCEXP", "Accrued Expenses", -1, 0, 1),
      ("OA-DEFREV", "Deferred Revenue", -1, 0, 1), ("OA-ACCINT", "Accrued Interest", -1, 1, 0),
      ("OA-TAX", "Sales Tax Payable", -1, 0, 1), ("OA-ITAX", "Income Tax Payable", -1, 0, 1),
      ("OA-DEBT", "Debt Principal", -1, 1, 0), ("OA-EQUITY", "Contributed Capital", -1, 0, 0),
      ("OA-RE", "Retained Earnings", -1, 0, 0)]


def build_data(m):
    def sheet(k, name, purpose, gran, pk, note=""):
        return B(m, k, name, "DATA", purpose, gran, pk, cap(k), note=note)

    def lst(k, col="id"):
        n = "Rng_" + k
        m.lists[n] = (k, col)
        return n

    def name(b, k, h, f, x, targets, key=None, kind="L"):
        getattr(b, kind.lower())(key or k + "_n", h, f'IF({{{x}}}="","",{f})')
        b.cols[-1].fk = (x, targets)
        return b

    def fk(b, k, h, t, req=True, nh=None, nk=None):
        b.i(k, h, "ID", lst(t))
        b.fks.append((k, h, t, req))
        if nh is None:
            nh = h[:-3] + " Name" if ("Override" in h or "Default" in h) else NAMEH[t]
        if any(c.hdr == nh for c in b.cols):
            nh = h[:-3] + " " + nh
        return name(b, k, nh, lookup(t, f"{{{k}}}"), k, (t,), nk)

    def new(k, name, purpose, gran, pk, note=""):
        b = sheet(k, name, purpose, gran, pk, note)
        b.fks, b.req = [], []
        return b

    def req(b, k, h, u="text", dv=None, **kw):
        b.req.append((k, h, u))
        return b.i(k, h, u, dv, **kw)

    def look(b, k, h, t, x, col="name"):
        return b.l(k, h, f'IF({{{x}}}="","",{lookup(t, "{" + x + "}", col)})')

    def scope(b, k, val):
        """Validation, blocking failures and failures that belong only to other scenarios."""
        fams = dict(FAMILIES)
        parent = {"rl": ("rv", "rv"), "ram": ("rv", "rv"), "sched": ("loan", "loan")}.get(k)
        s = None
        if k in fams:
            s, eff = "{scen}", f"Scn_{k}"
        elif k == "oinv":
            s, eff = "{scen}", "Ctl_OInv"
        elif parent:
            x, t = parent
            b.l("pscn", "Parent Scenario", f'IF({{{x}}}="","",IFERROR(INDEX({{{t}.scen}},MATCH({{{x}}},{{{t}.id}},0))&"",""))', "enum")
            s = "{pscn}"
            eff = f"Scn_{t}" if t in fams else None
        elif any(c.key == "scen" for c in b.cols):
            s, eff = "{scen}", None
        if s is None:
            b.c("val", "Validation", val, "status", wrap=False)
            return b.c("bad", "Failure Flag", 'IF(OR({val}="",{val}="OK"),0,1)', "0/1", wrap=False)
        if eff:
            ins = f"OR({s}={eff},AND({s}=Ctl_Scen," + notin("st", STATUS) + "))" if k in fams else f"{s}={eff}"
        elif k in ("ovr", "obo"):
            ins = f"{s}=Ctl_Scen"
        else:
            ins = f'OR({s}="Base",{s}=Ctl_Scen)'
        # An unknown or blank scenario cannot be assigned to any scenario, so it is treated as global.
        b.c("scope", "In Selected Scenario", f'IF({{id}}="",IF({filled(b.cols)}=0,"",1),IF({s}="",1,IF({ins},1,IF({KNOWN(s)},0,1))))'.replace("{id}", "{a}" if k == "ovr" else "{id}"), "0/1", wrap=False)
        b.c("val", "Validation", val, "status", wrap=False)
        b.c("bad", "Failure Flag", 'IF(OR({val}="",{val}="OK"),0,{scope})', "0/1", wrap=False)
        return b.c("oth", "Other Scenario Flag", 'IF(OR({val}="",{val}="OK"),0,1-{scope})', "0/1", wrap=False)

    def finish(b, master=False, extra=(), tail=None):
        k0 = b.a[0]
        b.grp("Control")
        if master:
            b.i("st", "Status", "enum", STATUS).i("off", "Inactive From", "month")
            b.i("ds", "Data Status", "enum", DSTATUS)
        else:
            b.i("st", "Status", "enum", STATUS)
        opt = k0 in DS_OPT
        if opt:
            b.i("ds", "Data Status", "enum", DSTATUS)
        b.i("notes", "Notes")
        if master:
            b.c("avail", "Available for New Selection", 'IF({st}="Active","Yes","No")', "enum")
        if k0 in NAMEH and k0 not in ("rv", "ses", "loan"):
            b.c("dupn", "Name Check", 'IF({name}="","NO NAME",IF(COUNTIF({name*},{name})>1,"SHARED NAME - USE ID","UNIQUE"))', "enum")
        pre = FAM[k0][1]
        conds = [("{id}=\"\"", "MISSING ID"), ("COUNTIF({id*},{id})>1", "DUPLICATE ID"), (f'OR(LEFT({{id}},{len(pre)})<>"{pre}",LEN({{id}})<={len(pre)})', f"ID MUST START WITH {pre}"), (notin("st", STATUS), "MISSING STATUS")]
        if k0 == "rv":
            conds.insert(3, ('AND({rm}<>"",{ver}<>"",{id}<>{rm}&"-"&{ver})', "ID MUST BE RECIPE ID-VERSION"))
        for k, h, t, r in b.fks:
            c = f"COUNTIF({{{t}.id}},{{{k}}})=0"
            conds.append((f'OR({{{k}}}="",{c})' if r else f'AND({{{k}}}<>"",{c})', f"INVALID {h.upper()}"))
        for k, h, u in b.req:
            conds.append((f'{{{k}}}=""', f"MISSING {h.upper()}"))
        if any(k == "scen" for k, _, _ in b.req):
            conds.append((f"NOT({KNOWN('{scen}')})", "INVALID SCENARIO"))
        conds += list(extra)
        if opt:
            conds.append((f'AND({{ds}}<>"",{notin("ds", DSTATUS)})', "INVALID DATA STATUS"))
        if master:
            conds.append((notin("ds", DSTATUS), "MISSING DATA STATUS"))
        empty = filled(b.cols)
        for c in b.cols:
            if c.kind in "LC" and not c.fk and not c.f.startswith('IF({id}=""'):
                c.f = f'IF({{id}}="","",{c.f})'
        b.grp("Validation")
        scope(b, k0, f'IF({empty}=0,"",{chain(conds)})')
        b.gate = None
        return b.done()

    def plan(k, name, purpose, gran, pk, mh="Forecast Month"):
        b = new(k, name, purpose, gran, pk)
        b.i("id", pk, "ID").i("scen", "Scenario ID", "enum", "Rng_scen")
        b.req.append(("scen", "Scenario ID", "enum"))
        if mh:
            req(b, "m", mh, "month", "Rng_month")
        if k in ("sales", "prod", "shift", "purch", "oxp"):
            b.i("dt", {"sales": "Transaction Date", "prod": "Production Date", "shift": "Shift Date", "purch": "Receipt Date", "oxp": "Expense Date"}[k], "date")
        return b

    # ---------------- assumptions
    b = B(m, "asm", "Assumptions", "DATA", "Global assumptions and scenario selection. Blank means missing; 0 means confirmed zero.", "One assumption", "Assumption ID", len(ASM))
    b.s("id", "Assumption ID", "ID", w=24).s("cat", "Category").s("name", "Name", w=46).s("typ", "Data Type").s("u", "Unit")
    b.grp("Input").i("v", "Value", "value", w=26).i("st", "Status", "enum", DSTATUS).i("notes", "Notes", w=40)
    T = b.done()
    T.celldv = []
    for i, (a, n, c, lab, u, kind, o, d) in enumerate(ASM):
        T.cells[(i, "v")] = ("I", {"%": "pct", "date": "date", "month": "month", "CAD": "CAD", "months": "int", "month no": "int"}.get(u))
        dv = {"scen": "Rng_scen", "entity": ["Corporate", "Pass-through"], "basis": BASIS, "hor": "int:1:36", "fye": "int:1:12",
              "lag": "int:0:12", "date": "date", "odate": "date", "ratio": "ratio", "yield": "ratio", "nonneg": "pos",
              "class": ["DEMO", "FORECAST"], "costing": ["Periodic Weighted Average"], "oratio": "ratio", "zero": [ZERO], **ENUMS}.get(kind)
        if dv:
            T.celldv.append((f"{T.col['v'].L}{9 + i}", dv))
    b = new("ovr", "Assumption Overrides", "Scenario-specific replacements for overridable global assumptions.", "One assumption x scenario", "Assumption ID + Scenario ID")
    b.i("a", "Assumption ID", "ID", lst("asm"), w=24); name(b, "a", "Assumption Name", lookup("asm", "{a}"), "a", ("asm",)); b.cols[-1].w = 36
    b.i("scen", "Scenario ID", "enum", "Rng_scen").i("v", "Override Value", "value")
    b.grp("Validation"); scope(b, "ovr", 'IF(COUNTA({a},{scen}:{v})=0,"",' + chain([
        ('OR({a}="",COUNTIF({asm.id},{a})=0)', "INVALID ASSUMPTION ID"), ('OR({scen}="",{scen}="Base",COUNTIFS({cat.cat},"Scenario",{cat.v},{scen})=0)', "INVALID SCENARIO"), ("AND(" + ",".join(f'{{a}}<>"{a[0]}"' for a in ASM if a[6]) + ")", "NOT OVERRIDABLE"),
        ("COUNTIFS({a*},{a},{scen*},{scen})>1", "DUPLICATE OVERRIDE"), ("NOT(ISNUMBER({v}))", "MISSING VALUE")]) + ")").done()

    b = sheet("cat", "Category Master", "Owner-editable lists. Rows may be in any order.", "One allowed value", "Category + Allowed Value")
    b.i("cat", "Category", "enum", [c for _, c in CATS], w=20).i("v", "Allowed Value", w=24).i("d", "Description", w=50)
    b.grp("Validation").c("val", "Validation", 'IF(COUNTA({cat}:{d})=0,"",' + chain([(notin("cat", [c for _, c in CATS]), "UNKNOWN CATEGORY"), ('{v}=""', "MISSING VALUE"), ("COUNTIFS({cat*},{cat},{v*},{v})>1", "DUPLICATE")]) + ")", "status")
    b.c("bad", "Failure Flag", 'IF(OR({val}="",{val}="OK"),0,1)', "0/1").done()

    b = sheet("unit", "Unit Conversion Master", "Units and their conversion to a base unit. Units convert only within the same base unit.", "One unit", "Unit")
    b.i("id", "Unit", "unit").i("dim", "Dimension", "enum", ["Mass", "Volume", "Count", "Package", "Batch"]).i("base", "Base Unit", "unit").i("f", "Factor to Base Unit", "factor", "pos")
    b.grp("Validation").c("val", "Validation", 'IF(COUNTA({id}:{f})=0,"",' + chain([('{id}=""', "MISSING UNIT"), ("COUNTIF({id*},{id})>1", "DUPLICATE UNIT"), ('{base}=""', "MISSING BASE UNIT"), (nonpos("f"), "INVALID FACTOR")]) + ")", "status")
    b.c("bad", "Failure Flag", 'IF(OR({val}="",{val}="OK"),0,1)', "0/1").done()

    # ---------------- trading
    b = new("terms", "Payment Terms Master", "Settlement timing and processing fees for customers, processors and suppliers.", "One payment term", "Payment Terms ID")
    b.i("id", "Payment Terms ID", "ID").i("name", "Terms Name")
    b.grp("Settlement"); req(b, "type", "Settlement Type", "enum", SETTLE); req(b, "lag", "Settlement Lag Months", "months", "int:0:24")
    b.i("days", "Settlement Days", "days", "int:0:730").i("adv", "Advance Payment Months", "months", "int:0:12")
    b.grp("Customer Deposits").i("dp", "Deposit Share", "%", "ratio").i("dl", "Deposit Lead Months", "months", "int:1:12")
    b.grp("Processing Fees"); req(b, "fp", "Fee Percentage", "%", "ratio"); req(b, "ff", "Fixed Fee per Order", "CAD/order", "pos")
    b.i("fb", "Fee Base", "enum", ["Gross invoice", "Net of tax"]).i("ftm", "Fee Settlement", "enum", ["Paid in month of sale", "Deducted at settlement"])
    finish(b, extra=[(f'AND({{days}}<>"",{neg("days")})', "INVALID DAYS"), (f'AND({{adv}}<>"",{neg("adv")})', "INVALID ADVANCE"), ('AND(N({adv})>0,OR(N({lag})>0,N({days})>0))', "ADVANCE AND LAG CONFLICT"),
                     (f'AND({{dp}}<>"",{badratio("dp")})', "INVALID DEPOSIT"), ('AND(N({dp})>0,N({dl})<1)', "MISSING DEPOSIT LEAD"),
                     ('AND({fb}<>"",{fb}<>"Gross invoice",{fb}<>"Net of tax")', "INVALID FEE BASE"), ('AND({ftm}<>"",{ftm}<>"Paid in month of sale",{ftm}<>"Deducted at settlement")', "INVALID FEE SETTLEMENT"), (notin("type", SETTLE), "INVALID SETTLEMENT TYPE"), (neg("lag"), "INVALID LAG"), (badratio("fp"), "INVALID FEE"), (neg("ff"), "INVALID FEE")])

    b = new("tax", "Tax Treatment Master", "Sales and purchase tax rates. Enter 0 for an exempt treatment.", "One tax treatment", "Tax Treatment ID")
    b.i("id", "Tax Treatment ID", "ID").i("name", "Treatment Name")
    b.grp("Tax"); req(b, "rate", "Tax Rate", "%", "ratio"); req(b, "rec", "Recoverable Share", "%", "ratio")
    b.i("ds", "Data Status", "enum", DSTATUS)
    finish(b, extra=[(badratio("rate"), "INVALID RATE"), (badratio("rec"), "INVALID RECOVERABLE SHARE"), (notin("ds", DSTATUS), "MISSING DATA STATUS")])

    b = new("txc", "Tax Rate Changes", "Effective-dated replacement rates. Enter INCOME as the target to change the income tax rate.", "One dated rate change", "Rate Change ID")
    b.i("id", "Rate Change ID", "ID"); req(b, "tgt", "Tax Treatment ID or INCOME", "ID", "Rng_txt", w=20)
    name(b, "tgt", "Tax Name", 'IF({tgt}="INCOME","Income tax",' + lookup("tax", "{tgt}") + ")", "tgt", ("tax",))
    b.grp("Tax"); req(b, "rate", "Tax Rate", "%", "ratio"); b.i("rec", "Recoverable Share", "%", "ratio")
    b.grp("Effectivity"); req(b, "f", "Effective From", "date"); b.i("to", "Effective To", "date")
    finish(b, extra=[('AND({tgt}<>"INCOME",COUNTIF({tax.id},{tgt})=0)', "INVALID TARGET"), (badratio("rate"), "INVALID RATE"), (f'AND({{tgt}}<>"INCOME",{badratio("rec")})', "INVALID RECOVERABLE SHARE"), ('AND({to}<>"",{to}<{f})', "END BEFORE START")])

    b = new("sup", "Supplier Master", "Suppliers and their default payment terms.", "One supplier", "Supplier ID")
    b.i("id", "Supplier ID", "ID").i("name", "Supplier Name"); b.grp("Terms"); fk(b, "terms", "Payment Terms ID", "terms"); finish(b)
    b = new("chn", "Sales Channel Master", "Sales channels and their default settlement terms.", "One channel", "Channel ID")
    b.i("id", "Channel ID", "ID").i("name", "Channel Name"); b.grp("Terms"); fk(b, "terms", "Payment Terms ID", "terms"); finish(b)
    b = new("cust", "Customer Master", "Customers. Customer terms, when given, replace the channel terms.", "One customer", "Customer ID")
    b.i("id", "Customer ID", "ID").i("name", "Customer Name"); b.grp("Terms"); fk(b, "chn", "Channel ID", "chn", False); fk(b, "terms", "Payment Terms ID", "terms", False); finish(b)

    # ---------------- materials
    b = new("mat", "Ingredients Master", "Ingredients, packaging and consumables.", "One material", "Material ID")
    b.i("id", "Material ID", "ID").i("name", "Material Name").i("cat", "Category", "enum", "Rng_mcat"); req(b, "type", "Material Type", "enum", ["Ingredient", "Packaging", "Consumable"])
    b.grp("Units"); req(b, "pu", "Purchase Unit", "unit", lst("unit")); req(b, "bu", "Base Unit", "unit", lst("unit"))
    b.i("pack", "Base Units per Package", "base units", "pos"); req(b, "y", "Usable Yield", "%", "ratio")
    b.grp("Purchasing"); fk(b, "sup", "Default Supplier ID", "sup"); fk(b, "tax", "Tax Treatment ID", "tax")
    finish(b, True, [(badyield("y"), "INVALID YIELD")])

    def dated(b):
        b.grp("Effectivity"); req(b, "scen", "Scenario ID", "enum", "Rng_scen"); req(b, "f", "Effective From", "date"); b.i("to", "Effective To", "date")
        return [('AND({to}<>"",{to}<{f})', "END BEFORE START")]

    b = new("price", "Supplier Price Master", "Effective-dated supplier prices. Blank price is missing; 0 is a confirmed zero price.", "One price record", "Price Record ID")
    b.i("id", "Price Record ID", "ID"); fk(b, "mat", "Material ID", "mat", nk="mn"); fk(b, "sup", "Supplier ID", "sup")
    b.grp("Price"); req(b, "q", "Purchase Qty", "purchase units", "pos"); req(b, "p", "Purchase Price", "CAD", "pos")
    x = dated(b); finish(b, extra=x + [(nonpos("q"), "INVALID QTY"), (neg("p"), "INVALID PRICE")])

    # ---------------- recipes
    b = new("rm", "Recipe Master", "Stable identity of each component or finished recipe. Leave Output Product ID blank for components.", "One recipe", "Recipe ID")
    b.i("id", "Recipe ID", "ID", w=16).i("name", "Recipe Name"); b.grp("Output"); req(b, "type", "Recipe Type", "enum", ["Component", "Finished Product"]); fk(b, "out", "Output Product ID", "prd", False, nh="Output Product Name")
    req(b, "u", "Output Unit", "unit", lst("unit"))
    finish(b, True, [('AND({out}<>"",{type}="Component")', "COMPONENT HAS NO OUTPUT PRODUCT")])
    b = new("rv", "Recipe Version Register", "Effective-dated versions of each recipe.", "One recipe version", "Recipe Version ID")
    b.i("id", "Recipe Version ID", "ID", w=20); fk(b, "rm", "Recipe ID", "rm", nk="rn"); look(b, "type", "Recipe Type", "rm", "rm", "type")
    b.grp("Version"); req(b, "ver", "Recipe Version"); req(b, "q", "Batch Output Qty", "output units", "pos")
    x = dated(b); finish(b, extra=x + [(nonpos("q"), "INVALID BATCH OUTPUT")])
    b = new("rl", "Recipe Composition", "Inputs consumed by one batch of a recipe version.", "One recipe line", "Recipe Line ID")
    b.i("id", "Recipe Line ID", "ID"); fk(b, "rv", "Recipe Version ID", "rv")
    b.grp("Input"); req(b, "type", "Input Type", "enum", ["Material", "Component"])
    lst("rm"); req(b, "inp", "Input ID", "ID", 'IF({type}="Component",Rng_rm,Rng_mat)', w=16)
    name(b, "inp", "Input Name", 'IF({type}="Component",' + lookup("rm", "{inp}") + "," + lookup("mat", "{inp}") + ")", "inp", ("mat", "rm"), "inm")
    b.grp("Quantity"); req(b, "q", "Consumption Qty per Batch", "consumption units", "pos"); req(b, "u", "Consumption Unit", "unit", lst("unit")); b.i("cf", "Conversion Override", "factor", "pos")
    finish(b, extra=[('{inm}="NOT FOUND"', "INVALID INPUT ID"), (neg("q"), "INVALID QTY")])

    # ---------------- labour
    b = new("lab", "Labour Master", "Stable identity of each labour role.", "One labour role", "Labour Role ID")
    b.i("id", "Labour Role ID", "ID").i("name", "Role Name").i("dep", "Department", "enum", "Rng_dep"); req(b, "cls", "Classification", "enum", LCLASS)
    finish(b, True, [(notin("cls", LCLASS), "INVALID CLASSIFICATION")])
    b = new("wage", "Wage History", "Effective-dated hourly wages.", "One wage record", "Wage Record ID")
    b.i("id", "Wage Record ID", "ID"); fk(b, "lab", "Labour Role ID", "lab", nk="ln")
    b.grp("Wage"); req(b, "w", "Hourly Wage", "CAD/hour", "pos"); b.i("bo", "Employer Burden Override", "%", "pos")
    x = dated(b); finish(b, extra=x + [(neg("w"), "INVALID WAGE"), (f'AND({{bo}}<>"",{neg("bo")})', "INVALID BURDEN")])
    b = new("sa", "Standard Labour Activities", "Standard tasks used for standard costing only.", "One standard task", "Standard Activity ID")
    b.i("id", "Standard Activity ID", "ID").i("name", "Activity Name"); b.grp("Standard"); fk(b, "lab", "Labour Role ID", "lab"); b.i("drv", "Activity Driver"); req(b, "h", "Hours per Driver Unit", "person-hours", "pos"); b.i("u", "Driver Unit")
    finish(b, extra=[(neg("h"), "INVALID HOURS")])
    b = new("ram", "Recipe Labour Mapping", "Standard tasks for one batch. Rows with a Recipe Version ID replace the recipe-wide rows for that version.", "One recipe or version x task", "Map ID")
    b.i("id", "Map ID", "ID"); fk(b, "rm", "Recipe ID", "rm"); fk(b, "rv", "Recipe Version ID", "rv", False, nh="Version Recipe Name"); fk(b, "sa", "Standard Activity ID", "sa"); b.grp("Quantity"); req(b, "q", "Driver Qty per Batch", "driver units", "pos")
    finish(b, extra=[(neg("q"), "INVALID QTY")])

    # ---------------- costs
    b = new("cpool", "Cost Pool Master", "Manufacturing overhead pools and their normal monthly capacity.", "One cost pool", "Cost Pool ID")
    b.i("id", "Cost Pool ID", "ID", w=16).i("name", "Cost Pool Name"); b.grp("Capacity"); req(b, "type", "Pool Type", "enum", ["Overhead", "No overhead"]); b.i("u", "Driver Unit"); b.i("nc", "Normal Capacity", "driver units/month", "pos").i("ns", "Normal Sessions", "sessions/month", "pos").i("nh", "Normal Kitchen Hours", "hours/month", "pos")
    finish(b, extra=[(f'AND({{type}}="Overhead",{nonpos("nc")})', "MISSING NORMAL CAPACITY")])
    b = new("oc", "Operating Cost Master", "Overhead and operating expenses. Recurring costs apply between the effective dates.", "One operating cost", "Operating Cost ID")
    b.i("id", "Operating Cost ID", "ID", w=16).i("name", "Cost Name").i("dep", "Department", "enum", "Rng_dep")
    b.grp("Classification"); req(b, "cls", "Classification", "enum", OCLASS); req(b, "beh", "Behaviour", "enum", ["Fixed", "Variable"]); req(b, "drv", "Cost Driver", "enum", ODRIVER); b.i("u", "Driver Unit")
    b.grp("Amount"); req(b, "amt", "Amount", "CAD per driver or month", "pos", fmt="CAD"); fk(b, "cp", "Cost Pool ID", "cpool", False); req(b, "rec", "Recurrence", "enum", ["Recurring", "Plan only"])
    b.grp("Payment and Tax"); fk(b, "terms", "Payment Terms ID", "terms", False); fk(b, "tax", "Tax Treatment ID", "tax", False)
    b.grp("Effectivity"); req(b, "scen", "Scenario ID", "enum", "Rng_scen"); b.i("rpl", "Replaces Cost ID", "ID", lst("oc"))
    name(b, "rpl", "Replaced Cost Name", 'IFERROR(INDEX({name*},MATCH({rpl},{id*},0))&"","NOT FOUND")', "rpl", ("oc",), kind="C"); b.i("f", "Effective From", "month").i("to", "Effective To", "month")
    finish(b, extra=[('AND({rpl}<>"",OR({scen}="Base",{rpl}={id},COUNTIFS({id*},{rpl},{scen*},"Base")=0))', "INVALID REPLACED COST"), ('AND({rpl}<>"",COUNTIFS({rpl*},{rpl},{scen*},{scen},{st*},"Active")>1)', "DUPLICATE REPLACEMENT"), (neg("amt"), "INVALID AMOUNT"), ('AND(OR({cls}="VOH",{cls}="FOH"),{cp}="")', "MISSING COST POOL"), ('AND({rec}="Recurring",{f}="")', "MISSING EFFECTIVE FROM"),
                     ('AND({cls}="VOH",OR({rec}<>"Recurring",AND({drv}<>"Gross units",{drv}<>"Sessions",{drv}<>"Kitchen hours")))', "INVALID VOH DRIVER"),
                     ('AND({cls}="FOH",OR({rec}<>"Recurring",{drv}<>"Month"))', "INVALID FOH DRIVER"),
                     ('AND({cls}<>"VOH",{cls}<>"FOH",{rec}="Recurring",{drv}<>"Month")', "RECURRING OPEX NEEDS MONTH DRIVER")])

    # ---------------- products
    b = new("prd", "Physical Product Master", "Items produced or prepared.", "One physical product", "Physical Product ID")
    b.i("id", "Physical Product ID", "ID").i("name", "Product Name").i("cat", "Category", "enum", "Rng_pcat")
    b.grp("Production"); fk(b, "rm", "Recipe ID", "rm"); req(b, "u", "Physical Unit", "unit", lst("unit")); req(b, "meth", "Production Method", "enum", ["Batch", "Made to order"]); req(b, "pol", "Inventory Policy", "enum", ["Same-day dispose", "Made to order"]); b.i("yo", "Production Yield Override", "%", "ratio")
    b.grp("Costing"); fk(b, "cp", "Cost Pool ID", "cpool"); b.i("wt", "Overhead Driver Weight", "factor", "pos"); req(b, "pkg", "Packaging Setup", "enum", ["Configured", "None confirmed"])
    finish(b, True, [(f'AND({{yo}}<>"",{badyield("yo")})', "INVALID YIELD"), (f'AND({{wt}}<>"",{neg("wt")})', "INVALID WEIGHT"), ('({meth}="Made to order")<>({pol}="Made to order")', "METHOD AND POLICY CONFLICT")])
    b = new("sku", "Selling SKU Master", "What the customer buys.", "One selling SKU", "Selling SKU ID")
    b.i("id", "Selling SKU ID", "ID").i("name", "SKU Name"); b.grp("Selling"); req(b, "u", "Selling Unit", "unit", lst("unit")); fk(b, "tax", "Default Tax Treatment ID", "tax"); req(b, "pkg", "Packaging Setup", "enum", ["Configured", "None confirmed"])
    finish(b, True)
    b = new("sc", "SKU Composition", "Physical products inside each selling SKU (up to 4 lines per SKU).", "One SKU contents line", "Composition ID")
    b.i("id", "Composition ID", "ID"); fk(b, "sku", "Selling SKU ID", "sku"); fk(b, "prd", "Physical Product ID", "prd", nk="pn"); b.grp("Quantity"); req(b, "q", "Qty per SKU", "physical units", "pos")
    finish(b, extra=[(nonpos("q"), "INVALID QTY"), ('AND({st}="Active",COUNTIFS({sku*},{sku},{prd*},{prd},{st*},"Active")>1)', "DUPLICATE COMPONENT"),
                     (f'AND({{st}}="Active",COUNTIFS({{sku*}},{{sku}},{{st*}},"Active")>{cap("slots")})', "TOO MANY COMPONENTS")])
    b = new("cprice", "Channel Price Master", "Effective-dated selling prices by SKU and channel.", "One channel price record", "Channel Price ID")
    b.i("id", "Channel Price ID", "ID", w=16); fk(b, "sku", "Selling SKU ID", "sku"); fk(b, "chn", "Channel ID", "chn")
    b.grp("Price"); req(b, "p", "Default Price", "CAD/SKU", "pos"); b.i("basis", "Price Basis", "enum", BASIS); fk(b, "tax", "Tax Treatment ID", "tax", False)
    x = dated(b); finish(b, extra=x + [(neg("p"), "INVALID PRICE")])
    b = new("pk", "Packaging Composition", "Packaging consumed in production or at sale. The stage follows from the driver.", "One packaging line", "Packaging Composition ID")
    b.i("id", "Packaging Composition ID", "ID"); req(b, "type", "Target Type", "enum", ["Physical Product", "Selling SKU"])
    req(b, "tgt", "Target ID", "ID", 'IF({type}="Selling SKU",Rng_sku,Rng_prd)')
    name(b, "tgt", "Target Name", 'IF({type}="Selling SKU",' + lookup("sku", "{tgt}") + "," + lookup("prd", "{tgt}") + ")", "tgt", ("prd", "sku"))
    b.grp("Packaging"); fk(b, "mat", "Packaging Material ID", "mat", nh="Packaging Material Name"); req(b, "drv", "Consumption Driver", "enum", PDRIVER); req(b, "q", "Qty per Driver Unit", "base units", "pos")
    finish(b, extra=[(neg("q"), "INVALID QTY"), ('IF({type}="Selling SKU",COUNTIF({sku.id},{tgt}),COUNTIF({prd.id},{tgt}))=0', "INVALID TARGET ID"),
                     ('({type}="Selling SKU")<>OR({drv}="SKU units sold",{drv}="Orders")', "DRIVER DOES NOT MATCH TARGET")])

    # ---------------- activities
    b = new("act", "Activity Master", "Events and ongoing activities.", "One activity", "Activity ID")
    b.i("id", "Activity ID", "ID").i("name", "Activity Name").i("type", "Activity Type", "enum", "Rng_acat"); b.grp("Timing"); b.i("f", "Start Date", "date").i("to", "End Date", "date"); finish(b)
    b = new("pool", "Supply Pool Master", "Supply pools: one selling day, or a labelled monthly approximation.", "One supply pool", "Supply Pool ID")
    b.i("id", "Supply Pool ID", "ID").i("name", "Pool Name"); b.grp("Supply"); req(b, "d", "Supply Date", "date"); req(b, "gran", "Period Granularity", "enum", ["Day", "Month (approximation)"]); fk(b, "act", "Activity ID", "act", False); b.i("scen", "Scenario ID", "enum", "Rng_scen"); finish(b, extra=[('AND({scen}<>"",COUNTIFS({cat.cat},"Scenario",{cat.v},{scen})=0)', "INVALID SCENARIO")])
    b = new("ses", "Production Session Master", "Production sessions. Session counts and kitchen hours drive session-based overhead.", "One production session", "Production Session ID")
    b.i("id", "Production Session ID", "ID").i("name", "Session Name"); b.grp("Session"); req(b, "m", "Session Month", "month", "Rng_month"); fk(b, "cp", "Cost Pool ID", "cpool", False); b.i("cnt", "Number of Sessions", "sessions", "pos").i("h", "Kitchen Hours", "hours", "pos")
    b.c("lbl", "Session Shown on Plans", 'IF({name}<>"",{name}&"","Session "&IF(ISNUMBER({m}),TEXT({m},"mmm yyyy"),"")&IF({cp_n}="",""," - "&{cp_n}))', w=26); finish(b)

    # ---------------- plans

    b = plan("sales", "Sales Plan", "Requested and approved sales.", "One sales line", "Sales Plan ID")
    b.grp("Where"); fk(b, "pool", "Supply Pool ID", "pool"); fk(b, "act", "Activity ID", "act"); fk(b, "chn", "Channel ID", "chn"); fk(b, "cust", "Customer ID", "cust", False)
    b.grp("What"); fk(b, "sku", "Selling SKU ID", "sku"); req(b, "rq", "Requested Qty", "SKUs", "pos"); req(b, "aq", "Approved Qty", "SKUs", "pos"); b.i("ord", "Order Count", "orders", "pos")
    b.grp("Overrides"); b.i("po", "Unit Price Override", "CAD/SKU", "pos").i("bo", "Price Basis Override", "enum", BASIS).i("disc", "Discount", "%", "ratio")
    fk(b, "to", "Payment Terms Override ID", "terms", False); fk(b, "txo", "Tax Treatment Override ID", "tax", False)
    finish(b, extra=[(f'AND({{disc}}<>"",{badratio("disc")})', "INVALID DISCOUNT"), (f'AND({{ord}}<>"",{neg("ord")})', "INVALID ORDER COUNT"), (neg("rq"), "INVALID QTY"), (neg("aq"), "INVALID QTY"), ("{aq}>{rq}", "APPROVED EXCEEDS REQUESTED")])

    b = plan("prod", "Production Plan", "Gross production by supply pool and session. Leave gross blank for made-to-order products.", "One production line", "Production Plan ID")
    b.grp("Where"); fk(b, "pool", "Supply Pool ID", "pool"); fk(b, "act", "Activity ID", "act", False); fk(b, "ses", "Production Session ID", "ses", False)
    b.grp("What"); fk(b, "prd", "Physical Product ID", "prd"); b.i("q", "Planned Gross Qty", "physical units", "pos").i("yo", "Production Yield Override", "%", "ratio").i("ab", "Abnormal Loss Qty", "physical units", "pos")
    finish(b, extra=[(f'AND({{q}}<>"",{neg("q")})', "INVALID QTY"), (f'AND({{yo}}<>"",{badyield("yo")})', "INVALID YIELD"), (f'AND({{ab}}<>"",{neg("ab")})', "INVALID LOSS")])

    b = plan("shift", "Shift Plan", "Paid shifts. A shift with a session and no product is shared by all products of that session.", "One shift", "Shift Plan ID")
    b.grp("Where"); fk(b, "ses", "Production Session ID", "ses", False); fk(b, "pool", "Supply Pool ID", "pool", False); fk(b, "act", "Activity ID", "act", False); fk(b, "prd", "Physical Product ID", "prd", False)
    b.grp("Staffing"); fk(b, "lab", "Labour Role ID", "lab"); req(b, "e", "Employees", "people", "pos"); req(b, "h", "Paid Hours per Employee", "hours", "pos"); req(b, "rep", "Repetitions", "shifts", "pos")
    b.grp("Overrides"); b.i("wo", "Wage Override", "CAD/hour", "pos").i("bo", "Burden Override", "%", "pos").i("co", "Classification Override", "enum", LCLASS).i("lo", "Payment Lag Override", "months", "int:0:12")
    finish(b, extra=[(f'AND({{lo}}<>"",{neg("lo")})', "INVALID LAG"), (neg("e"), "INVALID EMPLOYEES"), (neg("h"), "INVALID HOURS"), (nonpos("rep"), "INVALID REPETITIONS")])

    b = plan("purch", "Purchase Plan", "Planned material purchases in purchase units.", "One purchase", "Purchase Plan ID")
    b.grp("What"); fk(b, "mat", "Material ID", "mat"); fk(b, "sup", "Supplier ID", "sup", False); req(b, "q", "Purchase Qty", "purchase units", "pos")
    b.grp("Overrides"); b.i("po", "Unit Price Override", "CAD/purchase unit", "pos"); fk(b, "to", "Payment Terms Override ID", "terms", False); fk(b, "txo", "Tax Treatment Override ID", "tax", False)
    finish(b, extra=[(neg("q"), "INVALID QTY"), (f'AND({{po}}<>"",{neg("po")})', "INVALID PRICE")])

    b = plan("disp", "Material Disposal Plan", "Expired or discarded raw materials and packaging.", "One disposal", "Disposal ID")
    b.grp("What"); fk(b, "mat", "Material ID", "mat"); req(b, "q", "Disposal Qty", "usable base units", "pos"); finish(b, extra=[(neg("q"), "INVALID QTY")])

    b = plan("oxp", "OPEX Plan", "Month-specific expenses and replacements of recurring expenses.", "One expense plan line", "OPEX Plan ID")
    b.grp("What"); fk(b, "oc", "Operating Cost ID", "oc"); fk(b, "act", "Activity ID", "act", False); fk(b, "chn", "Channel ID", "chn", False)
    req(b, "type", "Plan Type", "enum", ["Additional", "Replacement Override", "Confirm Recurring"])
    b.grp("Amount"); b.i("q", "Driver Qty", "driver units", "pos").i("ro", "Rate Override", "CAD/driver", "pos").i("fo", "Fixed Amount Override", "CAD", "pos")
    b.grp("Payment and Tax"); fk(b, "to", "Payment Terms Override ID", "terms", False); fk(b, "txo", "Tax Treatment Override ID", "tax", False)
    finish(b, extra=[('AND({ro}<>"",{q}="")', "MISSING DRIVER QTY")] + [(f'AND({{{k}}}<>"",{neg(k)})', "INVALID AMOUNT") for k in ("q", "ro", "fo")])

    b = plan("asset", "CAPEX Plan", "New and existing fixed assets.", "One asset", "Asset ID", None)
    b.i("name", "Asset Name").i("cat", "Category"); b.grp("Acquisition"); req(b, "org", "Asset Origin", "enum", ["New", "Existing"]); b.i("m", "Purchase Month", "month", "Rng_month").i("dt", "Purchase Date", "date"); req(b, "svc", "In-service Month", "month"); req(b, "cost", "Acquisition Cost", "CAD", "pos"); b.i("lag", "Payment Lag Months", "months", "int:0:24"); fk(b, "terms", "Payment Terms ID", "terms", False); fk(b, "tax", "Tax Treatment ID", "tax", False)
    b.grp("Depreciation"); b.i("dmth", "Depreciation Method", "enum", ["Straight line"]); req(b, "res", "Residual Value", "CAD", "pos"); req(b, "life", "Useful Life Months", "months", "pos"); b.i("oad", "Opening Accumulated Depreciation", "CAD", "pos")
    b.grp("Usage"); req(b, "use", "Manufacturing Usage", "%", "ratio"); fk(b, "cp", "Cost Pool ID", "cpool", False)
    b.grp("Disposal"); b.i("dm", "Disposal Month", "month").i("dp", "Disposal Proceeds", "CAD", "pos")
    finish(b, extra=[('AND({dmth}<>"",{dmth}<>"Straight line")', "UNSUPPORTED METHOD"), ('AND({lag}<>"",{terms}<>"")', "USE LAG OR TERMS"), (neg("cost"), "INVALID COST"), (neg("res"), "INVALID RESIDUAL"), (f'AND({{lag}}<>"",{neg("lag")})', "INVALID LAG"), ("{res}>{cost}", "RESIDUAL EXCEEDS COST"), (nonpos("life"), "INVALID LIFE"), (badratio("use"), "INVALID USAGE"),
                     ('AND({use}>0,{cp}="")', "MISSING COST POOL"), ('AND({org}="New",OR({m}="",{svc}<{m}))', "INVALID PURCHASE MONTH"), (f'AND({{org}}="Existing",{neg("oad")})', "MISSING OPENING DEPRECIATION"),
                     (f'AND({{dm}}<>"",{neg("dp")})', "MISSING DISPOSAL PROCEEDS")])

    b = plan("loan", "Loan Terms", "New and existing loans.", "One loan", "Loan ID", None)
    b.i("name", "Lender"); b.grp("Principal"); req(b, "org", "Loan Origin", "enum", ["New", "Existing"]); req(b, "amt", "Principal Amount", "CAD", "pos"); b.i("m", "Drawdown Month", "month", "Rng_month")
    b.grp("Repayment"); req(b, "rate", "Annual Interest Rate", "%", "ratio"); req(b, "term", "Loan Term Months", "months", "pos"); req(b, "meth", "Repayment Method", "enum", LOANM); b.i("gr", "Principal Grace Months", "months", "pos").i("fq", "Payment Interval Months", "months", "int:1:12"); b.grp("Interest"); b.i("it", "Interest Timing", "enum", ITIMING).i("oai", "Opening Accrued Interest", "CAD", "pos")
    b.grp("Fees"); req(b, "fee", "Financing Fees", "CAD", "pos"); b.i("ft", "Financing Fee Treatment", "enum", ["Expense Immediately", "Capitalize and Amortize"])
    finish(b, extra=[('AND({fq}<>"",OR(NOT(ISNUMBER({fq})),{fq}<1,{fq}>12,INT(N({fq}))<>N({fq})))', "INVALID PAYMENT INTERVAL"), ('AND(N({fq})>1,OR(MOD(N({term}),MAX(1,N({fq})))<>0,MOD(N({gr}),MAX(1,N({fq})))<>0,{meth}="Custom"))', "INTERVAL DOES NOT FIT LOAN"), (f'AND({{it}}<>"",{notin("it", ITIMING)})', "INVALID INTEREST TIMING"), (f'AND({{oai}}<>"",{neg("oai")})', "INVALID ACCRUED INTEREST"), ('AND({org}="New",N({oai})>0)', "OPENING INTEREST ON NEW LOAN"), (nonpos("amt"), "INVALID PRINCIPAL"), (badratio("rate"), "INVALID RATE"), (nonpos("term"), "INVALID TERM"), (notin("meth", LOANM), "INVALID METHOD"), ("N({gr})>={term}", "GRACE EXCEEDS TERM"), (f'AND({{gr}}<>"",{neg("gr")})', "INVALID GRACE"),
                     ('AND({org}="New",{m}="")', "MISSING DRAWDOWN MONTH"), (neg("fee"), "INVALID FEE"), ('AND({fee}>0,{ft}="")', "MISSING FEE TREATMENT"), ('AND({org}="Existing",{fee}>0)', "FEES ONLY ON NEW LOANS")])
    b = new("sched", "Loan Schedule", "Contractual principal repayments for loans using the Custom method.", "One scheduled repayment", "Schedule ID")
    b.i("id", "Schedule ID", "ID"); fk(b, "loan", "Loan ID", "loan"); b.grp("Repayment"); req(b, "m", "Scheduled Month", "month"); req(b, "amt", "Scheduled Principal", "CAD", "pos"); b.i("si", "Scheduled Interest", "CAD", "pos"); finish(b, extra=[(neg("amt"), "INVALID AMOUNT"), (f'AND({{si}}<>"",{neg("si")})', "INVALID INTEREST")])
    b = plan("own", "Owner Financing", "Owner contributions and distributions.", "One owner transaction", "Owner Financing ID", "Transaction Month")
    b.grp("Transaction"); req(b, "type", "Type", "enum", ["Contribution", "Distribution"]); req(b, "amt", "Amount", "CAD", "pos"); finish(b, extra=[(neg("amt"), "INVALID AMOUNT")])

    b = plan("tadj", "Income Tax Adjustments", "Additions to (positive) or deductions from (negative) pre-tax profit to reach taxable income.", "One tax adjustment", "Tax Adjustment ID")
    b.grp("Adjustment"); b.i("name", "Description"); req(b, "amt", "Adjustment", "CAD"); finish(b, extra=[(miss("amt"), "INVALID AMOUNT")])
    b = plan("icf", "Investment Cash Flows", "Optional. Incremental cash flows of one investment case; outflows are negative. Does not affect the statements.", "One incremental cash flow", "Cash Flow ID")
    b.grp("Cash Flow"); b.i("name", "Description"); req(b, "amt", "Incremental Cash Flow", "CAD"); finish(b, extra=[(miss("amt"), "INVALID AMOUNT")])

    b = plan("oic_d", "Opening Invoices", "Optional invoice detail for opening receivables and payables. When used, the matching Opening Balances amount must be 0.", "One opening invoice", "Opening Invoice ID", "Settlement Month")
    b.grp("Invoice"); req(b, "type", "Account", "enum", [a for a, _ in OINV_ACC]); b.i("name", "Counterparty"); req(b, "amt", "Amount", "CAD", "pos")
    finish(b, extra=[(notin("type", [a for a, _ in OINV_ACC]), "INVALID ACCOUNT"), (neg("amt"), "INVALID AMOUNT")])
    b = plan("wo", "Receivable Write-offs", "Customer receivables expected to be written off. The write-off is an operating expense and cancels the collection planned for Original Collection Month.", "One write-off", "Write-off ID")
    b.grp("Write-off"); b.i("name", "Description"); req(b, "amt", "Amount", "CAD", "pos"); req(b, "cm", "Original Collection Month", "month"); finish(b, extra=[(neg("amt"), "INVALID AMOUNT")])

    b = sheet("oinv", "Opening Inventory", "Material stock on hand at the start of the forecast. A scenario's own rows replace all Base rows.", "One material x scenario", "Material ID + Scenario ID")
    b.i("id", "Material ID", "ID", lst("mat")); name(b, "id", "Material Name", lookup("mat", "{id}"), "id", ("mat",)); b.grp("Opening Stock"); b.i("q", "Opening Qty", "usable base units", "pos").i("v", "Opening Value", "CAD", "pos").i("asof", "As-Of Month", "month").i("scen", "Scenario ID", "enum", "Rng_scen").i("notes", "Notes")
    b.grp("Validation"); scope(b, "oinv", 'IF(COUNTA({id},{q}:{notes})=0,"",' + chain([('OR({id}="",COUNTIF({mat.id},{id})=0)', "INVALID MATERIAL ID"), ('OR({scen}="",COUNTIFS({cat.cat},"Scenario",{cat.v},{scen})=0)', "INVALID SCENARIO"), ("COUNTIFS({id*},{id},{scen*},{scen})>1", "DUPLICATE MATERIAL"), (neg("q"), "INVALID QTY"), (neg("v"), "INVALID VALUE"), ("AND({q}=0,{v}>0)", "VALUE WITHOUT QTY")]) + ")").done()

    b = B(m, "ob", "Opening Balances", "DATA", "Opening balances. Enter 0 where there is none. Leave accounts derived from detail sheets blank.", "One opening account", "Account ID", len(OB))
    b.s("id", "Account ID", "ID").s("name", "Account Category", w=26).s("srcn", "Source", w=22)
    b.grp("Input").i("v", "Opening Amount", "CAD").i("lag", "Settlement Month Index", "index", "int:1:36").i("st", "Status", "enum", STATUS).i("notes", "Notes", w=40)
    T = b.done()
    srcn = {"OA-INV": "Opening Inventory", "OA-FA": "CAPEX Plan", "OA-AD": "CAPEX Plan", "OA-DEBT": "Loan Terms", "OA-ACCINT": "Loan Terms"}
    for i, (a, n, sg, der, st) in enumerate(OB):
        T.rows.append({"id": a, "name": n, "srcn": srcn.get(a, "Entered here"), "st": "Active"})
    b = new("obo", "Opening Balance Overrides", "Scenario-specific replacements for opening balances entered on Opening Balances.", "One opening account x scenario", "Override ID")
    b.i("id", "Override ID", "ID"); fk(b, "a", "Account ID", "ob"); req(b, "scen", "Scenario ID", "enum", "Rng_scen")
    b.grp("Balance"); req(b, "v", "Opening Amount", "CAD"); b.i("lag", "Settlement Month Index", "index", "int:1:36")
    finish(b, extra=[('OR({scen}="Base",COUNTIFS({cat.cat},"Scenario",{cat.v},{scen})=0)', "INVALID SCENARIO"), ('COUNTIFS({ob.id},{a},{ob.srcn},"Entered here")=0', "ACCOUNT IS DERIVED"), (miss("v"), "INVALID AMOUNT"),
                     ('AND({st}="Active",COUNTIFS({a*},{a},{scen*},{scen},{st*},"Active")>1)', "DUPLICATE OVERRIDE")])
