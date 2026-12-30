"""Numerical regression suite. Every case mutates input cells of the exported XLSX and recalculates it in LibreOffice."""
import datetime as dt, json, sys, traceback, time, multiprocessing as mp
from build import *
from harness import *
from live import Live, snapshot, listing

D = dt.date
M = lambda n: D(2026 + (n - 1) // 12, (n - 1) % 12 + 1, 1)
CASES = []
mpool = lambda j: f"SPOOL-20260{j}01" if j < 5 else f"SPOOL-M{j}"


def case(tid, group, desc, mode="DEMO"):
    def deco(fn):
        CASES.append((tid, group, desc, mode, fn))
        return fn
    return deco


class T:
    def __init__(self, b, run):
        self.b, self.run, self.out, self.r = b, run, [], None

    def go(self, errors=False):
        self.r = self.run(self.b)
        if not errors:
            e = self.r.errors()
            self.eq("No formula errors", len(e), 0, note=str(list(e.items())[:4]))
        return self.r

    def lst(self, n):
        return self.r.lists[n]

    def eq(self, name, a, e, tol=0.01, note=""):
        ok = abs(a - e) <= tol if isinstance(e, (int, float)) and isinstance(a, (int, float)) else a == e
        self.out.append(dict(check=name, expected=e, actual=a, ok=bool(ok), note="" if ok else note))

    def ready(self, yes=True):
        self.eq("Overall readiness", self.r("rdy", "v"), "READY" if yes else "NOT READY", note=str(self.r.fails()[:6]))
        if not yes:
            r = self.r
            self.eq("Full-horizon P&L blocked", r("pla", "all", r.m.T["pla"].pos["rev"]), "NOT READY")
            self.eq("Full-horizon balance sheet blocked", r("bsa", "all", r.m.T["bsa"].pos["cash"]), "NOT READY")
            bad = [j for j in range(36) if r("mr", "val", j) in ("FAIL", "BLOCKED", "NOT EVALUATED")]
            self.eq("Every failed month blocked", bool(bad) and all(r.fs("pl", "rev", j) == "NOT READY" and r.fs("bs", "cash", j) == "NOT READY" for j in bad), True)

    def chk(self, c, e="FAIL"):
        self.eq(c, self.r.at("chk", c, "val"), e)

    def base(self):
        r = self.r
        self.ready()
        for n, a, e in (("Revenue", r.fs("pl", "rev"), 374), ("COGS", r.fs("pl", "cogs"), 288), ("NI", r.fs("pl", "ni"), 56), ("Cash M1", r.fs("cf", "cash"), 876), ("Cash M3", r.fs("cf", "cash", 2), 923.6)):
            self.eq(n, a, e)

    def balanced(self, n=36):
        r = self.r
        self.eq("Max BS difference, every month", max(abs(r.fs("bs", "diff", j)) for j in range(n)), 0)
        self.eq("Max COGS reconciliation, every month", max(abs(x) for x in r.col("mcogs", "rd")[:n]), 0)


APRIL = {r["id"] for k in ("sales", "prod", "shift", "purch") for r in fixture.demo()[k] if r["m"] == M(4)}


def activate(b, pred):
    for k in ("sales", "prod", "shift", "purch"):
        for r in b.rows(k):
            if r.get("scen") == "Base" and pred(r["id"]):
                r["st"] = "Active"


def tea_month(b, n, q=10, tag=None):
    """Add an independent tea-only month: revenue 3q, COGS 0.4q + 10 payroll."""
    t, m = tag or f"X{n}", M(n)
    b.add("pool", id="SPOOL-" + t, name=t, d=m, gran="Day")
    b.add("sales", id="SP-" + t, scen="Base", m=m, pool="SPOOL-" + t, act="ACT-JANUARY-MARKET", chn="CH-RETAIL", sku="SKU-TEA-SINGLE", rq=q, aq=q)
    b.add("prod", id="PP-" + t, scen="Base", m=m, pool="SPOOL-" + t, prd="PRD-TEA", q=q)
    b.add("shift", id="SH-" + t, scen="Base", m=m, pool="SPOOL-" + t, prd="PRD-TEA", lab="LAB-BAKER", e=1, h=.5, rep=1)
    for x in ("TEA", "CUP"):
        b.add("purch", id=f"PU-{t}-{x}", scen="Base", m=m, mat="MAT-" + x, q=q)


@case("N01", "Original regression", "Unmodified DEMO workbook against spec section 11")
def _(t):
    r = t.go(); t.ready(); t.balanced()
    exp = {0: dict(rev=374, cogs=288, gp=86, ox=30, ebit=56, ebitda=56, ni=56, oc=1000, cfo=-124, ncc=-124, cash=876, ar=180, ta=1056, tl=0, eq=1000, re=56, te=1056, uf=10, sc=229.822222, dc=41.177778, sp=7),
           1: dict(rev=0, cogs=60, uf=60, gp=-60, ox=30, dep=10, ebit=-100, ebitda=-90, int=1.2, ni=-101.2, oc=876, cfo=88.8, cfi=-60, cff=120, ncc=148.8, cash=1024.8, ar=0, nfa=50, ta=1074.8, tl=120, eq=1000, re=-45.2, te=954.8, tle=1074.8),
           2: dict(cash=923.6)}
    for j, d in exp.items():
        for k, e in d.items():
            s = next(s for s in ("pl", "cf", "bs") if k in r.m.T[s].pos)
            t.eq(f"M{j+1} {k}", r.fs(s, k, j), e)
    t.eq("M1 collections", r("wc", "col"), 194); t.eq("M1 incurred", r("mcogs", "inc"), 281); t.eq("M1 payroll", r("mcogs", "pay"), 110)
    t.eq("M1 closing inventory", r("wc", "tinv"), 0)
    for ok, v in (("OK-001", (54, 6, 44, 10, 60, 60, 12, 30, 5.4, 167.4, 3.1)), ("OK-002", (36, 4, 32, 4, 20, 40, 8, 20, 3.6, 91.6, 91.6 / 36)), ("OK-003", (10, 0, 10, 0, 2, 10, 0, 0, 0, 12, 1.2))):
        for (s, c), e in zip([("qty", c) for c in ("sq", "dq", "sold", "disp")] + [("fupc", c) for c in ("dm", "dl", "voh", "foh", "pk", "al", "u")], v):
            t.eq(f"{ok} {c}", r.at(s, ok, c), e)
    t.eq("FOH rate", r.at("oh", "CPOOL-DAIFUKU", "rate"), .5); t.eq("FOH allocated", r.at("oh", "CPOOL-DAIFUKU", "al"), 50)
    t.eq("Component unit cost", r.at("cc", "RCP-GYUHI-v1", "um"), .15)
    t.eq("One batch = ten units", r.at("rlc", "RL-0006", "x"), 1.5)
    t.eq("DEMO Regression all pass", r.col("reg", "val").count("PASS"), 17)
    t.eq("Channel profitability = EBIT", sum(x for x in r.col("chp", "fa") if isinstance(x, float) or isinstance(x, int)), sum(r.col("pt", "ebit")) + sum(r.col("pt", "dep")))
    t.eq("Gross margin ratio", r("rat", "p0", r.find("rat", "r", "Gross Margin")), 86 / 374, .0001)
    t.eq("Zero-sales margin N/A", r.fs("pl", "gm", 1), "N/A")
    t.eq("Ratio numerator", r("ratc", "p0", r.find("ratc", "r", "Gross Margin: Numerator")), 86); t.eq("Ratio denominator", r("ratc", "p0", r.find("ratc", "r", "Gross Margin: Denominator")), 374)
    t.eq("Reference price", r.at("skp", "SKU-STRAWBERRY-SINGLE", "rpr"), 5); t.eq("FOH in sold cost", sum(x for x in r.col("scogs", "sfoh") if isinstance(x, (int, float))), 44 * 30 / 54 + 32 * 20 / 36)
    t.eq("Bridge sale packaging", r("mcogs", "bsp"), 7); t.eq("Net margin", r("cop", "nm"), 56 / 374, 1e-4)


@case("N02", "ID and rename", "Rename every master record")
def _(t):
    for k, rows in t.b.data.items():
        if k not in ("asm", "ob") and "name" in t.b.m.T[k].col:
            for r in t.b.rows(k):
                r["name"] = "Renamed " + r["id"]
    r = t.go(); t.base()
    t.eq("New name flows through", r.at("price", "PRC-SHIRATAMAKO-1", "mn"), "Renamed MAT-SHIRATAMAKO")
    t.eq("P&L channel label", r("pl", "li", 1), "Renamed CH-RETAIL")


@case("N03", "Sorting and sparse rows", "Reverse every input table and insert blank rows")
def _(t):
    for k in t.b.data:
        if k in ("asm", "ob", "cat") or not t.b.data[k]:
            continue
        R = t.b.rows(k)
        new = []
        for r in reversed(R):
            new += [{}] if len(new) + len(R) < t.b.m.T[k].cap and len(new) < 6 else []
            new.append(r)
        R[:] = new
    t.go(); t.base()


@case("N04", "Duplicate ID and invalid FK", "Duplicate sales ID, unknown material, unknown scenario, negative quantity")
def _(t):
    b = t.b
    b.set("sales", "SP-0002", id="SP-0001"); b.set("purch", "PU-0001", mat="MAT-NOPE"); b.set("shift", "SH-0008", scen="Nope"); b.set("oxp", "OX-0001", q=-1)
    r = t.go(); t.ready(False); t.chk("CHK-DATA"); t.chk("CHK-SCN")
    t.eq("Duplicate", r("sales", "val", 0), "DUPLICATE ID"); t.eq("Invalid FK", r.at("purch", "PU-0001", "val"), "INVALID MATERIAL ID")
    t.eq("Negative", r.at("oxp", "OX-0001", "val"), "INVALID AMOUNT"); t.eq("Operations blocked", r("mcogs", "vrev"), "NOT READY")


@case("N05", "Recipe versions and effective dates", "Tea recipe v2, new tea price and new selling price from February")
def _(t):
    b = t.b; e = D(2026, 1, 31)
    b.set("rv", "RCP-TEA-v1", to=e); b.add("rv", id="RCP-TEA-v2", rm="RCP-TEA", ver="v2", q=1, scen="Base", f=M(2))
    b.add("rl", id="RL-V2", rv="RCP-TEA-v2", type="Material", inp="MAT-TEA", q=2, u="cup")
    b.set("price", "PRC-TEA-1", to=e); b.add("price", id="PRC-TEA2", mat="MAT-TEA", sup="SUP-RICEMILL", q=1, p=.5, scen="Base", f=M(2))
    b.set("cprice", "CP-TEA-RETAIL", to=e); b.add("cprice", id="CP-TEA2", sku="SKU-TEA-SINGLE", chn="CH-RETAIL", p=4, scen="Base", f=M(2))
    b.set("wage", "WAGE-BAKER-1", to=e); b.add("wage", id="WAGE-2", lab="LAB-BAKER", w=30, scen="Base", f=M(2))
    tea_month(b, 2); b.set("purch", "PU-X2-TEA", q=20)
    r = t.go(); t.ready()
    t.eq("M1 version", r.at("pc", "PP-0003", "rv"), "RCP-TEA-v1"); t.eq("M2 version", r.at("pc", "PP-X2", "rv"), "RCP-TEA-v2")
    t.eq("M1 revenue", r.fs("pl", "rev"), 374); t.eq("M1 COGS", r.fs("pl", "cogs"), 288)
    t.eq("M2 revenue", r.fs("pl", "rev", 1), 40); t.eq("M2 DM", r.at("fupc", "OK-X2", "dm"), 10); t.eq("M2 DL", r.at("fupc", "OK-X2", "dl"), 15)


@case("N06", "Unit conversion", "Buy in kg, stock in g, consume in g; buy tea by the dozen")
def _(t):
    b = t.b
    b.set("mat", "MAT-FILLING", pu="kg", bu="g", pack=None); b.set("price", "PRC-FILLING-1", p=25); b.set("purch", "PU-0003", q=.6)
    b.set("rl", "RL-0004", q=10, u="g"); b.set("rl", "RL-0007", q=.01, u="kg")
    b.set("mat", "MAT-TEA", pu="dozen", bu="piece", pack=None); b.set("price", "PRC-TEA-1", p=2.4); b.set("purch", "PU-0008", q=1); b.set("rl", "RL-0012", u="piece")
    r = t.go(); t.ready()
    t.eq("Cost per g", r.at("muc", "MAT-FILLING", "cu"), .025, 1e-6); t.eq("kg to g line", r.at("rlc", "RL-0007", "nq"), 10)
    t.eq("Receipt g", r.at("pu", "PU-0003", "rq"), 600); t.eq("Dozen receipt", r.at("pu", "PU-0008", "rq"), 12)
    t.eq("COGS unchanged", r.fs("pl", "cogs"), 288); t.eq("Inventory left", r.fs("bs", "rinv"), .4)


@case("N07", "Four-flavour assortment", "Activate the four-flavour box mutation")
def _(t):
    b = t.b
    activate(b, lambda i: i in ("OK-008", "OK-009", "PP-0004", "PP-0005", "SH-0004", "SH-0005", "PU-0012", "PU-0013", "PU-0014", "PU-0015"))
    for s in ("SC-0003", "SC-0004", "SC-0008", "SC-0009"):
        b.set("sc", s, q=1, st="Active")
    b.set("purch", "PU-0009", q=120)
    r = t.go(); t.ready(); t.balanced()
    t.eq("Components", r.at("ssku", "SKU-ASSORTED-BOX4", "nc"), 4)
    t.eq("Expanded products", len({r("exp", "prd", i) for i in range(8, 12)}), 4)
    for ok, e in (("OK-001", 34), ("OK-002", 22), ("OK-008", 10), ("OK-009", 10)):
        t.eq(ok + " sold", r.at("qty", ok, "sold"), e)
    t.eq("Above capacity FOH rate", r.at("oh", "CPOOL-DAIFUKU", "rate"), 60 / 130, 1e-4)
    t.eq("Box cost", r.at("sm", "SP-0003", "sc"), 10 * sum(r.at("fupc", o, "u") for o in ("OK-001", "OK-002", "OK-008", "OK-009")))
    t.eq("Custard DM", r.at("fupc", "OK-008", "dm"), 9.75)
    t.eq("COGS", r.fs("pl", "cogs"), 288 + 30 + 6 + 15 * 1.25 + 2.6)


def fill(b, k, mk):
    R = b.rows(k)
    R.extend(dict(mk(i), st="Active") for i in range(len(R), b.m.T[k].cap))


@case("N08", "Capacity boundaries", "Fill sales 800, production 400, shifts 400, purchases 400, keys 800, OPEX 200, materials 40, recipe lines 100, packaging 50")
def _(t):
    b = t.b
    n = {k: b.m.T[k].cap - len(b.data[k]) for k in b.data}
    base = dict(scen="Base", m=M(1))
    E = dict(scen="Base", f=M(1))
    fill(b, "mat", lambda i: dict(id=f"MAT-{i}", name="x", type="Ingredient", pu="g", bu="g", y=1, sup="SUP-RICEMILL", tax="TAX-EXEMPT", ds="DEMO"))
    for i in range(15, 40):
        b.add("price", id=f"PRC-{i}", mat=f"MAT-{i}", sup="SUP-RICEMILL", q=1, p=1, **E)
    # 30 products x 36 months of keys
    for i in range(6, 30):
        b.add("prd", id=f"PRD-{i}", name="x", rm="RCP-TEA", u="cup", meth="Batch", pol="Same-day dispose", cp="CPOOL-NONE", pkg="None confirmed", ds="DEMO")
    for j in range(5, 37):
        b.add("pool", id=mpool(j), name="x", d=M(j), gran="Day")
    # 200 four-product sales lines create 797 further keys with zero quantity
    for s in range(6):
        b.add("sku", id=f"SKU-K{s}", name="k", u="box", tax="TAX-EXEMPT", pkg="None confirmed", ds="DEMO")
        b.add("cprice", id=f"CP-K{s}", sku=f"SKU-K{s}", chn="CH-RETAIL", p=1, **E)
        for c in range(4):
            b.add("sc", id=f"SC-K{s}{c}", sku=f"SKU-K{s}", prd=f"PRD-{6 + 4 * s + c}", q=1)
    b.add("sku", id="SKU-K6", name="k", u="box", tax="TAX-EXEMPT", pkg="None confirmed", ds="DEMO"); b.add("cprice", id="CP-K6", sku="SKU-K6", chn="CH-RETAIL", p=1, **E)
    b.add("sc", id="SC-K60", sku="SKU-K6", prd="PRD-6", q=1)
    combos = [(j, s) for j in range(1, 37) for s in range(6)][:199]
    extra = [dict(id=f"SP-K{i}", scen="Base", m=M(j), pool=mpool(j), act="ACT-JANUARY-MARKET", chn="CH-RETAIL", sku=f"SKU-K{s}", rq=0, aq=0, st="Active") for i, (j, s) in enumerate(combos)]
    extra.append(dict(extra[0], id="SP-K199", m=M(36), pool="SPOOL-M36", sku="SKU-K6"))
    b.rows("sales").extend(extra)
    n["sales"] -= 200
    fill(b, "sales", lambda i: dict(base, id=f"SP-F{i}", pool="SPOOL-20260101", act="ACT-JANUARY-MARKET", chn="CH-RETAIL", sku="SKU-TEA-SINGLE", rq=1, aq=1))
    fill(b, "prod", lambda i: dict(base, id=f"PP-F{i}", pool="SPOOL-20260101", prd="PRD-TEA", q=2))
    fill(b, "shift", lambda i: dict(base, id=f"SH-F{i}", prd="PRD-TEA", lab="LAB-BAKER", e=1, h=.05, rep=1))
    fill(b, "purch", lambda i: dict(base, id=f"PU-F{i}", mat="MAT-TEA", q=3))
    fill(b, "oxp", lambda i: dict(base, id=f"OX-F{i}", oc="COST-ADMIN", type="Additional", fo=1))
    fill(b, "rl", lambda i: dict(id=f"RL-F{i}", rv="RCP-TEA-v1", type="Material", inp="MAT-39", q=1, u="g"))
    fill(b, "pk", lambda i: dict(id=f"PK-F{i}", type="Physical Product", tgt="PRD-TEA", mat="MAT-CUP", drv="Physical units sold", q=1))
    g = 10 + 2 * n["prod"]
    b.set("purch", "PU-0011", q=(10 + n["sales"]) * (1 + n["pk"]))
    b.set("purch", "PU-F399", mat="MAT-39", q=g * n["rl"])
    r = t.go(); t.ready(); t.balanced()
    t.eq("Sales row 800", r("sm", "id", 799), "SP-F799"); t.eq("Expansion of row 800", r("scogs", "id", 3196), "SP-F799")
    t.eq("Production row 400", r("la", "id", 399), "PP-F399"); t.eq("Key row 800", r("pcogs", "id", 799), "Base|2028-12|SPOOL-M36|PRD-6")
    t.eq("Material 40 month 36", r("inv", "id", 1439), "MAT-39"); t.eq("Recipe line 100", r("mrq", "mq", 3564), g); t.eq("Packaging line 50", r("prq", "id", 1764), "PK-F49")
    t.eq("Revenue", r.fs("pl", "rev"), 374 + 3 * n["sales"]); t.eq("Payroll", r("mcogs", "pay"), 110 + n["shift"])
    t.eq("Tea receipts", r.at("inv", "MAT-TEA", "rq"), 10 + 3 * (n["purch"] - 1)); t.eq("OPEX", r.fs("pl", "ox"), 30 + n["oxp"])
    t.eq("COGS", r.fs("pl", "cogs"), 288 + n["shift"] + .2 * 2 * n["prod"] + g * n["rl"] + .2 * ((10 + n["sales"]) * (1 + n["pk"]) - 10))


@case("N09", "Capacity boundaries", "Entries directly below a table and on the last worksheet row; fifth product in one SKU")
def _(t):
    b = t.b
    b.raw.append(("sales", "B809", "SP-801")); b.raw.append(("purch", "B1048576", "PU-FAR"))
    for s in ("SC-0008", "SC-0009"):
        b.set("sc", s, st="Active")
    b.add("sc", id="SC-X", sku="SKU-ASSORTED-BOX4", prd="PRD-TEA", q=1)
    r = t.go(); t.ready(False); t.chk("CHK-COV")
    t.eq("Overflow", r("cov", "val", r.find("cov", "src", "Sales Plan")), "CAPACITY EXCEEDED"); t.eq("Overflow on row 1048576", r("cov", "val", r.find("cov", "src", "Purchase Plan")), "CAPACITY EXCEEDED"); t.eq("Fifth product", r.at("sc", "SC-X", "val"), "TOO MANY COMPONENTS")


@case("N10", "Shared session payroll", "One 5-hour shift shared by strawberry and matcha")
def _(t):
    b = t.b
    b.set("prod", "PP-0002", ses="SES-0001"); b.set("shift", "SH-0001", prd=None, h=5); b.set("shift", "SH-0002", st="Inactive")
    r = t.go(); t.base()
    t.eq("Strawberry share", r.at("la", "PP-0001", "sa"), 60); t.eq("Matcha share", r.at("la", "PP-0002", "sa"), 40); t.eq("Total payroll", r("mcogs", "pay"), 110)


def second_pool(b):
    b.add("pool", id="SPOOL-D2", name="Day 2", d=D(2026, 1, 2), gran="Day")
    b.add("prod", id="PP-D2", scen="Base", m=M(1), pool="SPOOL-D2", prd="PRD-STRAWBERRY", q=10, ab=0)
    b.set("purch", "PU-0001", q=7); b.set("purch", "PU-0002", q=7); b.set("purch", "PU-0003", q=70); b.set("purch", "PU-0004", q=70); b.set("purch", "PU-0009", q=99)


@case("N11", "Pool disposal", "Second supply pool in the same month disposes its own surplus")
def _(t):
    second_pool(t.b)
    r = t.go(); t.ready()
    t.eq("Pool 1 disposal", r.at("qty", "OK-001", "disp"), 10); t.eq("Pool 2 disposal", r.at("qty", "OK-D2", "disp"), 9)
    t.eq("Pool 2 disposal cost", r.at("pcogs", "OK-D2", "dc"), 10 + 2 + 5 + .9)


@case("N12", "Pool shortage", "Sales in an empty pool cannot use another pool's surplus")
def _(t):
    second_pool(t.b); t.b.set("prod", "PP-D2", st="Inactive"); t.b.set("sales", "SP-0001", pool="SPOOL-D2", aq=5)
    r = t.go(); t.ready(False); t.chk("CHK-QTY")
    t.eq("Shortage in pool 2", r.at("qty", "OK-D2", "sh"), 5); t.eq("Surplus in pool 1", r.at("qty", "OK-001", "disp"), 30)


@case("N13", "Multi-month weighted average", "Activate April and carry inventory at mixed prices")
def _(t):
    b = t.b
    activate(b, lambda i: i in APRIL)
    b.set("purch", "PU-0003", q=80)  # 20 left at .25
    b.set("purch", "PU-0029", po=.75)  # 20 at .75 -> .50
    b.add("disp", id="DSP-1", scen="Base", m=M(4), mat="MAT-FILLING", q=4)
    r = t.go(); t.ready(); t.balanced()
    g = lambda c, i=4: r.at("inv", "MAT-FILLING", c, i=i)
    t.eq("M1 rate", g("rate", 1), .25, 1e-6); t.eq("M1 COGS", r.fs("pl", "cogs"), 288); t.eq("M3 inventory", r.fs("bs", "rinv", 2), 5)
    t.eq("M4 opening", g("oq"), 20); t.eq("M4 weighted rate", g("rate"), .5, 1e-6); t.eq("M4 closing value", g("cv"), 8)
    t.eq("M4 strawberry DM", r.at("fupc", "OK-M4-01", "dm"), 25); t.eq("M4 disposal", r.fs("pl", "mdsp", 3), 2)
    t.eq("M4 revenue", r.fs("pl", "rev", 3), 74); t.eq("M4 COGS", r.fs("pl", "cogs", 3), 25 + 6 + 35 + 2.8 + 2)


def upside(b, s):
    b.asm("ASM-SCENARIO", s)
    b.set("cprice", "CP-STRAWBERRY-RETAIL-UPSIDE", p=6); b.set("cprice", "CP-MATCHA-RETAIL-UPSIDE", st="Inactive")
    b.add("ovr", a="ASM-BURDEN", scen="Upside", v=.1)
    b.add("wage", id="WAGE-U", lab="LAB-BAKER", w=10, scen="Upside", f=M(1))


@case("N14", "Scenario inheritance", "Upside: own OPEX and sales, inherited production, record-level overrides")
def _(t):
    upside(t.b, "Upside")
    r = t.go(); t.ready()
    res = lambda f: r("scn", "res", r.find("scn", "fam", f))
    t.eq("Production inherits", res("Production Plan"), "INHERITS BASE"); t.eq("OPEX own", res("OPEX Plan"), "OWN PLAN")
    t.eq("Overridden price", r.at("rev", "SP-0006", "np"), 6); t.eq("Inherited price", r.at("rev", "SP-0007", "np"), 4)
    t.eq("Revenue", r.fs("pl", "rev"), 394); t.eq("Payroll", r("mcogs", "pay"), 60.5); t.eq("OPEX", r.fs("pl", "ox"), 20)


@case("N15", "Scenario inheritance", "Upside overrides leave Base unchanged")
def _(t):
    upside(t.b, "Base"); t.go(); t.base()


@case("N16", "Scenario inheritance", "Downside with its own asset and loan")
def _(t):
    t.b.asm("ASM-SCENARIO", "Downside")
    r = t.go(); t.ready(); t.balanced()
    t.eq("OPEX", r.fs("pl", "ox"), 50); t.eq("Depreciation", r.fs("pl", "dep", 1), 5); t.eq("Debt", r.fs("bs", "tl", 1), 150)


@case("N17", "Months 12, 13, 36 and annual reconciliation", "Activity in months 12, 13 and 36")
def _(t):
    for n, q in ((12, 10), (13, 20), (36, 30)):
        tea_month(t.b, n, q)
    r = t.go(); t.ready(); t.balanced()
    A = lambda s, k, c: r(s, c, r.m.T[s].pos[k])
    for n, q in ((12, 10), (13, 20), (36, 30)):
        t.eq(f"M{n} revenue", r.fs("pl", "rev", n - 1), 3 * q); t.eq(f"M{n} COGS", r.fs("pl", "cogs", n - 1), .4 * q + 10)
    t.eq("Y1 revenue", A("pla", "rev", "y1"), 404); t.eq("Y2 revenue", A("pla", "rev", "y2"), 60); t.eq("Y3 revenue", A("pla", "rev", "y3"), 90)
    for s, k in (("pl", "ni"), ("pl", "cogs"), ("cf", "cfo"), ("cf", "cff")):
        v = [r.fs(s, k, j) for j in range(36)]
        for y in range(3):
            t.eq(f"Y{y+1} {k}", A(s + "a", k, f"y{y+1}"), sum(v[y * 12:y * 12 + 12]))
        t.eq(f"Total {k}", A(s + "a", k, "all"), sum(v))
    t.eq("Y1 closing cash", A("cfa", "cash", "y1"), r.fs("cf", "cash", 11)); t.eq("Y2 opening cash", A("cfa", "oc", "y2"), r.fs("cf", "cash", 11))
    t.eq("Total assets", A("bsa", "ta", "all"), r.fs("bs", "ta", 35)); t.eq("Annual margin", A("pla", "gm", "all"), A("pla", "gp", "all") / 554, 1e-4)
    t.eq("Summary cash", r("ssum", "v", 8), r.fs("cf", "cash", 35))


@case("N18", "Start and duration", "Start one month earlier (pre-opening), 13 months, June year end")
def _(t):
    b = t.b
    b.asm("ASM-FORECAST-START", D(2025, 12, 1)); b.asm("ASM-HORIZON", 13); b.asm("ASM-FYE", 6)
    r = t.go(); t.ready(); t.balanced(13)
    A = lambda s, k, c: r(s, c, r.m.T[s].pos[k])
    t.eq("Pre-opening revenue", r.fs("pl", "rev"), 0); t.eq("Pre-opening cash", r.fs("cf", "cash"), 1000)
    t.eq("M2 revenue", r.fs("pl", "rev", 1), 374); t.eq("M4 cash", r.fs("cf", "cash", 3), 923.6)
    t.eq("M14 blank", r.fs("pl", "rev", 13) or "", ""); t.eq("Y1 months", r("pla", "y1", 1), 7); t.eq("Y2 label", r("pla", "y2", 0), "FY2027")
    t.eq("Total cash = M13", A("cfa", "cash", "all"), r.fs("cf", "cash", 12)); t.eq("Total NI", A("pla", "ni", "all"), sum(r.fs("pl", "ni", j) for j in range(13)))


@case("N19", "Start and duration", "Two-month horizon totals from spec 11.5")
def _(t):
    b = t.b
    b.asm("ASM-HORIZON", 2); b.set("oxp", "OX-0003", st="Inactive")
    r = t.go(); t.ready()
    A = lambda s, k: r(s, "all", r.m.T[s].pos[k])
    t.eq("Revenue", A("pla", "rev"), 374); t.eq("COGS", A("pla", "cogs"), 348); t.eq("NI", A("pla", "ni"), -45.2); t.eq("Cash", A("cfa", "cash"), 1024.8)


@case("N20", "Start and duration", "Plan rows outside a shortened horizon are rejected")
def _(t):
    t.b.asm("ASM-HORIZON", 2)
    r = t.go(); t.ready(False); t.eq("Outside horizon", r.at("oxc", "OX-0003", "val"), "OUTSIDE HORIZON")


def deact(b, off):
    for k, i in (("mat", "MAT-FILLING"), ("rm", "RCP-STRAWBERRY"), ("prd", "PRD-MATCHA"), ("lab", "LAB-BAKER"), ("sku", "SKU-TEA-SINGLE")):
        b.set(k, i, st="Inactive", off=off)


@case("N21", "Historical references", "Deactivate material, recipe, product, role and SKU after their use")
def _(t):
    deact(t.b, M(2))
    r = t.go(); t.base()
    t.eq("Standard readiness", r("rdy", "v", 2), "READY"); t.eq("Not offered", r.at("mat", "MAT-FILLING", "avail"), "No")
    for s, i in (("pu", "PU-0003"), ("pc", "PP-0002"), ("pay", "SH-0001"), ("rev", "SP-0004")):
        t.eq(s + " historical", r.at(s, i, "ref"), "HISTORICAL")


@case("N22", "Historical references", "Use on or after deactivation is rejected")
def _(t):
    deact(t.b, M(1))
    r = t.go(); t.ready(False)
    for s, i, e in (("pu", "PU-0003", "MATERIAL DEACTIVATED"), ("pc", "PP-0001", "RECIPE DEACTIVATED"), ("pc", "PP-0002", "PRODUCT DEACTIVATED"), ("pay", "SH-0001", "ROLE DEACTIVATED"), ("rev", "SP-0004", "SKU DEACTIVATED")):
        t.eq(e, r.at(s, i, "val"), e)
    t.eq("Consumption rejected", r.at("mrq", "RL-0004", "bad"), 1)


@case("N23", "Coverage", "Same number of keys, wrong grain on one derived key")
def _(t):
    t.b.force[("qty", t.b.m.T["qty"].col["g"].L + "11")] = "1|SPOOL-20260101|PRD-CUSTARD"
    r = t.go(); t.ready(False); t.chk("CHK-COV")
    t.eq("Sales coverage", r("cov", "mm", r.find("cov", "src", "Sales Quantity Expansion")), 2)


@case("N24", "Coverage", "Tampered calculation row with the right ID but wrong month")
def _(t):
    t.b.force[("rev", t.b.m.T["rev"].col["m"].L + "9")] = M(2)
    r = t.go(errors=True); t.ready(False)
    t.eq("Mismatch", r("cov", "mm", r.find("cov", "src", "Sales Plan")), 1)


@case("N25", "Spec 12.3", "Add $20 strawberry payroll")
def _(t):
    t.b.set("shift", "SH-0001", h=4)
    r = t.go(); t.ready()
    for n, a, e in (("Incurred", r("mcogs", "inc"), 301), ("COGS", r.fs("pl", "cogs"), 308), ("NI", r.fs("pl", "ni"), 36), ("Cash", r.fs("cf", "cash"), 856), ("Equity", r.fs("bs", "te"), 1036)):
        t.eq(n, a, e)
    t.eq("Fixture assertion fails without affecting readiness", r("reg", "val", 1), "FAIL")


@case("N26", "Spec 12.3", "Fixed overhead 72")
def _(t):
    t.b.set("oc", "COST-KITCHEN-RENT", amt=72)
    r = t.go(); t.ready()
    t.eq("Allocated", r.at("oh", "CPOOL-DAIFUKU", "al"), 60); t.eq("Unallocated", r.fs("pl", "uf"), 12); t.eq("COGS", r.fs("pl", "cogs"), 300)


@case("N27", "Spec 12.3", "Yield 70% causes shortage")
def _(t):
    t.b.set("prod", "PP-0001", yo=.7)
    r = t.go(); t.ready(False)
    t.eq("Sellable", r.at("qty", "OK-001", "sq"), 42); t.eq("Shortage", r.at("qty", "OK-001", "sh"), 2); t.eq("Validated revenue", r("mcogs", "vrev"), "NOT READY")


@case("N28", "Spec 12.3", "Yield 70% with reduced approved sales")
def _(t):
    t.b.set("prod", "PP-0001", yo=.7); t.b.set("sales", "SP-0001", aq=18)
    r = t.go(); t.ready(); t.eq("Revenue", r.fs("pl", "rev"), 364); t.eq("Unfulfilled", r.at("rev", "SP-0001", "urev"), 10)


@case("N29", "Spec 12.3", "Collect wholesale in month 1")
def _(t):
    t.b.set("sales", "SP-0003", to="PT-CASH")
    r = t.go(); t.ready()
    t.eq("AR", r.fs("bs", "ar"), 0); t.eq("NI", r.fs("pl", "ni"), 56); t.eq("Cash M1", r.fs("cf", "cash"), 1056); t.eq("Cash M2", r.fs("cf", "cash", 1), 1024.8)


@case("N30", "Component recipes", "Double component batch output; change ingredient; scale a recipe")
def _(t):
    b = t.b
    b.set("rv", "RCP-GYUHI-v1", q=20); b.set("rl", "RL-0003", q=10)
    b.set("rl", "RL-0009", inp="MAT-STRAWBERRY"); b.set("rv", "RCP-MATCHA-v1", q=2)
    for i in ("RL-0009", "RL-0010", "RL-0011"):
        b.set("rl", i, q=2)
    b.set("mat", "MAT-TEA", y=.5)
    r = t.go()
    t.eq("Unit cost", r.at("cc", "RCP-GYUHI-v1", "um"), .075, 1e-6); t.eq("Ten units", r.at("rlc", "RL-0003", "x"), .75, 1e-6)
    t.eq("One batch", r.at("rlc", "RL-0006", "x"), 1.5); t.eq("Scaled recipe", r.at("ruc", "RCP-MATCHA-v1", "um"), .8, 1e-6)
    t.eq("Yield applied once", r.at("ruc", "RCP-TEA-v1", "um"), .4, 1e-6)
    t.ready(False); t.chk("CHK-INV")


@case("N31", "Invalid inputs", "Missing price, incompatible unit, circular component, missing composition, overlap")
def _(t):
    b = t.b
    b.set("price", "PRC-STRAWBERRY-1", p=None); b.set("rl", "RL-0009", u="kg"); b.set("rl", "RL-0002", type="Component", inp="RCP-GYUHI")
    b.set("sc", "SC-0005", st="Inactive"); b.set("pk", "PK-0002", st="Inactive")
    b.add("cprice", id="CP-DUP", sku="SKU-STRAWBERRY-SINGLE", chn="CH-RETAIL", p=9, scen="Base", f=M(1))
    r = t.go(); t.ready(False)
    for s, i, e in (("price", "PRC-STRAWBERRY-1", "MISSING PURCHASE PRICE"), ("rlc", "RL-0009", "INVALID LINE OR UNIT"), ("cc", "RCP-GYUHI-v1", "INVALID INPUT LINE"), ("rev", "SP-0004", "NO COMPOSITION"),
                    ("pc", "PP-0002", "PACKAGING SETUP MISMATCH"), ("cpc", "CP-DUP", "OVERLAPPING RECORDS")):
        t.eq(e, r.at(s, i, "val"), e)
    t.eq("Forecast line fails", r.at("mrq", "RL-0009", "bad"), 1)


@case("N32", "Invalid inputs", "Zero yield and confirmed zero price")
def _(t):
    t.b.set("mat", "MAT-FILLING", y=0); t.b.set("price", "PRC-CUSTARD-1", p=0); t.b.set("act", "ACT-JANUARY-MARKET", f=M(2))
    r = t.go(); t.ready(False)
    t.eq("Zero yield", r.at("mat", "MAT-FILLING", "val"), "INVALID YIELD"); t.eq("Confirmed zero", r.at("muc", "MAT-CUSTARD", "ps"), "CONFIRMED ZERO")
    t.eq("Activity dates", r.at("rev", "SP-0001", "val"), "OUTSIDE ACTIVITY DATES")


@case("N33", "Operations mutations", "Price, session overhead, capacity, abnormal loss, made to order, new SKU")
def _(t):
    b = t.b
    b.set("price", "PRC-STRAWBERRY-1", p=.7)
    b.add("oc", id="COST-SES", name="s", cls="VOH", beh="Variable", drv="Sessions", amt=5, cp="CPOOL-DAIFUKU", rec="Recurring", scen="Base", f=M(1))
    b.set("cpool", "CPOOL-DAIFUKU", nc=200, ns=4); b.set("prod", "PP-0002", ab=4)
    b.set("prd", "PRD-TEA", meth="Made to order", pol="Made to order"); b.set("prod", "PP-0003", q=None)
    b.add("sku", id="SKU-NEW", name="n", u="box", tax="TAX-EXEMPT", pkg="None confirmed", ds="DEMO"); b.add("sc", id="SC-N", sku="SKU-NEW", prd="PRD-STRAWBERRY", q=2)
    b.add("cprice", id="CP-N", sku="SKU-NEW", chn="CH-RETAIL", p=11.3, basis="Tax Inclusive", tax="TAX-HST13", scen="Base", f=M(1))
    b.add("sales", id="SP-N", scen="Base", m=M(1), pool="SPOOL-20260101", act="ACT-JANUARY-MARKET", chn="CH-RETAIL", sku="SKU-NEW", rq=3, aq=2, ord=2, to="PT-CARD")
    r = t.go(); t.ready(); t.balanced()
    t.eq("Standard DM", r.at("ruc", "RCP-STRAWBERRY-v1", "um"), 1.1, 1e-6); t.eq("Forecast DM", r.at("fupc", "OK-001", "dm"), 66)
    t.eq("VOH", r.at("oh", "CPOOL-DAIFUKU", "voh"), 30); t.eq("FOH rate", r.at("oh", "CPOOL-DAIFUKU", "rate"), .3, 1e-6)
    t.eq("Abnormal", r.fs("pl", "ab"), .1 * (20 + 40 + 12 + 12)); t.eq("Made to order", r.at("pc", "PP-0003", "gq"), 10)
    t.eq("New SKU revenue", r.at("skp", "SKU-NEW", "rev"), 20); t.eq("Output tax", r.at("rev", "SP-N", "ot"), 2.6); t.eq("Fees", r.fs("pl", "fee"), .565 + .2)
    t.eq("COGS", r.fs("pl", "cogs"), 288 + 6 + 10 - .4)


@case("N34", "Finance mutations", "Tax, AP lag, processor lag, CAPEX, loans, owner funding, opening balances")
def _(t):
    b = t.b
    b.asm("ASM-TAX-INCOME", .2); b.asm("ASM-TAX-REMIT", 1); b.asm("ASM-TAX-INCOME-PAY-LAG", 2); b.asm("ASM-MIN-CASH", 2000)
    b.add("terms", id="PT-S1", name="s", type="Supplier Credit", lag=1, fp=0, ff=0); b.set("sup", "SUP-RICEMILL", terms="PT-S1")
    b.set("terms", "PT-CARD", lag=1); b.set("sales", "SP-0001", to="PT-CARD", ord=10, txo="TAX-HST13")
    b.add("tax", id="TAX-P", name="p", rate=.1, rec=.5, ds="DEMO"); b.set("mat", "MAT-STRAWBERRY", tax="TAX-P")
    b.set("asset", "AST-0001", lag=1, svc=M(3), use=.5, cp="CPOOL-DAIFUKU", dm=M(6), dp=40)
    b.add("asset", id="AST-E", scen="Base", name="e", org="Existing", svc=D(2025, 1, 1), cost=100, res=0, life=8, oad=20, use=0)
    b.set("loan", "LN-0001", meth="Equal payment", fee=13, ft="Capitalize and Amortize")
    b.add("loan", id="LN-E", scen="Base", name="e", org="Existing", amt=50, rate=.12, term=6, meth="Custom", fee=0); b.add("sched", id="LS-1", loan="LN-E", m=M(3), amt=50)
    b.add("loan", id="LN-I", scen="Base", name="i", org="New", m=M(2), amt=100, rate=.12, term=24, meth="Interest only", fee=5, ft="Expense Immediately")
    b.add("own", id="OF-1", scen="Base", m=M(1), type="Contribution", amt=200); b.add("own", id="OF-2", scen="Base", m=M(2), type="Distribution", amt=50)
    for a, v in (("OA-AR", 40), ("OA-AP", 30), ("OA-ITAX", 10)):
        b.set("ob", a, v=v, lag=2)
    b.set("ob", "OA-RE", v=30)
    r = t.go(); t.ready(); t.balanced()
    t.eq("Processor receivable", r.fs("bs", "par"), 113); t.eq("AP", r.fs("bs", "ap"), 30 + 98 + 3.6); t.eq("Sales tax payable", r.fs("bs", "st"), 13 - 1.8)
    t.eq("COGS incl. non-recoverable tax", r.fs("pl", "cogs"), 289.8)
    ebt = 289.8 * -1 + 374 - 30 - 3.825 - 10 - .5
    t.eq("EBT", r.fs("pl", "ebt"), ebt); t.eq("Income tax", r.fs("pl", "it"), .2 * ebt); t.eq("Tax payable", r.fs("bs", "itp"), 10 + .2 * ebt)
    t.eq("CAPEX payable", r.fs("bs", "cpay", 1), 60); t.eq("No depreciation before service", r.fs("pl", "dep", 1), 10)
    t.eq("Gain", r.fs("pl", "gl", 5), 10); t.eq("Long-term debt", r.fs("bs", "ltd", 1), 100); t.eq("Fee expense", r.fs("pl", "fe", 1), 6)
    pmt = 120 * .01 / (1 - 1.01 ** -12)
    t.eq("Level principal", r.at("debt", "LN-0001", "p", i=3), pmt - 1.2); t.eq("Equity", r.fs("bs", "eq"), 1200)
    t.eq("Funding gap", r("fund", "gap"), 2000 - r.fs("cf", "cash")); t.chk("CHK-CASH")


@case("N35", "Zero activity", "Zero production with payroll; negative cash")
def _(t):
    b = t.b
    for r in b.rows("sales"):
        r["st"] = "Inactive"
    for i in ("PP-0001", "PP-0002", "PP-0003"):
        b.set("prod", i, q=0)
    b.add("own", id="OF-1", scen="Base", m=M(1), type="Distribution", amt=1000)
    r = t.go(); t.ready(); t.balanced()
    t.eq("Unallocated payroll", r.fs("pl", "up"), 110); t.eq("COGS", r.fs("pl", "cogs"), 170); t.eq("Cash", r.fs("cf", "cash"), -298)


@case("N36", "Derived operational keys", "Keys come from own sales and inherited production, including demand without supply")
def _(t):
    b = t.b
    b.asm("ASM-SCENARIO", "Upside")
    b.add("pool", id="SPOOL-U", name="u", d=M(2), gran="Day", scen="Upside")
    b.add("sales", id="SP-UX", scen="Upside", m=M(2), pool="SPOOL-U", act="ACT-JANUARY-MARKET", chn="CH-RETAIL", sku="SKU-STRAWBERRY-TEA-SET", rq=2, aq=0)
    b.add("sales", id="SP-UY", scen="Upside", m=M(2), pool="SPOOL-U", act="ACT-JANUARY-MARKET", chn="CH-RETAIL", sku="SKU-TEA-SINGLE", rq=1, aq=0)
    b.add("sales", id="SP-UZ", scen="Upside", m=M(2), pool="SPOOL-U", act="ACT-JANUARY-MARKET", chn="CH-RETAIL", sku="SKU-TEA-SINGLE", rq=1, aq=0, dt=M(3))
    r = t.go(); t.ready(False)
    keys = [k for k in r.col("qty", "id") if k]
    t.eq("Distinct keys", len(keys), 5)
    t.eq("Inherited supply key", keys[0], "Upside|2026-01|SPOOL-20260101|PRD-STRAWBERRY")
    t.eq("Demand-only key", r.at("qty", "Upside|2026-02|SPOOL-U|PRD-TEA", "unf"), 4)
    t.chk("CHK-COV", "PASS")
    t.eq("M1 stays ready", r.fs("pl", "rev"), 374); t.eq("M2 blocked", r.fs("pl", "rev", 1), "NOT READY"); t.eq("M3 stays ready", r.fs("cf", "cash", 2), r("fp", "cash", 2))
    t.eq("Year 1 blocked", r("pla", "y1", r.m.T["pla"].pos["rev"]), "NOT READY"); t.eq("Year 2 ready", r("pla", "y2", r.m.T["pla"].pos["rev"]), 0)


@case("N37", "Derived operational keys", "More than 800 derived keys")
def _(t):
    b = t.b
    for i in range(6, 30):
        b.add("prd", id=f"PRD-{i}", name="x", rm="RCP-TEA", u="cup", meth="Batch", pol="Same-day dispose", cp="CPOOL-NONE", pkg="None confirmed", ds="DEMO")
        b.add("sc", id=f"SC-{i}", sku=f"SKU-{i // 4}", prd=f"PRD-{i}", q=1) if i < 28 else None
    for s in range(1, 7):
        b.add("sku", id=f"SKU-{s}", name="k", u="box", tax="TAX-EXEMPT", pkg="None confirmed", ds="DEMO")
        b.add("cprice", id=f"CP-{s}", sku=f"SKU-{s}", chn="CH-RETAIL", p=1, scen="Base", f=M(1))
        for j in range(1, 37):
            b.add("sales", id=f"SP-{s}-{j}", scen="Base", m=M(j), pool=mpool(j), act="ACT-JANUARY-MARKET", chn="CH-RETAIL", sku=f"SKU-{s}", rq=0, aq=0, po=1)
    for j in range(5, 37):
        b.add("pool", id=mpool(j), name="x", d=M(j), gran="Day")
    b.add("prod", id="PP-A", scen="Base", m=M(1), pool="SPOOL-20260101", prd="PRD-28", q=0)
    for j in range(1, 10):
        b.add("prod", id=f"PP-B{j}", scen="Base", m=M(j), pool=mpool(j), prd="PRD-29", q=0)
    r = t.go(); t.ready(False)
    i = r.find("cov", "src", "Sales Quantity Expansion")
    t.eq("Keys beyond 800", r("cov", "over", i), 3 + 10 + 22 * 36 - 800); t.eq("Status", r("cov", "val", i), "CAPACITY EXCEEDED")


@case("N38", "Daily dates", "Mid-month price, wage, recipe and tax changes; settlement in days")
def _(t):
    b = t.b; e, s = D(2026, 1, 14), D(2026, 1, 15)
    b.set("cprice", "CP-TEA-RETAIL", to=e); b.add("cprice", id="CP-TEA2", sku="SKU-TEA-SINGLE", chn="CH-RETAIL", p=4, scen="Base", f=s)
    b.set("wage", "WAGE-BAKER-1", to=e); b.add("wage", id="WAGE-2", lab="LAB-BAKER", w=30, scen="Base", f=s)
    b.set("price", "PRC-TEA-1", to=e); b.add("price", id="PRC-TEA2", mat="MAT-TEA", sup="SUP-RICEMILL", q=1, p=.5, scen="Base", f=s)
    b.set("rv", "RCP-TEA-v1", to=e); b.add("rv", id="RCP-TEA-v2", rm="RCP-TEA", ver="v2", q=1, scen="Base", f=s)
    b.add("rl", id="RL-V2", rv="RCP-TEA-v2", type="Material", inp="MAT-TEA", q=2, u="cup")
    b.rows("txc").clear()
    b.add("txc", id="TRC-1", tgt="TAX-HST13", rate=.1, rec=1, f=s)
    b.add("terms", id="PT-D20", name="d", type="Customer Credit", lag=0, days=20, fp=0, ff=0)
    b.add("terms", id="PT-S45", name="d", type="Supplier Credit", lag=0, days=45, fp=0, ff=0)
    tea_month(b, 1, 10, "LATE")
    for k, i in (("sales", "SP-LATE"), ("prod", "PP-LATE"), ("shift", "SH-LATE"), ("purch", "PU-LATE-TEA")):
        b.set(k, i, dt=D(2026, 1, 20))
    b.set("sales", "SP-LATE", to="PT-D20", txo="TAX-HST13"); b.set("purch", "PU-LATE-TEA", q=20, to="PT-S45")
    r = t.go(); t.ready(); t.balanced()
    t.eq("Early price", r.at("rev", "SP-0004", "np"), 3); t.eq("Late price", r.at("rev", "SP-LATE", "np"), 4)
    t.eq("Late wage", r.at("pay", "SH-LATE", "w"), 30); t.eq("Late version", r.at("pc", "PP-LATE", "rv"), "RCP-TEA-v2")
    t.eq("Late purchase price", r.at("pu", "PU-LATE-TEA", "up"), .5); t.eq("Changed tax rate", r.at("rev", "SP-LATE", "ot"), 4)
    t.eq("Collection in February", r.at("rev", "SP-LATE", "ci"), 2); t.eq("Payment in March", r.at("pu", "PU-LATE-TEA", "pi"), 3)


@case("N39", "Working capital", "Accrued payroll and expenses, prepayments, deposits, expense and CAPEX tax, net fees")
def _(t):
    b = t.b
    b.asm("ASM-PAYROLL-LAG", 1)
    b.add("terms", id="PT-S1", name="s", type="Supplier Credit", lag=1, fp=0, ff=0)
    b.add("terms", id="PT-ADV", name="a", type="Supplier Credit", lag=0, adv=1, fp=0, ff=0)
    b.add("terms", id="PT-DEP", name="d", type="Customer Credit", lag=1, dp=.5, dl=1, fp=0, ff=0)
    b.set("terms", "PT-CARD", lag=1, fb="Net of tax", ftm="Deducted at settlement"); b.set("sales", "SP-0001", to="PT-CARD", ord=10)
    b.add("tax", id="TAX-H", name="h", rate=.1, rec=.5, ds="DEMO")
    b.set("oc", "COST-KITCHEN-RENT", terms="PT-S1", tax="TAX-H"); b.set("oc", "COST-ADMIN", terms="PT-S1")
    b.add("oxp", id="OX-P", scen="Base", m=M(3), oc="COST-ADMIN", type="Additional", fo=100, to="PT-ADV", txo="TAX-HST13")
    b.set("asset", "AST-0001", terms="PT-S1", tax="TAX-H")
    tea_month(b, 3); b.set("sales", "SP-X3", to="PT-DEP")
    for a, v in (("OA-PREP", 10), ("OA-ACCPAY", 20), ("OA-ACCEXP", 30), ("OA-DEFREV", 40)):
        b.set("ob", a, v=v, lag=2)
    b.set("ob", "OA-RE", v=-80)
    r = t.go(); t.ready(); t.balanced()
    t.eq("COGS with overhead tax", r.fs("pl", "cogs"), 291); t.eq("Accrued payroll", r.fs("bs", "apy"), 130)
    t.eq("Accrued expenses", r.fs("bs", "acc"), 30 + 66 + 30); t.eq("Prepaid", r.fs("bs", "pre", 1), 113)
    t.eq("Fees on net", r.fs("pl", "fee"), 3.5); t.eq("Net processor receivable", r.fs("bs", "par"), 96.5)
    t.eq("Deferred revenue M2", r.fs("bs", "dfr", 1), 15); t.eq("Released M3", r.fs("bs", "dfr", 2), 0)
    t.eq("CAPEX capitalized", r.fs("bs", "gfa", 1), 63); t.eq("CAPEX payable", r.fs("bs", "cpay", 1), 63); t.eq("M3 OPEX", r.fs("pl", "ox", 2), 130)


@case("N40", "Tax", "Fiscal-year income tax with adjustments, losses and a rate change")
def _(t):
    b = t.b
    b.asm("ASM-TAX-INCOME", .2); b.asm("ASM-TAX-LOSS-OPEN", 10); b.asm("ASM-TAX-LOSS-LIMIT", .5); b.asm("ASM-FYE", 3)
    b.add("tadj", id="TA-1", scen="Base", m=M(1), amt=4); b.add("tadj", id="TA-2", scen="Base", m=M(4), amt=400)
    b.add("txc", id="TRC-1", tgt="INCOME", rate=.25, f=M(2))
    r = t.go(); t.ready(); t.balanced()
    t.eq("M1 tax after loss limit", r("tx", "it"), .2 * 50); t.eq("M2 reversal", r("tx", "it", 1), -10); t.eq("M3 carryforward", r("tx", "lc", 2), 10 + 202.4 - 60)
    ytd = 400 - 11.1
    t.eq("M4 losses used", r("tx", "lu", 3), 152.4); t.eq("M4 tax at new rate", r("tx", "it", 3), .25 * (ytd - 152.4))


@case("N41", "Tax", "V2 monthly income tax basis and an unregistered business")
def _(t):
    b = t.b
    b.asm("ASM-TAX-INCOME", .2); b.asm("ASM-TAX-METHOD", "Monthly positive income"); b.asm("ASM-TAX-REG", "Not registered")
    b.set("sales", "SP-0001", txo="TAX-HST13"); b.set("mat", "MAT-STRAWBERRY", tax="TAX-HST13")
    b.add("tadj", id="TA-1", scen="Base", m=M(2), amt=201.2)
    r = t.go(); t.ready(); t.balanced()
    t.eq("No output tax", r("tx", "ot"), 0); t.eq("Purchase tax is a cost", r.fs("pl", "cogs"), 288 + 4.68)
    t.eq("M1 tax", r("tx", "it"), .2 * (56 - 4.68)); t.eq("M2 tax on positive month", r("tx", "it", 1), 20)


@case("N42", "Financing", "Deferred and scheduled interest, opening accrued interest")
def _(t):
    b = t.b
    b.set("loan", "LN-0001", it="Pay following month")
    b.add("loan", id="LN-E", scen="Base", name="e", org="Existing", amt=50, rate=.12, term=6, meth="Custom", fee=0, it="Pay at maturity", oai=3)
    b.add("sched", id="LS-1", loan="LN-E", m=M(2), amt=0, si=7); b.add("sched", id="LS-2", loan="LN-E", m=M(4), amt=50)
    b.set("ob", "OA-RE", v=-53)
    r = t.go(); t.ready(); t.balanced()
    t.eq("M1 accrued", r.fs("bs", "ip"), 3.5); t.eq("Scheduled interest", r.at("debt", "LN-E", "int", i=2), 7)
    t.eq("M2 paid", r("fin", "ipd", 1), 0); t.eq("M3 paid", r("fin", "ipd", 2), 1.2)
    t.eq("Paid at maturity", r.at("debt", "LN-E", "ipd", i=4), 3 + .5 + 7 + 1); t.eq("Debt service", r("fund", "ds", 2), 11.2); t.eq("Maturity exposure", r("fund", "mat", 2), 10)


@case("N43", "Standard cost and overrides", "Normal session drivers, standard depreciation, per-version labour, overhead and opening overrides")
def _(t):
    b = t.b
    b.asm("ASM-SCENARIO", "Upside")
    b.set("cpool", "CPOOL-DAIFUKU", ns=6, nh=12)
    b.add("oc", id="COST-SES", name="s", cls="VOH", beh="Variable", drv="Sessions", amt=4, cp="CPOOL-DAIFUKU", rec="Recurring", scen="Base", f=M(1))
    b.add("oc", id="COST-HR", name="h", cls="VOH", beh="Variable", drv="Kitchen hours", amt=2, cp="CPOOL-DAIFUKU", rec="Recurring", scen="Base", f=M(1))
    b.add("oc", id="COST-FOH-U", name="u", cls="FOH", beh="Fixed", drv="Month", amt=36, cp="CPOOL-DAIFUKU", rec="Recurring", scen="Upside", rpl="COST-KITCHEN-RENT", f=M(1), to=M(2))
    b.add("oc", id="COST-OX-U", name="u", cls="General and Administrative", beh="Fixed", drv="Month", amt=25, rec="Recurring", scen="Upside", rpl="COST-ADMIN", f=M(1), to=M(3))
    b.set("oxp", "OX-0005", fo=None)
    b.add("asset", id="AST-K", scen="Base", name="k", org="New", m=M(1), svc=M(1), cost=120, res=0, life=10, use=1, cp="CPOOL-DAIFUKU")
    b.add("rv", id="RCP-TEA-v2", rm="RCP-TEA", ver="v2", q=1, scen="Base", f=M(6)); b.set("rv", "RCP-TEA-v1", to=D(2026, 5, 31))
    b.add("rl", id="RL-V2", rv="RCP-TEA-v2", type="Material", inp="MAT-TEA", q=1, u="cup")
    b.add("ram", id="RAM-V2", rm="RCP-TEA", rv="RCP-TEA-v2", sa="SACT-ASSEMBLY", q=3)
    b.add("oinv", id="MAT-CUSTARD", q=10, v=4, scen="Upside", asof=M(1))
    b.add("obo", id="OBO-1", a="OA-CASH", scen="Upside", v=2000); b.add("obo", id="OBO-2", a="OA-EQUITY", scen="Upside", v=2004)
    r = t.go(); t.ready(); t.balanced()
    t.eq("Standard VOH", r.at("soh", "CPOOL-DAIFUKU", "v"), .2 + 24 / 120 + 24 / 120, 1e-6); t.eq("Standard FOH", r.at("soh", "CPOOL-DAIFUKU", "f"), (36 + 12) / 120, 1e-6)
    t.eq("M1 FOH replaced", r.at("oh", "CPOOL-DAIFUKU", "foh"), 48); t.eq("M3 FOH back to Base", r.at("oh", "CPOOL-DAIFUKU", "foh", i=3), 72)
    t.eq("Plan line follows replacement", r.fs("pl", "ox"), 20); t.eq("Replaced recurring OPEX", r.fs("pl", "ox", 1), 25)
    t.eq("v1 labour", r.at("ruc", "RCP-TEA-v1", "ul"), 1); t.eq("v2 labour", r.at("ruc", "RCP-TEA-v2", "ul"), 3)
    t.eq("Opening cash", r.fs("cf", "oc"), 2000); t.eq("Opening inventory", r.fs("bs", "rinv"), 4)


@case("N44", "Analysis", "Unallocated shared cost and investment appraisal")
def _(t):
    b = t.b
    b.asm("ASM-ALLOC", "Leave unallocated"); b.asm("ASM-DISCOUNT", .12); b.rows("icf").clear()
    b.add("icf", id="ICF-1", scen="Base", m=M(1), amt=-1000)
    for j in range(2, 14):
        b.add("icf", id=f"ICF-{j}", scen="Base", m=M(j), amt=100)
    r = t.go(); t.ready()
    t.eq("Nothing allocated", r.at("chp", "CH-RETAIL", "sh"), 0)
    t.eq("Allocated plus unallocated = EBIT", sum(x for x in r.col("chp", "fa") if isinstance(x, (int, float))) - r.at("chp", "CH-RETAIL", "un"), sum(r.col("pt", "ebit")) + sum(r.col("pt", "dep")))
    d = 1.12 ** (1 / 12) - 1
    t.eq("NPV", r("inv_a", "npv"), -1000 + sum(100 / (1 + d) ** j for j in range(1, 13))); t.eq("Payback", r("inv_a", "pay"), 11)
    t.eq("IRR", r("inv_a", "irr"), (1.0292285) ** 12 - 1, 1e-4); t.eq("Sell-through", r("fund", "sthr"), 86 / 100, 1e-6)


@case("N45", "Financing and working capital", "Quarterly loan payments, opening invoices, write-off, CAPEX purchase date, replaced OPEX")
def _(t):
    b = t.b
    b.set("loan", "LN-0001", term=12, gr=0, fq=3, meth="Equal payment")
    b.add("loan", id="LN-Q", scen="Base", name="q", org="New", m=M(1), amt=120, rate=.12, term=12, gr=6, fq=6, meth="Equal principal", fee=0)
    b.add("terms", id="PT-S20", name="d", type="Supplier Credit", lag=0, days=20, fp=0, ff=0)
    b.set("asset", "AST-0001", dt=D(2026, 2, 20), terms="PT-S20")
    b.set("oxp", "OX-0001", fo=25)
    for i, (a, v, mo) in enumerate((("Customer AR", 40, 2), ("Customer AR", 45, 5), ("Supplier AP", 30, 3), ("Processor Receivables", 10, 40))):
        b.add("oic_d", id=f"OI-{i}", scen="Base", m=M(mo), type=a, amt=v)
    b.set("ob", "OA-RE", v=65)
    b.add("wo", id="WO-1", scen="Base", m=M(2), amt=15, cm=M(5))
    r = t.go(); t.ready(); t.balanced()
    pmt = 120 * .03 / (1 - 1.03 ** -4)
    t.eq("No principal between payments", r.at("debt", "LN-0001", "p", i=3), 0); t.eq("Quarterly principal", r.at("debt", "LN-0001", "p", i=4), pmt - 3.6)
    t.eq("Accrued between payments", r.at("debt", "LN-0001", "ip", i=3), 2.4); t.eq("Quarterly interest paid", r.at("debt", "LN-0001", "ipd", i=4), 3.6)
    t.eq("Half-yearly principal", r.at("debt", "LN-Q", "p", i=12), 120); t.eq("Half-yearly interest", r.at("debt", "LN-Q", "ipd", i=6), 7.2)
    t.eq("CAPEX paid from purchase date", r("fp", "capex", 2), -60); t.eq("Replaced OPEX", r("mox", "repl"), 30)
    t.eq("Opening AR", r("wc", "oar"), 85); t.eq("Write-off expense", r.fs("pl", "oth", 1), 15); t.eq("AR after write-off", r.fs("bs", "ar", 1), 30)
    t.eq("AR cleared", r.fs("bs", "ar", 4), 0); t.eq("Collection net of write-off", r("wc", "col", 4), 30); t.eq("AP cleared", r.fs("bs", "ap", 2), 0); t.eq("Beyond horizon", r.fs("bs", "par", 35), 10)


def prod_fill(b):
    for a, k, c, lab, u, kind, o, d in ASM:
        if kind not in OPTIONAL:
            b.set("asm", a, v="FORECAST" if k == "Class" else d, st="CONFIRMED")
    for r in b.rows("ob"):
        if r["srcn"] == "Entered here":
            r["v"] = 0


@case("P01", "Production readiness", "Unmodified Production template", "PRODUCTION")
def _(t):
    r = t.go(); t.ready(False); t.chk("CHK-ASM"); t.chk("CHK-OPEN")
    t.eq("Missing burden", r.at("ctl", "ASM-BURDEN", "val"), "MISSING INPUT"); t.eq("Missing tax", r.at("ctl", "ASM-TAX-INCOME", "val"), "MISSING INPUT")


@case("P02", "Production readiness", "Confirmed zeros and no sales", "PRODUCTION")
def _(t):
    prod_fill(t.b); t.b.asm("ASM-ZERO-ACTIVITY", ZERO)
    r = t.go(); t.ready(); t.eq("Revenue", r.fs("pl", "rev"), 0)


@case("P03", "Production readiness", "Fixture entered into Production gives identical results", "PRODUCTION")
def _(t):
    b = t.b; prod_fill(b)
    for k, rows in fixture.demo().items():
        b.rows(k)[:] = [dict(r, ds="CONFIRMED") if "ds" in r else r for r in rows]
    b.set("ob", "OA-CASH", v=1000); b.set("ob", "OA-EQUITY", v=1000)
    t.go(); t.base()


@case("P04", "Production readiness", "Blank minimum cash, unconfirmed yield, DEMO record", "PRODUCTION")
def _(t):
    b = t.b; prod_fill(b)
    b.asm("ASM-MIN-CASH", None); b.set("asm", "ASM-YIELD", st="TBD"); b.add("tax", id="TAX-1", name="x", rate=0, rec=1, ds="DEMO")
    b.add("mat", id="MAT-1", name="x", type="Ingredient", pu="g", bu="g", y=1, sup="SUP-1", tax="TAX-1", ds="CONFIRMED")
    b.add("oinv", id="MAT-1", q=0, v=0, scen="Base", asof=M(2))
    r = t.go(); t.ready(False); t.chk("CHK-DEMO")
    t.eq("Blank", r.at("ctl", "ASM-MIN-CASH", "val"), "MISSING INPUT"); t.chk("CHK-OPEN"); t.eq("Unconfirmed", r.at("ctl", "ASM-YIELD", "val"), "NOT CONFIRMED")



# ------------------------------------------------------------------ v1.1 remediation cases
G = "v1.1 remediation"
P1 = "SPOOL-20260101"


def names(r):
    """(sheet, row, id, shown name, expected name) for every filled reference on DATA sheets."""
    out = []
    for k, T in r.m.T.items():
        for c in T.cols:
            if not c.fk:
                continue
            x, targets = c.fk
            for i, v in enumerate(r.col(k, x)):
                if not v:
                    continue
                want = "Income tax" if v == "INCOME" else "NOT FOUND"
                for t in targets:
                    col = {"rv": "rn", "ses": "lbl"}.get(t, "name")
                    if v in r.col(t, "id"):
                        want = r.at(t, v, col); break
                out.append((k, i, v, r(k, c.key, i), want))
    return out


def enrich(b):
    """Fill reference columns the fixture leaves empty."""
    b.add("loan", id="LN-0003", scen="Base", name="Second lender", org="New", m=M(2), amt=10, rate=0, term=2, meth="Custom", fee=0)
    b.add("sched", id="LS-0001", loan="LN-0003", m=M(3), amt=10)
    b.add("obo", id="OBO-0001", a="OA-CASH", scen="Upside", v=1000)
    b.add("disp", id="DSP-0001", scen="Base", m=M(2), mat="MAT-TEA", q=0)
    b.add("oc", id="COST-ADMIN-UP", name="Admin upside", cls="General and Administrative", beh="Fixed", drv="Month", amt=30, rec="Recurring", scen="Upside", rpl="COST-ADMIN", f=M(1))
    b.add("ram", id="RAM-0006", rm="RCP-TEA", rv="RCP-TEA-v1", sa="SACT-ASSEMBLY", q=1)
    b.set("sales", "SP-0001", to="PT-CASH", txo="TAX-EXEMPT"); b.set("purch", "PU-0001", to="PT-SUP0", txo="TAX-EXEMPT")
    b.set("oxp", "OX-0001", chn="CH-RETAIL", to="PT-SUP0", txo="TAX-EXEMPT"); b.set("shift", "SH-0001", act="ACT-JANUARY-MARKET")
    b.set("cust", "CUST-WALKIN", terms="PT-CASH"); b.set("oc", "COST-ADMIN", terms="PT-SUP0", tax="TAX-EXEMPT")
    b.set("asset", "AST-0001", terms="PT-SUP0", tax="TAX-EXEMPT", cp="CPOOL-DAIFUKU")


@case("R01", G, "Rename: every reference shows the new name; shared names stay distinct by ID")
def _(t):
    b = t.b; enrich(b)
    for k in b.data:
        if k not in ("asm", "ob") and "name" in b.m.T[k].col:
            for r in b.rows(k):
                r["name"] = "New " + r["id"]
    b.set("mat", "MAT-STARCH", name="Same"); b.set("mat", "MAT-FILLING", name="Same")
    b.set("ses", "SES-0002", name=None)
    r = t.go(); t.base()
    N = names(r)
    t.eq("References checked", len(N) > 400, True, note=str(len(N)))
    t.eq("Every shown name matches its master", [n for n in N if n[3] != n[4]][:3], [])
    t.eq("Shared name flagged", r.at("mat", "MAT-STARCH", "dupn"), "SHARED NAME - USE ID")
    t.eq("Shared names keep separate costs", (r.at("muc", "MAT-STARCH", "cu"), r.at("muc", "MAT-FILLING", "cu")), (.5, .25))
    t.eq("Unnamed session described", r.at("prod", "PP-0002", "ses_n"), "Session Jan 2026 - New CPOOL-DAIFUKU")
    t.eq("Empty rows stay empty", [k for k, T in r.m.T.items() if T.cls == "DATA" and "val" in T.col and r(k, "val", T.cap - 1)], [])


def statements(r):
    return [r.v[k][i][3:] for k in ("pl", "cf", "bs") for i in range(11 if k == "pl" else 0, len(r.v[k]))]


@case("R02", G, "Sort masters, assumptions, opening balances and categories")
def _(t):
    b = t.b
    b.add("cprice", id="CP-TEA-WHOLESALE", sku="SKU-TEA-SINGLE", chn="CH-WHOLESALE", p=9, scen="Base", f=M(1))
    b.set("ob", "OA-AR", v=40, lag=2); b.set("ob", "OA-RE", v=40)
    r0 = t.go(); t.ready(); before = statements(r0); ref = r0.at("skp", "SKU-TEA-SINGLE", "rpr"); cats = sorted(t.lst("Rng_mcat"))
    for k, T in b.m.T.items():
        if T.cls == "DATA" and (T.group in ("Master Data", "Start & Control") or k == "ob"):
            b.rows(k).reverse()
    b.rows("cat").sort(key=lambda r: r["v"])
    r = t.go(); t.ready()
    t.eq("Statements unchanged", statements(r) == before, True)
    t.eq("Reference price unchanged", r.at("skp", "SKU-TEA-SINGLE", "rpr"), ref)
    t.eq("Category dropdown unchanged", sorted(t.lst("Rng_mcat")), cats)
    t.eq("Scenario dropdown", sorted(t.lst("Rng_scen")), ["Base", "Downside", "Upside"])
    t.eq("Names unchanged", [n for n in names(r) if n[3] != n[4]][:3], [])


@case("R03", G, "Sort transactions")
def _(t):
    b = t.b
    activate(b, lambda i: i in APRIL); tea_month(b, 6)
    r0 = t.go(); t.ready(); before = statements(r0)
    for k, T in b.m.T.items():
        if T.group == "Operating Plans":
            b.rows(k).reverse()
    r = t.go(); t.ready()
    t.eq("Statements unchanged", all(abs(x - y) < 1e-6 if isinstance(x, float) else x == y for p, q in zip(statements(r), before) for x, y in zip(p, q)), True)


@case("R04", G, "Record after an empty row reaches dropdowns and calculations")
def _(t):
    b = t.b
    b.add("cat", at=40, cat="Material Category", v="Late category")
    b.add("chn", at=6, id="CH-ONLINE", name="Online", terms="PT-CASH")
    b.add("cprice", at=40, id="CP-TEA-ONLINE", sku="SKU-TEA-SINGLE", chn="CH-ONLINE", p=4, scen="Base", f=M(1))
    b.add("sales", at=300, id="SP-0100", scen="Base", m=M(1), pool=P1, act="ACT-JANUARY-MARKET", chn="CH-ONLINE", sku="SKU-TEA-SINGLE", rq=2, aq=2)
    b.set("prod", "PP-0003", q=12); b.set("purch", "PU-0008", q=12); b.set("purch", "PU-0011", q=12)
    r = t.go(); t.ready()
    t.eq("Channel in dropdown", "CH-ONLINE" in t.lst("Rng_chn"), True)
    t.eq("Category in dropdown", "Late category" in t.lst("Rng_mcat"), True)
    t.eq("Name", r("sales", "chn_n", 300), "Online")
    t.eq("Revenue", r.at("chp", "CH-ONLINE", "rev"), 8); t.eq("Total revenue", r.fs("pl", "rev"), 382)


@case("R05", G, "Duplicate ID and wrong prefix")
def _(t):
    t.b.add("sup", id="sup-ricemill", name="Copy", terms="PT-SUP0")
    t.b.add("cpool", id="POOL-OLD", name="Old", type="No overhead")
    t.b.add("rv", id="RCP-TEA-v9", rm="RCP-TEA", ver="v2", q=1, scen="Base", f=M(1), st="Inactive")
    r = t.go(); t.ready(False); t.chk("CHK-DATA")
    t.eq("Duplicate ignoring case", r("sup", "val", 1), "DUPLICATE ID")
    t.eq("Wrong prefix", r.at("cpool", "POOL-OLD", "val"), "ID MUST START WITH CPOOL-")
    t.eq("Version ID", r.at("rv", "RCP-TEA-v9", "val"), "ID MUST BE RECIPE ID-VERSION")


@case("R06", G, "Invalid references")
def _(t):
    b = t.b
    b.set("sales", "SP-0001", sku="SKU-NOPE"); b.set("pk", "PK-0001", tgt="SKU-TEA-SINGLE"); b.set("shift", "SH-0001", ses="SES-9999")
    r = t.go(); t.ready(False); t.chk("CHK-DATA")
    t.eq("SKU", r.at("sales", "SP-0001", "val"), "INVALID SELLING SKU ID"); t.eq("Shown", r.at("sales", "SP-0001", "sku_n"), "NOT FOUND")
    t.eq("Target type", r.at("pk", "PK-0001", "val"), "INVALID TARGET ID"); t.eq("Session", r.at("shift", "SH-0001", "val"), "INVALID PRODUCTION SESSION ID")


@case("R07", G, "Use after the deactivation date is rejected")
def _(t):
    tea_month(t.b, 3); t.b.set("sku", "SKU-TEA-SINGLE", st="Inactive", off=M(3)); t.b.set("lab", "LAB-BAKER", st="Inactive", off=M(2))
    r = t.go(); t.ready(False)
    t.eq("SKU", r.at("rev", "SP-X3", "val"), "SKU DEACTIVATED"); t.eq("Role", r.at("pay", "SH-X3", "val"), "ROLE DEACTIVATED")
    t.eq("January stays valid", r.at("rev", "SP-0004", "val"), "OK")


@case("R08", G, "History before the deactivation date stays valid")
def _(t):
    t.b.set("sku", "SKU-TEA-SINGLE", st="Inactive", off=M(3)); t.b.set("prd", "PRD-STRAWBERRY", st="Inactive", off=M(2))
    r = t.go(); t.base()
    t.eq("SKU", r.at("rev", "SP-0004", "ref"), "HISTORICAL"); t.eq("Product", r.at("pc", "PP-0001", "ref"), "HISTORICAL")


def broken_upside(b):
    b.set("sales", "SP-0006", aq=None); b.set("purch", "PU-0016", mat="MAT-NOPE")
    b.set("cprice", "CP-TEA-RETAIL-UPSIDE", p=None); b.add("price", id="PRC-TEA-UP", mat="MAT-TEA", sup="SUP-RICEMILL", q=1, scen="Upside", f=M(1), ds="TBD")
    b.add("rv", id="RCP-TEA-v2", rm="RCP-TEA", ver="v2", q=1, scen="Upside", f=M(1))
    b.add("rl", id="RL-0100", rv="RCP-TEA-v2", type="Material", inp="MAT-TEA", q=1, u="kg"); b.add("rl", id="RL-0101", rv="RCP-TEA-v2", type="Material", inp="MAT-NOPE", q=1, u="cup")
    b.add("ram", id="RAM-0100", rm="RCP-TEA", rv="RCP-TEA-v2", sa="SACT-NOPE", q=1)
    b.add("ovr", a="ASM-BURDEN", scen="Upside"); b.add("oinv", id="MAT-TEA", scen="Upside", q=1)
    b.add("loan", id="LN-0009", scen="Upside", name="x", org="New", m=M(1), amt=10, rate=0, term=2, meth="Custom", fee=0); b.add("sched", id="LS-0009", loan="LN-0009", m=M(2))
    b.add("pool", id="SPOOL-UP", name="x", scen="Upside")


@case("R09", G, "Incomplete unselected scenario does not block and stays visible")
def _(t):
    broken_upside(t.b)
    r = t.go(); t.base(); t.chk("CHK-DATA", "PASS"); t.chk("CHK-TBD", "PASS"); t.chk("CHK-OTHER")
    t.eq("Standard cost ready", r("rdy", "v", 2), "READY")
    t.eq("Row message visible", r.at("sales", "SP-0006", "val"), "MISSING APPROVED QTY")
    t.eq("Diagnostic count", r("rdy", "v", 9), 10)
    t.eq("Scenario Resolution", r("scn", "oth", r.find("scn", "fam", "Sales Plan")), 1)


@case("R10", G, "The same errors block once that scenario is selected")
def _(t):
    broken_upside(t.b); t.b.asm("ASM-SCENARIO", "Upside")
    r = t.go(); t.ready(False); t.chk("CHK-DATA"); t.chk("CHK-TBD"); t.chk("CHK-OTHER", "PASS")


@case("R11", G, "Inherited Base errors and unassignable rows block; replaced Base errors do not")
def _(t):
    b = t.b; b.asm("ASM-SCENARIO", "Upside")
    b.set("sales", "SP-0001", aq=None)   # replaced by Upside's own sales
    r = t.go(); t.ready(); t.chk("CHK-OTHER")
    b.set("prod", "PP-0001", q=-1)       # inherited
    b.add("own", id="OF-0001", scen="Upside", m=M(1), type="Contribution", amt=5, st=None)
    r = t.go(); t.ready(False); t.chk("CHK-DATA")
    t.eq("Inherited error blocks", r.at("prod", "PP-0001", "bad"), 1); t.eq("Row without status blocks", r.at("own", "OF-0001", "bad"), 1)


@case("R12", G, "Switching scenario updates outputs")
def _(t):
    r = t.go(); t.eq("Base OPEX", r.fs("pl", "ox"), 30)
    t.b.asm("ASM-SCENARIO", "Downside")
    r = t.go(); t.ready()
    t.eq("Summary", r("ssum", "v"), "Downside"); t.eq("OPEX", r.fs("pl", "ox"), 50); t.eq("Net income", r.fs("pl", "ni"), 36); t.eq("Cash", r.fs("cf", "cash"), 856)
    t.eq("Debt", r.fs("bs", "tl", 1), 150)


def no_dates(r):
    return [(k, c.key) for k, T in r.m.T.items() if T.cls == "OUTPUT" or k in ("cal", "mr", "qty", "mcogs", "rox") for c in T.cols
            if c.fmt in ("date", "month") and any(isinstance(x, (int, float)) for x in r.col(k, c.key))]


@case("R13", G, "Blank forecast start gives no artificial dates")
def _(t):
    t.b.asm("ASM-FORECAST-START", None)
    r = t.go(); t.ready(False); t.chk("CHK-ASM")
    t.eq("No dates", no_dates(r), []); t.eq("Month dropdown empty", [x for x in t.lst("Rng_month") if x], [])
    t.eq("Period label blank", r.fs("pl", "hdr") or "", ""); t.eq("Summary", r("ssum", "v", 1), "MISSING INPUT")
    t.eq("No year 2000", [x for x in r.col("ctl", "v") if x == 2000], [])


@case("R14", G, "Blank required data leaves outputs and checks unevaluated")
def _(t):
    t.b.asm("ASM-MIN-CASH", None); t.b.set("price", "PRC-TEA-1", p=None)
    r = t.go(); t.ready(False)
    for c in ("CHK-CASH", "CHK-FP", "CHK-MCOGS", "CHK-REV", "CHK-STD-MUC"):
        t.chk(c, "NOT EVALUATED")
    t.eq("Missing price is not zero", r.at("muc", "MAT-TEA", "cu") or "", ""); t.eq("Price status", r.at("muc", "MAT-TEA", "ps"), "MISSING INPUT")
    t.eq("Funding", r("fund", "gap"), "NOT READY"); t.eq("Standard cost", r("prp", "std"), "NOT EVALUATED"); t.eq("Draft revenue", r("cop", "drev"), "NOT EVALUATED")
    t.eq("NPV", r("inv_a", "npv"), "NOT EVALUATED")


@case("R15", G, "Funding check is not evaluated when one month fails")
def _(t):
    t.b.set("prod", "PP-0001", yo=.7)
    r = t.go(); t.ready(False); t.chk("CHK-CASH", "NOT EVALUATED"); t.chk("CHK-QTY")


@case("R16", G, "An empty plan is incomplete until zero activity is confirmed")
def _(t):
    b = t.b
    for k in CORE:
        for r in b.rows(k):
            r["st"] = "Inactive"
    r = t.go(); t.ready(False); t.chk("CHK-PLAN"); t.chk("CHK-FP", "NOT EVALUATED")
    t.eq("Standard cost still ready", r("rdy", "v", 2), "READY")
    b.asm("ASM-ZERO-ACTIVITY", ZERO)
    r = t.go(); t.ready(); t.balanced()
    t.eq("Revenue is zero", r.fs("pl", "rev"), 0); t.eq("Fixed overhead remains", r.fs("pl", "cogs"), 60)
    t.eq("Month label", r("mr", "act"), "CONFIRMED ZERO ACTIVITY")
    b.set("oxp", "OX-0001", st="Active")
    r = t.go(); t.ready(False); t.chk("CHK-PLAN")


@case("R17", G, "Confirmed zero price and zero-activity months inside a plan")
def _(t):
    t.b.set("price", "PRC-CUSTARD-1", p=0)
    r = t.go(); t.base()
    t.eq("Zero price", r.at("muc", "MAT-CUSTARD", "cu"), 0); t.eq("Status", r.at("muc", "MAT-CUSTARD", "ps"), "CONFIRMED ZERO")
    t.eq("Empty month", r("mr", "act", 5), "NO ACTIVITY PLANNED"); t.eq("Empty month ready", r("mr", "val", 5), "READY"); t.eq("Empty month revenue", r.fs("pl", "rev", 5), 0)


@case("R18", G, "Final supported row of each plan flows to calculations and outputs")
def _(t):
    b = t.b
    last = lambda k: b.m.T[k].cap - 1
    base = dict(scen="Base", m=M(36))
    b.add("pool", at=last("pool"), id="SPOOL-20281201", name="Last", d=M(36), gran="Day")
    b.add("sales", at=last("sales"), id="SP-0800", pool="SPOOL-20281201", act="ACT-JANUARY-MARKET", chn="CH-RETAIL", sku="SKU-TEA-SINGLE", rq=10, aq=10, **base)
    b.add("prod", at=last("prod"), id="PP-0400", pool="SPOOL-20281201", prd="PRD-TEA", q=10, **base)
    b.add("shift", at=last("shift"), id="SH-0400", pool="SPOOL-20281201", prd="PRD-TEA", lab="LAB-BAKER", e=1, h=.5, rep=1, **base)
    b.add("purch", id="PU-0399", mat="MAT-CUP", q=10, **base); b.add("purch", at=last("purch"), id="PU-0400", mat="MAT-TEA", q=10, **base)
    b.add("oxp", at=last("oxp"), id="OX-0200", oc="COST-ADMIN", type="Additional", fo=7, **base)
    r = t.go(); t.ready(); t.balanced()
    t.eq("Sales calc", r("rev", "rev", 799), 30); t.eq("Production calc", r("pc", "gq", 399), 10); t.eq("Payroll calc", r("pay", "tot", 399), 10)
    t.eq("Purchase calc", r("pu", "net", 399), 2); t.eq("OPEX calc", r("oxc", "amt", 199), 7)
    t.eq("Revenue", r.fs("pl", "rev", 35), 30); t.eq("COGS", r.fs("pl", "cogs", 35), 14); t.eq("Net income", r.fs("pl", "ni", 35), 9)


@case("R19", G, "Records beyond capacity are counted as records and fail")
def _(t):
    b = t.b
    b.raw += [("sales", "B809", "SP-0801"), ("sales", "C809", "Base"), ("sales", "F809", P1), ("sales", "C812", "Base"),
              ("cat", "B89", "Department"), ("cat", "C89", "Extra"), ("ob", "B26", "OA-X"), ("asm", "G40", "5"), ("purch", "B5000", "PU-9999"), ("purch", "C5000", "Base")]
    r = t.go(); t.ready(False); t.chk("CHK-COV")
    for s, n in (("Sales Plan", 2), ("Category Master", 1), ("Opening Balances", 1), ("Assumptions", 1), ("Purchase Plan", 1), ("Shift Plan", 0)):
        t.eq(s, r("cov", "over", r.find("cov", "src", s)), n)


@case("R20", G, "Balance sheet and cash flow reconcile independently in every month")
def _(t):
    b = t.b
    activate(b, lambda i: i in APRIL); b.asm("ASM-TAX-INCOME", .2); b.asm("ASM-PAYROLL-LAG", 1)
    b.set("sales", "SP-0004", txo="TAX-HST13"); b.add("own", id="OF-0001", scen="Base", m=M(2), type="Contribution", amt=100)
    r = t.go(); t.ready()
    A = "cash ar par rinv pkinv pre nfa df".split(); Lb = "ap apy acc ip dfr cpay st itp cur ltd".split()
    bs = lambda k, j: r.fs("bs", k, j); cf = lambda k, j: r.fs("cf", k, j)
    t.eq("Assets = liabilities + equity", max(abs(sum(bs(k, j) for k in A) - sum(bs(k, j) for k in Lb) - bs("eq", j) - bs("re", j)) for j in range(36)), 0)
    t.eq("Cash roll-forward", max(abs(cf("oc", j) + cf("cfo", j) + cf("cfi", j) + cf("cff", j) - bs("cash", j)) for j in range(36)), 0)
    t.eq("Opening = prior closing", max(abs(cf("oc", j) - cf("cash", j - 1)) for j in range(1, 36)), 0)
    t.eq("Retained earnings roll-forward", max(abs(bs("re", j) - (bs("re", j - 1) if j else 0) - r.fs("pl", "ni", j)) for j in range(36)), 0)
    t.eq("Cash flow starts from net income", max(abs(cf("ni", j) - r.fs("pl", "ni", j)) for j in range(36)), 0)


LISTS = {"R02": ["Rng_mcat", "Rng_scen"], "R04": ["Rng_chn", "Rng_mcat"], "R13": ["Rng_month"]}
MODELS = {}


def worker(args):
    slot, cases = args
    L = Live(30 + slot)
    out = []
    try:
        for n_, tid in enumerate(cases):
            if n_ and n_ % 6 == 0:   # LibreOffice keeps memory from closed documents
                L.quit(); L = Live(30 + slot)
            _, g, d, mode, fn = next(c for c in CASES if c[0] == tid)
            if mode not in MODELS:
                MODELS[mode] = model(mode)
            perf = {}
            b = Book(MODELS[mode], ROOT / NAMES[mode])

            def run(b):
                src = b.save(TMP / f"{tid}.xlsx")
                t0 = time.time()
                L.open(src)
                try:
                    L.calc(True)
                    r = Res(b.m, snapshot(L, b.m))
                    r.lists = {n: listing(L, n) for n in LISTS.get(tid, [])}
                finally:
                    L.close()
                perf["seconds"] = round(perf.get("seconds", 0) + time.time() - t0, 1)
                return r
            t = T(b, run)
            try:
                fn(t)
            except Exception:
                t.out.append(dict(check="Execution", expected="completed", actual=traceback.format_exc()[-500:], ok=False, note=""))
            (TMP / f"{tid}.xlsx").unlink(missing_ok=True)
            st = "PASS" if all(o["ok"] for o in t.out) else "FAIL"
            print(tid, st, perf, [o for o in t.out if not o["ok"]][:8], flush=True)
            out.append(dict(id=tid, group=g, desc=d, workbook=NAMES[mode], engine="LibreOffice 24.2 full recalculation", status=st, checks=t.out, **perf))
    finally:
        L.quit()
    return out


def main(sel):
    TMP.mkdir(exist_ok=True, parents=True)
    ids_ = [c[0] for c in CASES if not sel or c[0] in sel]
    n = min(3, len(ids_))
    with mp.Pool(n) as pool:
        res = [r for part in pool.map(worker, [(s, ids_[s::n]) for s in range(n)]) for r in part]
    f = ROOT / "results_numerical.json"
    old = {r["id"]: r for r in json.loads(f.read_text())} if sel and f.exists() else {}
    old.update({r["id"]: r for r in res})
    f.write_text(json.dumps([old[c[0]] for c in CASES if c[0] in old], indent=1, default=str))


if __name__ == "__main__":
    main(sys.argv[1:])
