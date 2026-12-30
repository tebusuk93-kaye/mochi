"""DEMO fixture (Stage 5B Fixture A with v1.1 IDs) and the clean Production template."""
import datetime as dt
from ids import mig
D = dt.date
M1, M2, M3, M4, END = D(2026, 1, 1), D(2026, 2, 1), D(2026, 3, 1), D(2026, 4, 1), D(2099, 12, 31)
UNITS = [("g", "Mass", "g", 1), ("kg", "Mass", "g", 1000), ("ml", "Volume", "ml", 1), ("L", "Volume", "ml", 1000), ("piece", "Count", "piece", 1),
         ("dozen", "Count", "piece", 12), ("cup", "Count", "cup", 1), ("portion", "Package", "portion", 1), ("box", "Package", "box", 1),
         ("bag", "Package", "bag", 1), ("case", "Package", "case", 1), ("set", "Package", "set", 1), ("batch", "Batch", "batch", 1)]


def common(demo):
    cats = [("Scenario", v, d) for v, d in (("Base", "Base case; source for inheritance"), ("Upside", "Upside case"), ("Downside", "Downside case"))]
    cats += [("Department", v, "") for v in ("Management and Strategy", "Procurement", "Operations", "Marketing", "Production", "Admin")]
    cats += [("Activity Type", v, "") for v in (("Production+Sales", "Fixed-cost carry") if demo else ()) + ("Pop-up", "Market", "Wholesale", "Online", "Ongoing operations")]
    cats += [("Material Category", v, "") for v in (("Mochi", "Filling", "Fruit", "Matcha", "Packaging", "Beverage", "Skin") if demo else ("Dry goods", "Fresh produce", "Filling", "Beverage", "Packaging"))]
    cats += [("Product Category", v, "") for v in ("Daifuku", "Beverage")]
    return {"cat": [dict(cat=a, v=b, d=c) for a, b, c in cats], "unit": [dict(id=a, dim=b, base=c, f=d) for a, b, c, d in UNITS]}


def rows(keys, data, **kw):
    ks = keys.split()
    return [dict(dict(zip(ks, r)), **kw) for r in data]


def demo():
    F = common(True)
    A = dict(st="Active")
    MS = dict(st="Active", ds="DEMO")
    E = dict(scen="Base", f=M1, to=END, st="Active")
    F["terms"] = rows("id name type lag fp ff", [("PT-CASH", "Cash on sale", "Cash", 0, 0, 0), ("PT-NET1", "Customer credit, one month", "Customer Credit", 1, 0, 0),
                                                ("PT-SUP0", "Supplier paid in month", "Supplier Credit", 0, 0, 0), ("PT-CARD", "Illustrative card processing", "Processor", 0, 0.025, 0.1)], **A)
    F["tax"] = rows("id name rate rec st", [("TAX-DEMO-0", "Zero-rated food", 0, 1, "Active"), ("TAX-DEMO-13", "HST 13%", 0.13, 1, "Active"), ("TAX-INACTIVE", "Inactive example", 0.05, 1, "Inactive")], ds="DEMO")
    F["sup"] = rows("id name terms", [("SUP-DEMO", "Rice mill supplier", "PT-SUP0")], **A)
    F["chn"] = rows("id name terms", [("CH-RETAIL", "Retail counter", "PT-CASH"), ("CH-WHOLESALE", "Wholesale box", "PT-NET1")], **A)
    F["cust"] = rows("id name chn", [("CUST-WALKIN", "Walk-in", "CH-RETAIL"), ("CUST-BOX", "Box wholesale buyer", "CH-WHOLESALE")], **A)
    mats = [("GF", "Shiratamako portion", "Mochi", "Ingredient", "portion", "piece", 1), ("ST", "Starch portion (skin)", "Mochi", "Ingredient", "portion", "piece", .5),
            ("FILL", "Sweet filling portion", "Filling", "Ingredient", "portion", "piece", .25), ("FRUIT", "Strawberry portion", "Fruit", "Ingredient", "portion", "piece", .6),
            ("MATCHA", "Matcha paste portion", "Matcha", "Ingredient", "portion", "piece", .3), ("MFILL", "Matcha filling portion", "Filling", "Ingredient", "portion", "piece", .12),
            ("MSK", "Matcha skin portion (simplified)", "Mochi", "Ingredient", "portion", "piece", .08), ("WRAP", "Daifuku wrapper", "Packaging", "Packaging", "piece", "piece", .1),
            ("BOX", "Four-piece box", "Packaging", "Packaging", "piece", "piece", .5), ("TEA", "Tea portion", "Beverage", "Ingredient", "portion", "cup", .2),
            ("CUP", "Tea cup", "Packaging", "Packaging", "piece", "piece", .2), ("CUS", "Custard filling", "Filling", "Ingredient", "g", "g", .4),
            ("BLK", "Black sesame", "Filling", "Ingredient", "g", "g", .35), ("CSK", "Custard skin", "Skin", "Ingredient", "g", "g", .25), ("BSK", "Black sesame skin", "Skin", "Ingredient", "g", "g", .25)]
    F["mat"] = [dict(id="MAT-" + a, name=n, cat=c, type=t, pu=p, bu=b, pack=1 if p == "portion" else None, y=1, sup="SUP-DEMO", tax="TAX-DEMO-0", **MS) for a, n, c, t, p, b, _ in mats]
    F["price"] = [dict(id="PRC-" + x[0], mat="MAT-" + x[0], sup="SUP-DEMO", q=1, p=x[6], **E) for x in mats]
    F["price"].insert(1, dict(id="PRC-GF-OLD", mat="MAT-GF", sup="SUP-DEMO", q=1, p=9.99, scen="Base", f=D(2020, 1, 1), to=D(2025, 12, 31), st="Inactive"))
    rc = [("RCP-SKIN-DEMO", "Gyuhi mochi skin", "Component", None, "piece", 10), ("RCP-STR-FIN", "Strawberry daifuku finished (1 skin unit)", "Finished Product", "PRD-STR", "piece", 1),
          ("RCP-STR-BATCH", "Strawberry daifuku finished (1 skin batch)", "Finished Product", "PRD-STR-BATCH", "piece", 1), ("RCP-MAT-FIN", "Matcha daifuku finished (direct)", "Finished Product", "PRD-MAT", "piece", 1),
          ("RCP-TEA", "Tea finished", "Finished Product", "PRD-TEA", "cup", 1), ("RCP-CUS-FIN", "Custard daifuku finished", "Finished Product", "PRD-CUS", "piece", 1),
          ("RCP-BLK-FIN", "Black sesame daifuku finished", "Finished Product", "PRD-BLK", "piece", 1)]
    F["rm"] = [dict(id=a, name=n, type=t, out=o, u=u, **MS) for a, n, t, o, u, q in rc]
    F["rv"] = [dict(id=a + "-v1", rm=a, ver="v1", q=q, **E) for a, n, t, o, u, q in rc]
    rl = [(0, "GF"), (0, "ST"), (1, "C"), (1, "FILL"), (1, "FRUIT"), (2, "B"), (2, "FILL"), (2, "FRUIT"), (3, "MATCHA"), (3, "MFILL"), (3, "MSK"), (4, "TEA"), (5, "CSK"), (5, "CUS"), (6, "BSK"), (6, "BLK")]
    bu = {x[0]: x[5] for x in mats}
    F["rl"] = [dict(id=f"RL-{i+1:03d}", rv=rc[r][0] + "-v1", type="Component" if x in "CB" else "Material", inp="RCP-SKIN-DEMO" if x in "CB" else "MAT-" + x, q=1,
                    u={"C": "piece", "B": "batch"}.get(x) or bu[x], **A) for i, (r, x) in enumerate(rl)]
    F["lab"] = rows("id name dep cls", [("LAB-PROD", "Baker", "Production", "Direct Production")], **MS)
    F["wage"] = rows("id lab w", [("WAGE-PROD-1", "LAB-PROD", 20)], **E)
    F["sa"] = rows("id name lab drv h u", [("ACT-SKIN", "Mixing", "LAB-PROD", "Recipe batch", .1, "batch"), ("ACT-ASM", "Assembly", "LAB-PROD", "Recipe batch", .05, "batch")], **A)
    F["ram"] = [dict(id=f"RAM-{i+1:03d}", rm=rc[i][0], sa="ACT-SKIN" if i == 0 else "ACT-ASM", q=1, **A) for i in range(5)]
    F["cpool"] = rows("id name type u nc", [("POOL-DAIFUKU", "Daifuku kitchen overhead", "Overhead", "gross piece", 120), ("POOL-NONE", "Explicit no overhead", "No overhead", None, None)], **A)
    F["oc"] = rows("id name dep cls beh drv u amt cp", [("COST-FOH-KIT", "Kitchen rent", "Production", "FOH", "Fixed", "Month", "month", 60, "POOL-DAIFUKU"),
                                                       ("COST-VOH-VAR", "Kitchen consumables", "Production", "VOH", "Variable", "Gross units", "gross piece", .2, "POOL-DAIFUKU"),
                                                       ("COST-OPEX", "Administration", "Admin", "General and Administrative", "Fixed", "Month", "month", 30, None)], rec="Recurring", scen="Base", f=M1, to=M3, **A)
    pr = [("STR", "Strawberry daifuku", "RCP-STR-FIN"), ("STR-BATCH", "Strawberry daifuku (batch-skin test)", "RCP-STR-BATCH"), ("MAT", "Matcha daifuku", "RCP-MAT-FIN"),
          ("TEA", "Tea", "RCP-TEA"), ("CUS", "Custard daifuku", "RCP-CUS-FIN"), ("BLK", "Black sesame daifuku", "RCP-BLK-FIN")]
    F["prd"] = [dict(id="PRD-" + a, name=n, cat="Beverage" if a == "TEA" else "Daifuku", rm=r, u="cup" if a == "TEA" else "piece", meth="Batch", pol="Same-day dispose", y=None,
                     yo=1 if a == "TEA" else .9, cp="POOL-NONE" if a == "TEA" else "POOL-DAIFUKU", pkg="None confirmed" if a == "STR-BATCH" else "Configured", **MS) for a, n, r in pr]
    for p in F["prd"]:
        del p["y"]
    sk = [("STR", "Strawberry single", "piece", 5), ("MAT", "Matcha single", "piece", 4), ("BOX", "Four-piece box", "box", 18), ("TEA", "Tea single", "cup", 3), ("SET", "Strawberry + tea set", "set", 7)]
    ch = lambda a: "CH-WHOLESALE" if a == "BOX" else "CH-RETAIL"
    F["sku"] = [dict(id="SKU-" + a, name=n, u=u, tax="TAX-DEMO-0", pkg="Configured" if a == "BOX" else "None confirmed", **MS) for a, n, u, p in sk]
    F["cprice"] = [dict(id=f"CP-{a}-{'WH' if a == 'BOX' else 'RET'}{suf}", sku="SKU-" + a, chn=ch(a), p=p, basis="Tax Exclusive", tax="TAX-DEMO-0", scen=s, f=M1, to=END, st="Active")
                   for s, suf in (("Base", ""), ("Upside", "-U"), ("Downside", "-D")) for a, n, u, p in sk]
    F["sc"] = [dict(id=f"SC-{i+1:03d}", sku="SKU-" + s, prd="PRD-" + p, q=q, st="Active" if i < 7 else "Inactive") for i, (s, p, q) in enumerate(
        [("STR", "STR", 1), ("MAT", "MAT", 1), ("BOX", "STR", 2), ("BOX", "MAT", 2), ("TEA", "TEA", 1), ("SET", "STR", 1), ("SET", "TEA", 1), ("BOX", "CUS", 1), ("BOX", "BLK", 1)])]
    F["pk"] = rows("id type tgt mat q drv", [("PK-001", "Physical Product", "PRD-STR", "MAT-WRAP", 1, "Sellable production"), ("PK-002", "Physical Product", "PRD-MAT", "MAT-WRAP", 1, "Sellable production"),
                                            ("PK-003", "Selling SKU", "SKU-BOX", "MAT-BOX", 1, "SKU units sold"), ("PK-004", "Physical Product", "PRD-TEA", "MAT-CUP", 1, "Physical units sold"),
                                            ("PK-005", "Physical Product", "PRD-CUS", "MAT-WRAP", 1, "Sellable production"), ("PK-006", "Physical Product", "PRD-BLK", "MAT-WRAP", 1, "Sellable production")], **A)
    F["act"] = rows("id name type", [("ACT-M1", "January market", "Production+Sales"), ("ACT-M2", "February closure", "Fixed-cost carry"),
                                     ("ACT-M3", "March closure", "Fixed-cost carry"), ("ACT-M4", "April market", "Production+Sales")], **A)
    F["pool"] = [dict(id=f"POOL-M{i}", name=f"Month {i} pool", d=d, gran="Month (approximation)", act=f"ACT-M{i}", scen="Base", **A) for i, d in enumerate((M1, M2, M3, M4), 1)]
    sale = lambda i, s, mo, a, q, st="Active": dict(id=i, scen=s, m=D(2026, mo, 1), pool=f"POOL-M{mo}", act=f"ACT-M{mo}", chn=ch(a), cust="CUST-BOX" if a == "BOX" else "CUST-WALKIN", sku="SKU-" + a, rq=q, aq=q, st=st)
    F["sales"] = [sale(f"SP-{s}{i+1:02d}" if s else f"SP-{i+1:03d}", sc, 1, a, q) for sc, s in (("Base", ""), ("Upside", "U"), ("Downside", "D")) for i, (a, q) in enumerate(zip([x[0] for x in sk], (20, 12, 10, 6, 4)))]
    F["sales"] += [sale("SP-M4-01", "Base", 4, "STR", 10, "Inactive"), sale("SP-M4-02", "Base", 4, "MAT", 6, "Inactive")]
    pp = [("001", 1, "STR", 60, 3), ("002", 1, "MAT", 40, 2), ("003", 1, "TEA", 10, .5), ("004", 1, "CUS", 15, .75), ("005", 1, "BLK", 15, .75), ("M4-01", 4, "STR", 20, 1), ("M4-02", 4, "MAT", 12, .75)]
    stt = lambda i: "Active" if i < 3 else "Inactive"
    F["ses"] = [dict(id="SES-" + a, m=D(2026, mo, 1), cp="POOL-NONE" if p == "TEA" else "POOL-DAIFUKU", cnt=1, h=h, **A) for a, mo, p, q, h in pp]
    F["prod"] = [dict(id="PP-" + a, scen="Base", m=D(2026, mo, 1), pool=f"POOL-M{mo}", act=f"ACT-M{mo}", ses="SES-" + a, prd="PRD-" + p, q=q, yo=1 if p == "TEA" else .9, st=stt(i)) for i, (a, mo, p, q, h) in enumerate(pp)]
    sh = lambda i, s, a, mo, p, h, st="Active": dict(id=i, scen=s, m=D(2026, mo, 1), ses="SES-" + a, pool=f"POOL-M{mo}", prd="PRD-" + p, lab="LAB-PROD", e=1, h=h, rep=1, st=st)
    F["shift"] = [sh("SH-" + a, "Base", a, mo, p, h, stt(i)) for i, (a, mo, p, q, h) in enumerate(pp)]
    F["shift"] += [sh(f"SH-{s[0]}0{i+1}", s, *pp[i][:3], pp[i][4]) for s in ("Upside", "Downside") for i in range(3)]
    pu = list(zip("GF ST FILL FRUIT MATCHA MFILL MSK TEA WRAP BOX CUP CUS BLK CSK BSK".split(), (6, 6, 60, 60, 40, 40, 40, 10, 90, 10, 10, 15, 15, 15, 15)))
    buy = lambda i, s, mo, a, q, st="Active": dict(id=i, scen=s, m=D(2026, mo, 1), mat="MAT-" + a, sup="SUP-DEMO", q=q, st=st)
    F["purch"] = [buy(f"PU-{i+1:03d}", "Base", 1, a, q, "Active" if i < 11 else "Inactive") for i, (a, q) in enumerate(pu)]
    F["purch"] += [buy(f"PU-U{i+1:02d}", "Upside", 1, a, q) for i, (a, q) in enumerate(pu[:11])]
    F["purch"] += [buy(f"PU-M4-{i+1:02d}", "Base", 4, a, q, "Inactive") for i, (a, q) in enumerate(zip("GF ST FILL FRUIT MATCHA MFILL MSK WRAP".split(), (2, 2, 20, 20, 12, 12, 12, 30)))]
    F["oxp"] = [dict(id=f"OX-{s}{mo:02d}" if s else f"OX-{mo:03d}", scen=sc, m=D(2026, mo, 1), oc="COST-OPEX", act=f"ACT-M{mo}", type="Confirm Recurring", q=1, fo=fo, **A)
                for sc, s, fo in (("Base", "", None), ("Upside", "U", 20), ("Downside", "D", 50)) for mo in (1, 2, 3)]
    F["asset"] = rows("id scen name cost life", [("AST-001", "Base", "Demo kitchen smallware", 60, 6), ("AST-DN1", "Downside", "Downside contingency equipment", 40, 8)], cat="Equipment", org="New", m=M2, svc=M2, res=0, use=0, dmth="Straight line", **A)
    F["loan"] = rows("id scen name amt rate", [("LN-001", "Base", "DEMO Bank", 120, .12), ("LN-D01", "Downside", "DEMO Bank Downside", 150, .14)], org="New", m=M2, term=13, meth="Equal principal", gr=1, fee=0, ft="Expense Immediately", it="Accrue and pay in month", **A)
    for k in ("price", "rv", "oc"):
        for r in F[k]:
            r["ds"] = "DEMO"
    F["oinv"] = [dict(id="MAT-" + x[0], q=0, v=0, scen="Base") for x in mats]
    F = {k: [{c: mig(v) for c, v in r.items()} for r in rows] for k, rows in F.items()}
    names = {r["id"]: r["name"] for r in F["prd"]}
    for s, r in zip(F["ses"], F["prod"]):
        s["name"] = f"{names[r['prd']]} session {s['m']:%b %Y}"
    # Records that complete the workflow without changing the fixture results.
    F["txc"] = [dict(id="TRC-0001", tgt="TAX-HST13", rate=.14, rec=1, f=D(2028, 1, 1), notes="Illustrative future rate change", **A)]
    F["lab"].append(dict(id="LAB-SALES", name="Sales staff", dep="Operations", cls="Selling", **MS))
    F["wage"].append(dict(id="WAGE-SALES-1", lab="LAB-SALES", w=18, **E))
    F["ovr"] = [dict(a="ASM-MIN-CASH", scen="Downside", v=600)]
    F["icf"] = [dict(id=f"ICF-{i:04d}", scen="Base", m=D(2026, i, 1), name="Illustrative steamer upgrade", amt=-300 if i == 1 else 310, **A) for i in range(1, 3)]
    return F
