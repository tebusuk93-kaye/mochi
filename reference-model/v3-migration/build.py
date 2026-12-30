"""Build the Atelier Mochi V3 DEMO and Production workbooks from one engine."""
import re, sys
from pathlib import Path
from outputs import *
import fixture
from split import split_all

ROOT = Path(__file__).resolve().parent
NAMES = {"DEMO": "Atelier_Mochi_Financial_Model_V3_DEMO_v1.0.xlsx", "PRODUCTION": "Atelier_Mochi_Financial_Model_V3_Production_v1.0.xlsx"}

IDS = [("Assumption", "ASM-", "asm", "Assumption ID"), ("Payment terms", "PT-", "terms", ""), ("Tax treatment", "TAX-", "tax", ""), ("Supplier", "SUP-", "sup", ""),
       ("Sales channel", "CH-", "chn", ""), ("Customer", "CUST-", "cust", ""), ("Material", "MAT-", "mat", ""), ("Supplier price record", "PRC-", "price", ""),
       ("Recipe", "RCP-", "rm", ""), ("Recipe version", "RCP-...-vN", "rv", ""), ("Recipe line", "RL-", "rl", ""), ("Labour role", "LAB-", "lab", ""),
       ("Wage record", "WAGE-", "wage", ""), ("Standard labour activity", "ACT-", "sa", ""), ("Recipe labour map", "RAM-", "ram", ""), ("Cost pool", "POOL-", "cpool", ""),
       ("Operating cost", "COST-", "oc", ""), ("Physical product", "PRD-", "prd", ""), ("Selling SKU", "SKU-", "sku", ""), ("SKU composition line", "SC-", "sc", ""),
       ("Channel price record", "CP-", "cprice", ""), ("Packaging line", "PK-", "pk", ""), ("Activity", "ACT-", "act", ""), ("Supply pool", "POOL-", "pool", ""),
       ("Production session", "SES-", "ses", ""), ("Sales line", "SP-", "sales", ""), ("Production line", "PP-", "prod", ""),
       ("Shift", "SH-", "shift", ""), ("Purchase", "PU-", "purch", ""), ("Material disposal", "DSP-", "disp", ""), ("OPEX plan line", "OX-", "oxp", ""),
       ("Asset", "AST-", "asset", ""), ("Loan", "LN-", "loan", ""), ("Loan schedule line", "LS-", "sched", ""), ("Owner transaction", "OF-", "own", ""), ("Opening account", "OA-", "ob", ""), ("Tax rate change", "TRC-", "txc", ""), ("Tax adjustment", "TA-", "tadj", ""), ("Investment cash flow", "ICF-", "icf", ""), ("Opening balance override", "OBO-", "obo", ""), ("Opening invoice", "OI-", "oic_d", ""), ("Write-off", "WO-", "wo", "")]

GUIDE = [
    ("Colours", "Blue text is an input. Green text is retrieved from another sheet. Black text is calculated on the same sheet."),
    ("IDs and names", "Every record has a permanent ID. Names are labels and can be changed at any time without breaking links."),
    ("Missing and zero", "A blank required input is missing and blocks the outputs. Enter 0 only when zero is the confirmed value."),
    ("Adding records", "Type into any empty row of a DATA sheet. Calculation sheets fill in automatically up to their capacity."),
    ("Removing records", "Set Status to Inactive or clear the row's inputs. Do not delete rows or columns."),
    ("Deactivating a master", "Set Status to Inactive and enter the first month it may no longer be used in Inactive From. Earlier months stay valid. Later use is rejected."),
    ("Scenarios", "Choose the Active Scenario on Assumptions. For each plan, rows tagged with that scenario replace all Base rows; with no such rows the plan inherits Base. Prices, wages and recipe versions override one record at a time. An operating cost can replace one Base cost through Replaces Cost ID."),
    ("Effective dates", "Prices, wages, recipe versions and tax rate changes apply by day. Each transaction uses its own date, else the date of a daily supply pool, else the first of the month. Leave Effective To blank for an open end. Overlapping records for the same item and scenario are rejected."),
    ("Operational keys", "Operational keys are created automatically from the sales and production rows in scope. Up to 800 combinations of month, supply pool and product are supported."),
    ("Shared shifts", "Give a shift a Production Session ID and leave the product blank to share its cost across that session's products in proportion to gross output."),
    ("Products and SKUs", "A physical product is made. A selling SKU is sold and contains up to four physical products."),
    ("Standard and forecast cost", "Standard cost uses list prices, standard labour and normal capacity. Forecast cost uses actual planned purchases, shifts and volumes."),
    ("Shortages", "If approved sales exceed supply in a pool, or materials run short, that month shows NOT READY and the overall model is NOT READY. Adjust the plan; the model never cuts sales or invents purchases."),
    ("Payment timing", "Payment terms settle after a number of months, or after a number of days when Settlement Days is filled in. Advance Payment Months prepays an expense. Deposit Share collects part of a sale early."),
    ("Expense terms and tax", "An operating cost or asset with no Payment Terms ID is paid in the same month, and one with no Tax Treatment ID carries no tax."),
    ("Income tax", "Choose tax on each profitable month, or tax on fiscal year-to-date income after losses carried forward. Enter adjustments on Income Tax Adjustments."),
    ("Loans", "Payment Interval Months sets how often principal and interest are paid; blank means monthly. Term and grace months must be multiples of the interval. Interest accrues every month and is paid on payment months. Use the Custom method, with no interval, for other schedules."),
    ("Opening invoices", "Opening receivables and payables can be entered as one amount on Opening Balances or invoice by invoice on Opening Invoices, but not both for the same account."),
    ("Break-even", "Variable cost is materials, variable overhead, packaging, disposal, variable OPEX and processing fees. Abnormal loss is treated as variable; payroll and fixed overhead are fixed. Break-even is N/A when the contribution margin is not positive."),
    ("Readiness", "A failure in one month blocks that month and any annual total that includes it. Failures that affect the whole model block every month."),
    ("Troubleshooting", "Open Model Checks, follow the link on a failed check and filter its Validation column."),
    ("Capacity", "Each sheet has a fixed number of rows. An entry anywhere below the last row is detected and blocks the outputs."),
    ("Limits", "This is a management forecast. Tax, financing and accounting treatments need review by an accountant before external use."),
]
STEPS = [("Set the forecast period and global assumptions", "asm"), ("Enter payment terms", "terms"), ("Enter tax treatments", "tax"), ("Add suppliers", "sup"),
         ("Add sales channels", "chn"), ("Add customers", "cust"), ("Register materials", "mat"), ("Enter supplier prices", "price"), ("Create recipes", "rm"),
         ("Add recipe versions", "rv"), ("Enter recipe inputs", "rl"), ("Add labour roles", "lab"), ("Enter wages", "wage"), ("Define cost pools", "cpool"),
         ("Enter overhead and operating costs", "oc"), ("Define physical products", "prd"), ("Define selling SKUs", "sku"), ("Fill in SKU contents", "sc"),
         ("Set selling prices", "cprice"), ("Add packaging", "pk"), ("Add activities", "act"), ("Add supply pools", "pool"), ("Add production sessions", "ses"),
         ("Plan sales", "sales"), ("Plan production", "prod"), ("Plan shifts", "shift"), ("Plan purchases", "purch"),
         ("Enter opening balances", "ob"), ("Review checks", "chk"), ("Read the income statement", "pl"), ("Read the cash flow", "cf"), ("Read the balance sheet", "bs")]


def guide(m, key, name, purpose, cols, rows):
    b = B(m, key, name, "GUIDE", purpose, "One " + cols[0][1].lower(), cols[0][1], len(rows))
    b.grp("Guide")
    for k, h, w, *o in cols:
        kind = o[0] if o else "S"
        b._c(k, h, "text", "S" if kind == "link" else kind, w=w, link=kind == "link")
    T = b.done()
    T.rows = [dict(zip([c[0] for c in cols], r)) for r in rows]
    return T


def regression(m):
    R = [("Revenue M1", "{pt.rev#0}", 374), ("COGS M1", "{pt.cogs#0}", 288), ("Gross profit M1", "{pt.gp#0}", 86), ("Net income M1", "{fp.ni#0}", 56),
         ("Cash M1", "{fp.cash#0}", 876), ("Cash M2", "{fp.cash#1}", 1024.8), ("Cash M3", "{fp.cash#2}", 923.6), ("Net income M2", "{fp.ni#1}", -101.2),
         ("Receivables M1", "{fp.ar#0}", 180), ("Manufacturing cost M1", "{mcogs.inc#0}", 281), ("Sold cost M1", "{mcogs.sc#0}", 229.822222), ("Disposal M1", "{mcogs.dc#0}", 41.177778),
         ("Payroll M1", "{mcogs.pay#0}", 110), ("Component cost per unit", 'SUMIF({cc.id},"RCP-SKIN-DEMO-v1",{cc.um})', .15),
         ("Strawberry standard DM", 'SUMIF({ruc.id},"RCP-STR-FIN-v1",{ruc.um})', 1), ("Strawberry standard DL", 'SUMIF({ruc.id},"RCP-STR-FIN-v1",{ruc.ul})', 1.2),
         ("Strawberry forecast UPC", 'SUMIF({fupc.id},"Base|2026-01|POOL-M1|PRD-STR",{fupc.u})', 3.1)]
    b = B(m, "reg", "DEMO Regression", "OUTPUT", "DEMO only. Compares results with the original fixture. It never affects readiness.", "One assertion", "Assertion ID", len(R))
    b.s("id", "Assertion ID", "ID").s("d", "Assertion", w=30).grp("Comparison").s("e", "Expected", "CAD").l("a", "Actual", None, "CAD").c("val", "Status", 'IF(ABS({a}-{e})<=0.01,"PASS","FAIL")', "status")
    b.done().rows = [dict(id=f"REG-{i+1:02d}", d=d, e=e, a="=" + a) for i, (d, a, e) in enumerate(R)]


def model(mode):
    m = Model()
    m.mode = mode
    build_data(m); build_controls(m); build_std(m); build_ops(m); build_fin(m); build_checks(m); build_out(m)
    if mode == "DEMO":
        regression(m)
    F = fixture.demo() if mode == "DEMO" else fixture.common(False)
    for k, rows in F.items():
        T = m.T[k]
        assert len(rows) <= T.cap
        for r in rows:
            assert set(r) <= set(T.col), (k, set(r) - set(T.col))
        T.rows = rows
    prod = {"Currency": "CAD", "Scen": "Base", "Class": "FORECAST", "Costing": "Periodic Weighted Average", "Hor": 36}
    m.T["asm"].rows = [dict(id=a, cat=c, name=lab, typ="date" if u in ("date", "month") else "text" if u == "text" else "number", u=u, v=d if mode == "DEMO" else prod.get(k),
                            st=("DEMO" if mode == "DEMO" else "CONFIRMED" if k in prod else None if kind in ("odate", "oratio") else "TBD")) for a, k, c, lab, u, kind, o, d in ASM]
    if mode == "DEMO":
        for r in m.T["ob"].rows:
            r.setdefault("v", 1000 if r["id"] in ("OA-CASH", "OA-EQUITY") else 0)
    split_all(m)
    # resolve dependencies once
    for T in m.T.values():
        for i in range(T.cap if T.cap <= 60 else 2):
            row = T.rows[i] if i < len(T.rows) else {}
            for c in T.cols:
                v = row.get(c.key)
                if isinstance(v, str) and v.startswith("="):
                    m.sub(T, v[1:], 0 if i else i) if i == 0 else m.sub(T, v[1:], i)
                    for n in re.findall(r"\b((?:Ctl|Scn|Rdy)_\w+)", v):
                        T.deps.add(m.names[n][0])
                elif c.f is not None:
                    m.formula(T, c, i)
        T.deps.discard(T.key)
    body = list(m.T.values())
    order = [t for t in body if t.key in ("asm", "ovr", "cat", "unit", "ctl", "cal", "scn")] + [t for t in body if t.key not in ("asm", "ovr", "cat", "unit", "ctl", "cal", "scn")]
    m.T = {}
    guide(m, "wf", "Start Here", "The order in which to fill in and review the model.", [("n_", "Step", 8), ("t", "Instruction", 50), ("s", "Worksheet", 28, "link")],
          [(i + 1, t, next(x.sheet for x in body if x.key == k)) for i, (t, k) in enumerate(STEPS)])
    guide(m, "ug", "User Guide", "How the model works.", [("t", "Topic", 26), ("g", "Guidance", 110)], [("Version", f"Atelier Mochi Financial Model V3 v1.0 ({mode})")] + GUIDE)
    byk = {t.key: t for t in body}
    down = {t.key: [x.sheet for x in order if t.key in x.deps] for t in order}
    nav = [(t.sheet, t.cls, t.purpose, t.gran, t.pk, t.cap, ", ".join(x.sheet for x in order if x.key in t.deps)) for t in order]
    g = [("Start Here", "GUIDE", "Workflow", "One step", "Step", len(STEPS), ""), ("User Guide", "GUIDE", "Guide", "One topic", "Topic", len(GUIDE) + 1, ""),
         ("Navigation", "GUIDE", "Index", "One worksheet", "Worksheet", len(order) + 4, ""), ("ID Dictionary", "GUIDE", "ID families", "One entity", "Entity", len(IDS), "")]
    guide(m, "nav", "Navigation", "Index of every worksheet.", [("s", "Worksheet", 28, "link"), ("c", "Class", 10), ("p", "Purpose", 60), ("g", "Granularity", 28), ("k", "Key", 26), ("cap", "Capacity", 10), ("u", "Upstream", 60)], g + nav)
    idr = []
    for e, p, k, _ in IDS:
        users = [t.sheet for t in order if t.cls == "DATA" and any(c.dv == "Rng_" + k or (isinstance(c.dv, str) and re.search(rf"Rng_{k}\b", c.dv)) for c in t.cols)]
        idr.append((e, p, byk[k].col["id"].hdr, byk[k].sheet, ", ".join(users) or "Calculation sheets"))
    guide(m, "idd", "ID Dictionary", "Identifier families. IDs are unique within a family and never change.", [("e", "Entity", 26), ("p", "Prefix", 14), ("f", "Field", 26), ("s", "Created On", 28, "link"), ("u", "Referenced On", 70)], idr)
    for t in order:
        m.T[t.key] = t
    m.down = down
    return m


def build(mode, path=None):
    m = model(mode)
    path = path or ROOT / NAMES[mode]
    n = m.write(str(path), f"Atelier Mochi V3 v1.0 {mode}")
    return m, n


if __name__ == "__main__":
    for mode in sys.argv[1:] or NAMES:
        m, n = build(mode)
        print(mode, len(m.T), "sheets", n, "formulas")
