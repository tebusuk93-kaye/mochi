"""Build the Atelier Mochi V3 v1.1 DEMO and Production workbooks from one engine."""
import re, sys
from pathlib import Path
from outputs import *
from core import GROUPS, NAME
import fixture, ids
from layout import classify, group, START

ROOT = Path(__file__).resolve().parent
NAMES = {"DEMO": "Atelier_Mochi_Financial_Model_V3_DEMO_v1.1.xlsx", "PRODUCTION": "Atelier_Mochi_Financial_Model_V3_Production_v1.1.xlsx"}

S1, S2, S3, S4_, S5, S6, S0 = "1. Initial setup", "2. Occasional updates", "3. Recurring planning", "4. Management outputs", "5. Do not edit", "New product to profit", "How the model works"

GUIDE = [
    (S1, "Where to begin", "Fill in Assumptions first, starting with Forecast Start Month. Then add payment terms, tax treatments, suppliers, channels, materials, recipes, labour, products and SKUs in the order on Start Here."),
    (S1, "Opening position", "Enter every account on Opening Balances, using 0 where there is none. Leave derived accounts blank; they come from Opening Inventory, CAPEX Plan and Loan Terms."),
    (S1, "Lists", "Add your own scenarios, departments and categories on Category Master, in any row order."),
    (S2, "Prices and wages", "Do not overwrite history. Enter an Effective To date on the old row of Supplier Price Master, Channel Price Master or Wage History and add a new row with a new ID."),
    (S2, "Recipes", "End the current version on Recipe Version Register, add the next version (for example RCP-GYUHI-v2) and enter its lines on Recipe Composition."),
    (S2, "Terms and tax", "Add a new payment term and point the supplier or channel to it. Use Tax Rate Changes for a dated change in a tax rate."),
    (S2, "Renaming and retiring", "Change a name on its master sheet; every sheet that uses the ID shows the new name. To retire a record, set Status to Inactive and enter the first month it may no longer be used in Inactive From. Earlier months stay valid and later use is rejected."),
    (S3, "Each planning round", "Add activities and supply pools, then sales, production, shifts, purchases and one-off expenses. Choose the scenario on Assumptions and confirm READY on Model Readiness."),
    (S3, "Adding and removing rows", "Type into any empty row. To drop a row, set Status to Inactive or clear its inputs. Sorting an input table is safe. Do not delete rows or columns."),
    (S3, "Empty plans", "A model with no sales, production, shift, purchase or OPEX rows is treated as incomplete. If you truly plan no activity, set Zero-Activity Plan Confirmation on Assumptions. Single empty months inside a filled plan are accepted as months with no activity."),
    (S4_, "Statements", "P&L, Cash Flow and Balance Sheet, monthly and annual. Scenario Summary gives full-horizon totals."),
    (S4_, "Profitability and cash", "SKU, Product, Channel, Activity and Company Profitability explain margins. Funding Analysis and Financial Ratios cover cash and debt."),
    (S5, "Calculation sheets", "Grey tabs calculate automatically. Never type in them. Dropdown Lists and the control sheets in Start & Control with black or green text are also read-only."),
    (S6, "From recipe to profit", "Create the recipe, its version and inputs; add the physical product; add the SKU, its contents, price and packaging; plan sales, production, shifts and purchases. Read the standard cost on Product Profitability and the margin on SKU Profitability. No calculation sheet is needed."),
    (S0, "Colours", "Blue text is an input. Green text is a value fetched directly from another sheet. Black text is calculated, including totals and lookups that combine values from other sheets."),
    (S0, "IDs and names", "Every record has a permanent ID with the prefix shown in ID Dictionary. Pick the ID from the dropdown; the name appears beside it. Two records may share a name, so check the ID when Name Check says SHARED NAME."),
    (S0, "Zero, missing and status", "0 is a confirmed zero. A blank required input is MISSING INPUT. Checks show PASS or FAIL, or NOT EVALUATED when something they depend on is missing. Outputs show NOT READY until their checks pass."),
    (S0, "Scenarios", "Choose the Active Scenario on Assumptions. For each plan, rows tagged with that scenario replace all Base rows; with no such rows the plan inherits Base. Prices, wages and recipe versions override one record at a time. An operating cost can replace one Base cost through Replaces Cost ID."),
    (S0, "Errors in other scenarios", "Only errors in shared records and in records used by the selected scenario block the outputs. Errors in other scenarios stay visible on their sheet, on Scenario Resolution and as a warning on Model Checks."),
    (S0, "Effective dates", "Prices, wages, recipe versions and tax rate changes apply by day. Each transaction uses its own date, else the date of a daily supply pool, else the first of the month. Leave Effective To blank for an open end. Overlapping records for the same item and scenario are rejected."),
    (S0, "Operational keys", "Operational keys are created automatically from the sales and production rows in scope. Up to 800 combinations of month, supply pool and product are supported."),
    (S0, "Shared shifts", "Give a shift a Production Session ID and leave the product blank to share its cost across that session's products in proportion to gross output."),
    (S0, "Products and SKUs", "A physical product is made. A selling SKU is sold and contains up to four physical products. When a SKU has several channel prices, its standard reference price is that of the first Channel ID alphabetically."),
    (S0, "Standard and forecast cost", "Standard cost uses list prices, standard labour and normal capacity. Forecast cost uses actual planned purchases, shifts and volumes."),
    (S0, "Shortages", "If approved sales exceed supply in a pool, or materials run short, that month shows NOT READY and the overall model is NOT READY. Adjust the plan; the model never cuts sales or invents purchases."),
    (S0, "Payment timing", "Payment terms settle after a number of months, or after a number of days when Settlement Days is filled in. Advance Payment Months prepays an expense. Deposit Share collects part of a sale early."),
    (S0, "Expense terms and tax", "An operating cost or asset with no Payment Terms ID is paid in the same month, and one with no Tax Treatment ID carries no tax."),
    (S0, "Income tax", "Choose tax on each profitable month, or tax on fiscal year-to-date income after losses carried forward. Enter adjustments on Income Tax Adjustments."),
    (S0, "Loans", "Payment Interval Months sets how often principal and interest are paid; blank means monthly. Term and grace months must be multiples of the interval. Interest accrues every month and is paid on payment months. Use the Custom method, with no interval, for other schedules."),
    (S0, "Opening invoices", "Opening receivables and payables can be entered as one amount on Opening Balances or invoice by invoice on Opening Invoices, but not both for the same account."),
    (S0, "Break-even", "Variable cost is materials, variable overhead, packaging, disposal, variable OPEX and processing fees. Abnormal loss is treated as variable; payroll and fixed overhead are fixed. Break-even is N/A when the contribution margin is not positive."),
    (S0, "Readiness", "A failure in one month blocks that month and any annual total that includes it. Failures that affect the whole model block every month."),
    (S0, "Troubleshooting", "Open Model Checks, follow the link on a failed check and filter its Validation column."),
    (S0, "Capacity", "Each sheet has a fixed number of rows. Records entered below the last row are counted on Coverage Check and block the outputs."),
    (S0, "Technical columns", "Columns under grey Technical headers hold helper values. Use the outline buttons above the columns to collapse them."),
    (S0, "Limits", "This is a management forecast. Tax, financing and accounting treatments need review by an accountant before external use."),
]
STEPS = [(S1, t, k) for t, k in [("Set the forecast period and global assumptions", "asm"), ("Review scenarios and categories", "cat"), ("Enter payment terms", "terms"), ("Enter tax treatments", "tax"), ("Add suppliers", "sup"),
         ("Add sales channels", "chn"), ("Add customers", "cust"), ("Register materials", "mat"), ("Enter supplier prices", "price"), ("Create recipes", "rm"),
         ("Add recipe versions", "rv"), ("Enter recipe inputs", "rl"), ("Add labour roles", "lab"), ("Enter wages", "wage"), ("Add standard labour tasks", "sa"), ("Map standard tasks to recipes", "ram"), ("Define cost pools", "cpool"),
         ("Enter overhead and operating costs", "oc"), ("Define physical products", "prd"), ("Define selling SKUs", "sku"), ("Fill in SKU contents", "sc"),
         ("Set selling prices", "cprice"), ("Add packaging", "pk"), ("Enter opening stock", "oinv"), ("Enter opening balances", "ob")]]
STEPS += [(S2, t, k) for t, k in [("Update supplier prices with a new dated row", "price"), ("Update selling prices with a new dated row", "cprice"), ("Update wages with a new dated row", "wage"),
          ("Create a new recipe version", "rv"), ("Enter the inputs of the new version", "rl"), ("Change payment terms", "terms"), ("Record a tax rate change", "txc"), ("Change rent and other recurring costs", "oc")]]
STEPS += [(S3, t, k) for t, k in [("Add activities", "act"), ("Add supply pools", "pool"), ("Add production sessions", "ses"),
          ("Plan sales", "sales"), ("Plan production", "prod"), ("Plan shifts", "shift"), ("Plan purchases", "purch"), ("Plan one-off expenses", "oxp"),
          ("Choose the scenario", "asm"), ("Confirm the model is READY", "rdy"), ("Fix any failed check", "chk")]]
STEPS += [(S4_, t, k) for t, k in [("See the headline results", "ssum"), ("Read the income statement", "pl"), ("Read the cash flow", "cf"), ("Read the balance sheet", "bs"),
          ("Review company margins and break-even", "cop"), ("Review cash and funding needs", "fund"), ("Review financial ratios", "rat")]]
STEPS += [(S5, t, k) for t, k in [("Calculation sheets (grey tabs) fill in automatically; do not edit them", "rev"), ("Control and check sheets are read-only", "ctl"), ("Find any sheet and its group", "nav")]]
STEPS += [(S6, t, k) for t, k in [("1. Create the recipe", "rm"), ("2. Add its first version", "rv"), ("3. List the ingredients", "rl"), ("4. Add standard labour", "ram"), ("5. Define the physical product", "prd"),
          ("6. Define the selling SKU", "sku"), ("7. Say what the SKU contains", "sc"), ("8. Set the selling price", "cprice"), ("9. Add packaging if needed", "pk"), ("10. Check the product's standard cost", "prp"),
          ("11. Plan sales", "sales"), ("12. Plan production", "prod"), ("13. Plan shifts", "shift"), ("14. Plan purchases", "purch"), ("15. Read the SKU's profitability", "skp")]]


def guide(m, key, name, purpose, cols, rows):
    b = B(m, key, name, "GUIDE", purpose, "One " + cols[0][1].lower(), cols[0][1], len(rows))
    b.grp("Guide")
    for k, h, w, *o in cols:
        kind = o[0] if o else "S"
        b._c(k, h, "text", "S" if kind == "link" else kind, w=w, link=kind == "link")
    T = b.done()
    T.rows = [dict(zip([c[0] for c in cols], r)) for r in rows]
    T.group = "Start & Control"
    return T


def regression(m):
    R = [("Revenue M1", "{pt.rev#0}", 374), ("COGS M1", "{pt.cogs#0}", 288), ("Gross profit M1", "{pt.gp#0}", 86), ("Net income M1", "{fp.ni#0}", 56),
         ("Cash M1", "{fp.cash#0}", 876), ("Cash M2", "{fp.cash#1}", 1024.8), ("Cash M3", "{fp.cash#2}", 923.6), ("Net income M2", "{fp.ni#1}", -101.2),
         ("Receivables M1", "{fp.ar#0}", 180), ("Manufacturing cost M1", "{mcogs.inc#0}", 281), ("Sold cost M1", "{mcogs.sc#0}", 229.822222), ("Disposal M1", "{mcogs.dc#0}", 41.177778),
         ("Payroll M1", "{mcogs.pay#0}", 110), ("Component cost per unit", 'SUMIF({cc.id},"RCP-GYUHI-v1",{cc.um})', .15),
         ("Strawberry standard DM", 'SUMIF({ruc.id},"RCP-STRAWBERRY-v1",{ruc.um})', 1), ("Strawberry standard DL", 'SUMIF({ruc.id},"RCP-STRAWBERRY-v1",{ruc.ul})', 1.2),
         ("Strawberry forecast UPC", 'SUMIF({fupc.id},"Base|2026-01|SPOOL-20260101|PRD-STRAWBERRY",{fupc.u})', 3.1)]
    b = B(m, "reg", "DEMO Regression", "OUTPUT", "DEMO only. Compares results with the original fixture. It never affects readiness.", "One assertion", "Assertion ID", len(R))
    b.s("id", "Assertion ID", "ID").s("d", "Assertion", w=30).grp("Comparison").s("e", "Expected", "CAD").l("a", "Actual", None, "CAD").c("val", "Status", 'IF(ABS({a}-{e})<=0.01,"PASS","FAIL")', "status")
    b.done().rows = [dict(id=f"REG-{i+1:02d}", d=d, e=e, a="=" + a) for i, (d, a, e) in enumerate(R)]


def dictionary(m, order):
    out = []
    for k, (e, p, cls, ex) in ids.FAM.items():
        users = [t.sheet for t in order if t.cls == "DATA" and any(c.fk and k in c.fk[1] for c in t.cols)]
        conv = ids.CONVENTION[cls].format(p=p)
        uniq = f"Unique on {m.T[k].sheet}, ignoring case. Never change or reuse."
        pre = p
        if k == "rv":
            pre, conv = "RCP-...-vN", "Recipe ID, a hyphen and the version, such as -v1"
            uniq = "Unique on Recipe Version Register and must equal Recipe ID plus version. Never change or reuse."
        if k == "pool":
            conv = "SPOOL-YYYYMMDD: prefix plus the supply date; add a suffix for a second pool that day"
        if cls == ids.FIXED:
            uniq = "Fixed by the model. One row per ID."
        out.append((e, cls, pre, conv, ex, m.T[k].sheet, ", ".join(users) or "None (used by calculation sheets only)", uniq))
    return out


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
                            st=("DEMO" if mode == "DEMO" else "CONFIRMED" if k in prod else None if kind in OPTIONAL else "TBD")) for a, k, c, lab, u, kind, o, d in ASM]
    if mode == "DEMO":
        for r in m.T["ob"].rows:
            if r["srcn"] == "Entered here":
                r.setdefault("v", 1000 if r["id"] in ("OA-CASH", "OA-EQUITY") else 0)
    classify(m)
    for T in m.T.values():
        for i in range(T.cap if T.cap <= 60 else 2):
            row = T.rows[i] if i < len(T.rows) else {}
            for c in T.cols:
                v = row.get(c.key)
                if isinstance(v, str) and v.startswith("="):
                    m.sub(T, v[1:], i)
                    for n in re.findall(NAME, v):
                        T.deps.add(m.names[n][0])
                elif c.f is not None:
                    m.formula(T, c, i)
        T.deps.discard(T.key)
        T.group = group(T)
    body = list(m.T.values())
    byk = {t.key: t for t in body}
    rank = {g: i for i, g in enumerate(GROUPS)}
    first = ("rdy",) + START
    order = sorted(body, key=lambda t: (rank[t.group], first.index(t.key) if t.key in first else 0))
    m.T = {}
    sheet = lambda k: "Navigation" if k == "nav" else byk[k].sheet
    guide(m, "wf", "Start Here", "What to do, and where, at each stage of using the model.", [("sec", "Stage", 24), ("n_", "Step", 8), ("t", "Instruction", 60), ("s", "Worksheet", 28, "link")],
          [(s, i + 1, t, sheet(k)) for i, (s, t, k) in enumerate(STEPS)])
    G_ = [(S0, "Version", f"Atelier Mochi Financial Model V3 v1.1 ({mode})")] + GUIDE
    guide(m, "ug", "User Guide", "How the model works.", [("sec", "Section", 24), ("t", "Topic", 26), ("g", "Guidance", 110)], G_)
    down = {t.key: [x.sheet for x in order if t.key in x.deps] for t in order}
    edit = lambda t: "Edit blue cells" if t.cls == "DATA" else "Read only"
    nav = [(t.group, t.sheet, edit(t), t.cls, t.purpose, t.gran, t.pk, t.cap, ", ".join(x.sheet for x in order if x.key in t.deps)) for t in order]
    idr = dictionary(type("M", (), {"T": byk}), order)
    g = [("Start & Control", s, "Read only", "GUIDE", p, gr, k, n, "") for s, p, gr, k, n in (("Start Here", "Workflow", "One step", "Step", len(STEPS)), ("User Guide", "Guide", "One topic", "Topic", len(G_)),
         ("Navigation", "Index", "One worksheet", "Worksheet", len(order) + 4), ("ID Dictionary", "ID families", "One entity", "Entity", len(idr)))]
    guide(m, "nav", "Navigation", "Index of every worksheet, grouped like the coloured tabs.", [("grp", "Group", 20), ("s", "Worksheet", 28, "link"), ("e", "Access", 15), ("c", "Class", 10), ("p", "Purpose", 60), ("g", "Granularity", 28), ("k", "Key", 26), ("cap", "Capacity", 10), ("u", "Upstream", 60)], g + nav)
    guide(m, "idd", "ID Dictionary", "Identifier families. IDs are unique within a family and never change.", [("e", "Entity", 24), ("c", "ID Class", 16), ("p", "Prefix", 12), ("cv", "Convention", 44), ("x", "Example", 24), ("s", "Master Sheet", 26, "link"), ("u", "Referencing Sheets", 60), ("q", "Uniqueness", 44)], idr)
    for t in order:
        m.T[t.key] = t
    m.down = down
    return m


def build(mode, path=None):
    m = model(mode)
    path = path or ROOT / NAMES[mode]
    n = m.write(str(path), f"Atelier Mochi V3 v1.1 {mode}")
    return m, n


if __name__ == "__main__":
    for mode in sys.argv[1:] or NAMES:
        m, n = build(mode)
        print(mode, len(m.T), "sheets", n, "formulas")
