"""Generate the V3 migration documentation from the built model and recorded test results."""
import csv, hashlib, json, re
from collections import Counter
from build import *
import mapping, audit
from split import X, args, close

OUT = ROOT / "docs"
m = model("DEMO")
S = {t.sheet: t for t in m.T.values()}
NUM = json.loads((ROOT / "results_numerical.json").read_text())
STR = json.loads((ROOT / "results_structural.json").read_text())
ENGINE = "LibreOffice Calc 24.2.7.2 (headless, forced full recalculation on load)"


def tbl(h, rows):
    f = lambda v: str(v).replace("|", "/").replace("\n", " ")
    return "\n".join(["| " + " | ".join(h) + " |", "|" + "---|" * len(h)] + ["| " + " | ".join(f(v) for v in r) + " |" for r in rows]) + "\n"


def up(t):
    return ", ".join(x.sheet for x in m.T.values() if x.key in t.deps) or "-"


def down(t):
    return ", ".join(m.down.get(t.key, [])) or "-"


def w(name, text):
    (OUT / name).write_text(text.strip() + "\n")


def csvw(name, h, rows):
    with open(OUT / name, "w", newline="") as f:
        c = csv.writer(f); c.writerow(h); c.writerows(rows)


# ---------------------------------------------------------------- migration register
AUD, ERR = audit.build(m)
assert not ERR, ERR
REG = []
for v2, table, f, tg, st, note in AUD:
    if not tg:
        REG.append([v2, table, f, "-", "-", "-", "-", "-", "-", st, note]); continue
    ts = list(dict.fromkeys(k for k, _ in tg))
    j = lambda fn: "; ".join(fn(m.T[k]) for k in ts)
    REG.append([v2, table, f, j(lambda t: t.sheet), " + ".join(x for _, x in tg), j(lambda t: t.gran), j(lambda t: t.pk), j(up), j(down), st, note])
mapped = {k for r in AUD for k, _ in r[3]}
for t in m.T.values():
    if t.key not in mapped:
        REG.append(["(none)", "(none)", "(none)", t.sheet, "(all columns)", t.gran, t.pk, up(t), down(t), "NEW", ""])

FIXES = """
## Restored and added functionality

| Area | What V3 now supports | Basis | Test |
|---|---|---|---|
| Operational keys | Keys are derived from the union of in-scope production and sales demand, after scenario inheritance. Demand without supply gets a key. | Layout v2 ID dictionary rule 3; S2-D | N36, N37 |
| Overflow | Entries on any row below a DATA table, down to row 1,048,576, are detected. | Spec 2.7 | N09 |
| Daily dates | Prices, wages, recipe versions and tax changes apply by day. Sales, production, shifts, purchases, OPEX and CAPEX accept a date. | V2 19A and 20 compared dates; spec 3 | N38, N45 |
| Settlement in days | Payment terms can settle a number of days after the transaction date. | D-119; spec 07 | N38, N45 |
| Payroll and expenses | Payroll lag with a per-shift override, expense payment terms, prepayments, and accrued payroll and expenses. | Spec 06 and 27E | N39 |
| Deposits | Customer deposits are held as deferred revenue. | Spec 07 and 27E | N39 |
| Opening invoices and write-offs | Invoice-level opening receivables and payables; receivable write-offs. | Spec 16 and 27B-D | N45 |
| Tax | Tax on OPEX, overhead and CAPEX; dated rate changes; registration status; fiscal-year income tax with adjustments, loss carryforward and a usage limit. The V2 monthly basis remains available. | Spec 06, 07, 14, 28; V2 28 | N38-N41 |
| Financing | Interest timing, scheduled interest, opening accrued interest, payment intervals, and both fee treatments. | Spec 15, 16, 26; D-112; V2 15F fields | N34, N42, N45 |
| Investment analysis | Payback, NPV and IRR on entered incremental cash flows. | Spec 34 | N44 |
| Standard overhead | Session and hour-based variable overhead at normal drivers, and manufacturing depreciation. | D-117 | N43 |
| Per-version labour | Standard labour can be mapped to one recipe version. | V2 keyed labour to each recipe header | N43 |
| Scenario overrides | One operating cost, including overhead, can replace one Base cost. Opening inventory and opening balances vary by scenario. Supply pools accept a scenario. | D-109; V2 08 and 16 | N36, N43 |
| Processing fees | Fee base gross or net of tax; fees paid in the month or deducted at settlement. | Spec 27C | N39 |
| Shared costs | Shared fixed costs can be allocated by revenue or left unallocated, shown explicitly. | Spec 32 | N44 |
| Readiness | Each month is gated on its own failures. Overall readiness fails on any critical failure. | V2 36 Monthly FS Readiness | N36 |
| Restored fields | Data Type, Data Status on prices, recipes and costs, Depreciation Method, opening As-Of Month and Status, Opening Gross and Opening Accumulated Depreciation, Interest Paid, Settlement Status, Receipt Unit Cost, Replaced Recurring OPEX, Bridge Sale Packaging, FOH in sold cost, reference channel price, company profitability columns, ratio numerators and denominators, Debt Maturity Completeness, Maturity Exposure, monthly sell-through, check Tolerance, direct-cost reconciliation. | V2 fields | N01, N42, N44, N45 |

## Corrections required for V3

| Item | Implementation |
|---|---|
| (a) Dropdowns | Every ID dropdown is a defined name bound to a table column, for example `Rng_mat = tblIngredientsMaster[Material ID]`. The full column is offered, so IDs after blank rows remain available. Masters hold no compacted lists. Category dropdowns select one contiguous block of Category Master. |
| (b) Historical references | Materials, recipes, labour roles, products and SKUs carry Status, Inactive From and a calculated Available for New Selection. Use before Inactive From is valid and labelled HISTORICAL. Use on or after it is rejected. An Inactive record with no date stays valid for existing references. |
| (c) Coverage | Coverage Check compares each in-scope record with its calculation row on ID, scenario, month, supply pool and entity. Every sales and production row must reach a derived operational key with the same month, pool and product. |
| (d) Failure propagation | Every critical DATA and CALC failure feeds Model Checks and the readiness gates. A failure in one month blocks that month and any annual total containing it. Failures with no month in the horizon, and global failures, block every month. Any critical failure makes overall readiness NOT READY. Fixture assertions sit on the DEMO-only DEMO Regression sheet. Months without sales are valid. |

## Defect fixes carried forward from V2

| Source | Defect | V3 treatment |
|---|---|---|
| v1.5.4 #1 | April fixture check inside readiness; INVALID not detected alongside FAIL | Fixture assertions are outside readiness. Every non-OK status raises a failure flag, and a non-numeric check result counts as a failure. |
| v1.5.4 #2 | Fixture shift hours altered; multi-month rows active in the baseline | Shifts are 3 and 2 hours (payroll 110). April and four-flavour rows are inactive seeds. |
| v1.5.4 #3 | Production accepted missing burden, yield, tax and minimum cash, and required active sales | All are required and must be confirmed. Blank differs from 0. A forecast with no sales can be READY. |
| v1.5.4 #4 | Formula colours | Colours are assigned by cell role and audited in the exported file. |
| v1.5.3 | Monthly COGS reconciliation and totals past the horizon | Reconciliation runs in every month. Totals and closing balances stop at the last month in the horizon. |
| V2 | Stale capacity inputs and calculation windows shorter than their inputs | Capacity is fixed once in the generator and every path uses it. |
| V2 | N() turned missing inputs into 0 | Required inputs are validated before use. |
| V2 | Inactive demo rows left in Production; PU-012 to PU-015 active in the fixture | Production has no records. Those purchases are inactive in the baseline. |

## Design decisions

- Effective dates for prices, wages, recipe versions and tax changes apply by day, inclusive. A transaction uses its own date, else the date of a daily supply pool, else the first of the month. Overlaps for the same item and scenario are rejected.
- Selection Code is the row number for a Base record and 1,000 times the row number for a scenario override, so one SUMIFS finds the applicable record and gives the override priority.
- For each plan family, active rows of the selected scenario replace the whole Base plan. An operating cost tagged with a non-Base scenario is added to the Base costs, or replaces the Base cost named in Replaces Cost ID during its window.
- Packaging stage is derived from the consumption driver. This keeps PK-004 (a cup consumed per physical unit sold).
- Each product belongs to one cost pool, held on the product.
- Payment Terms Master replaces separate lag overrides. Global sales and purchase tax rates moved to Tax Treatment Master.
- Recurring costs have explicit start and end months. The fixture costs run January to March.
- V2 loan LN-001 (12 months, interest only then principal) is expressed as a 13-month term with one grace month, which repays 10 per month from March.
- Fixed overhead rate is cost divided by the greater of normal capacity and actual driver. Shared payroll is allocated by gross output.
- On the fiscal-year basis, income tax accrues on year-to-date taxable income after losses, and reverses within the year when later losses arise. DEMO uses this basis at a 0% rate.
- Columns headed "(retrieved)" bring a value from another sheet so that the calculation to their right is local. Analysis Base Calc holds the composite amounts shown on the output sheets.
- INDEX/MATCH replaces XLOOKUP because the test engine does not support XLOOKUP.
"""


def register():
    csvw("v3-migration-register.csv", ["V2 sheet", "V2 logical table", "Original field/calc", "V3 sheet", "New field/calc", "Granularity", "Key", "Upstream", "Downstream", "Status", "Audit note"], REG)
    c = Counter(t.cls for t in m.T.values())
    txt = f"""# V3 Worksheet and Migration Register

The DEMO workbook has {len(m.T)} sheets ({', '.join(f'{v} {k}' for k, v in c.items())}). Production has the same sheets except DEMO Regression. No sheet is hidden.

The mapping was drafted and committed before implementation (`mapping_register_pre_implementation.csv`). The audit in `audit.py` then reviewed every RETIRED and CONSOLIDATED row, separated fields that a semicolon in a reason had merged, split grouped fields and added V2 fields that were missing. Each V2 field now has one row, and every target is checked against the built workbook. The field-level register has {len(REG)} rows ({', '.join(f'{v} {k}' for k, v in Counter(r[9] for r in REG).most_common())}) and is in `v3-migration-register.csv`.
{FIXES}
## Worksheet register

"""
    txt += tbl(["#", "Worksheet", "Class", "Purpose", "Granularity", "Key", "Rows", "Upstream", "Downstream"],
               [(i, t.sheet, t.cls, t.purpose, t.gran, t.pk, t.cap, up(t), down(t)) for i, t in enumerate(m.T.values(), 1)])
    txt += "\n## Migration summary by V2 logical table\n\n"
    grp = {}
    for r in AUD:
        grp.setdefault((r[0], r[1]), []).append(r)
    txt += tbl(["V2 sheet", "V2 logical table", "V3 sheets", "Fields", "Status"], [(a, b, ", ".join(dict.fromkeys(m.T[k].sheet for r in g for k, _ in r[3])) or "-", len(g), ", ".join(f"{v} {k}" for k, v in Counter(r[4] for r in g).items())) for (a, b), g in grp.items()])
    txt += "\n## Consolidated fields\n\n" + tbl(["V2 sheet", "V2 table", "V2 field", "V3 sheet", "V3 field", "Note"], [(r[0], r[1], r[2], r[3], r[4], r[10]) for r in REG if r[9] == "CONSOLIDATED"])
    txt += "\n## Retired V2 fields\n\n" + tbl(["V2 sheet", "V2 table", "Field", "Reason"], [(r[0], r[1], r[2], r[10]) for r in REG if r[9] == "RETIRED"])
    w("v3-worksheet-and-migration-register.md", txt)


NEWIDS = {"ASM-ENTITY", "ASM-ANALYSIS-FROM", "ASM-ANALYSIS-TO", "OA-PAR", "OA-ITAX", "ASM-TAX-REG", "ASM-TAX-METHOD", "ASM-TAX-LOSS-OPEN", "ASM-TAX-LOSS-LIMIT",
          "ASM-PAYROLL-LAG", "ASM-ALLOC", "ASM-DISCOUNT", "OA-PREP", "OA-ACCPAY", "OA-ACCEXP", "OA-DEFREV", "OA-ACCINT"}
V2KEYS = [("OK-001", "Base", 1, "M1", "STR"), ("OK-002", "Base", 1, "M1", "MAT"), ("OK-003", "Base", 1, "M1", "TEA"), ("OK-008", "Base", 1, "M1", "CUS"), ("OK-009", "Base", 1, "M1", "BLK"),
          ("OK-004", "Base", 2, "M2", "STR"), ("OK-005", "Base", 2, "M2", "MAT"), ("OK-006", "Base", 2, "M2", "TEA"), ("OK-007", "Base", 3, "M3", "STR"),
          ("OK-M4-01", "Base", 4, "M4", "STR"), ("OK-M4-02", "Base", 4, "M4", "MAT")] + [(f"OK-{s[0]}0{i}", s, 1, "M1", q) for s in ("Upside", "Downside") for i, q in enumerate(("STR", "MAT", "TEA"), 1)]


def ids():
    rows = [(r["e"], r["p"], r["f"], r["s"], r["u"]) for r in m.T["idd"].rows]
    F = fixture.demo()
    new = {"terms": "NEW", "rv": "NEW (derived from V2 Recipe ID)"}
    mp = []
    for e, p, k, _ in IDS:
        for r in (m.T[k].rows):
            v = r["id"]
            st = new.get(k, "NEW" if v in NEWIDS else "RETAINED")
            mp.append((e, "" if st != "RETAINED" else v, v, m.T[k].sheet, st))
    for i, (p, c) in enumerate((("PRD-STR", "POOL-DAIFUKU"), ("PRD-STR-BATCH", "POOL-DAIFUKU"), ("PRD-MAT", "POOL-DAIFUKU"), ("PRD-TEA", "POOL-NONE")), 1):
        mp.append(("Product cost pool map", f"PCM-{i:03d}", f"{p} Cost Pool ID = {c}", "Physical Product Master", "RETIRED"))
    for a in ("ASM-007", "ASM-008", "ASM-009", "ASM-010", "ASM-012"):
        mp.append(("Assumption", a, "Coverage Check capacity", "Coverage Check", "RETIRED"))
    for a in ("ASM-TAX-SALES", "ASM-TAX-PURCH", "ASM-TAX-PURCH-REC"):
        mp.append(("Assumption", a, "TAX-DEMO-0", "Tax Treatment Master", "RETIRED"))
    mp += [("Assumption", "ASM-BUILD-MODE", "CTL-MODE", "Resolved Assumptions", "RETIRED"), ("Assumption", "ASM-BURDEN-CONFIRM", "ASM-005 Status", "Assumptions", "RETIRED"),
           ("Assumption", "ASM-YIELD-CONFIRM", "ASM-006 Status", "Assumptions", "RETIRED")]
    mp += [("Operational key", a, f"{s}|2026-{mo:02d}|POOL-{pl}|PRD-{q}", "Product Quantity Calc", "DERIVED") for a, s, mo, pl, q in V2KEYS]
    csvw("v3-id-mapping.csv", ["Entity", "V2 ID", "V3 ID or replacement", "V3 sheet", "Status"], mp)
    c = Counter(r[4] for r in mp)
    w("v3-id-dictionary.md", f"""# V3 ID Dictionary

## Rules

- An ID is permanent and unique within its family. Names are labels only.
- References and composite keys use IDs. No key combines a name with an ID.
- Do not reuse an ID. Deactivate a master instead of deleting it.
- ACT- is used by both activities and standard labour activities, and POOL- by both cost pools and supply pools. These V2 IDs were kept. The families live on separate sheets and no field accepts both.

## Families

{tbl(["Entity", "Prefix", "Field", "Created on", "Referenced on"], rows)}
## Composite keys

| Key | Form | Used on |
|---|---|---|
| Operational Key ID | Scenario, YYYY-MM, Supply Pool ID, Physical Product ID | Product Quantity Calc, Forecast UPC, Product COGS Calc |
| Operational grain | month index, Supply Pool ID, Physical Product ID | Product Quantity Calc |
| Price key | Material ID + Supplier ID, or Selling SKU ID + Channel ID | Price applicability and channel price sheets |
| Inventory grain | material row + month index | Inventory Calc |
| Labour allocation key | month index + session, pool or product ID | Payroll Calc |

## V2 to V3 mapping

No retained V2 ID was renamed. V2 operational key IDs are replaced by derived IDs, which exist only when a sales or production row uses that combination. {', '.join(f'{k}: {v}' for k, v in c.items())}. The full list is in `v3-id-mapping.csv`.

{tbl(["V2 ID", "V3 replacement", "Sheet"], [(r[1], r[2], r[3]) for r in mp if r[4] == "RETIRED"])}""")


def capacity():
    def paths(k):
        out = []
        for t in m.T.values():
            if t.src == k or (t.src in m.T and m.T[t.src].src == k) or (k == "opk" and t.key in ("qty", "fupc", "pcogs")) or (k == "sales" and t.key == "scogs"):
                out.append(f"{t.sheet} ({t.cap})")
        return ", ".join(out) or "Read directly over the full range"
    rows = []
    for k, (a, b, why) in CAP.items():
        name = {"slots": "Product types per SKU", "months": "Forecast months", "opk": "Derived operational keys"}.get(k) or m.T[k].sheet
        p = {"slots": "Sales Quantity Expansion (3200), Sales COGS Calc (3200)", "months": "All monthly sheets (36) and entity x month sheets"}.get(k) or paths(k)
        rows.append((name, b or "-", a, why, p))
    w("v3-capacity-register.md", f"""# V3 Capacity Register

Each capacity is defined once in `data_sheets.py`. DATA and CALC sheets use the same number, and every formula range covers it. V2 listed larger DATA reserve targets (for example 5,000 sales rows) that its calculations could not process. V3 keeps the V2 calculation capacities.

Capacity on DATA sheets counts rows in all scenarios, including inactive rows. The 800 derived operational keys count only the selected scenario. An entry on any row below a table, or more than 800 derived keys, raises CAPACITY EXCEEDED and blocks the outputs.

{tbl(["Item", "V2", "V3", "Basis", "Calculation paths"], rows)}
To raise a capacity, change `CAP` in `data_sheets.py`, rebuild and rerun the tests. Selection codes require fewer than 1,000 price, wage, recipe version and channel price rows.
""")


def guide_doc():
    steps = "\n".join(f"{i}. {s} (`{m.T[k].sheet}`)" for i, (s, k) in enumerate(STEPS, 1))
    g = "\n".join(f"- **{a}.** {b}" for a, b in GUIDE)
    ch = {"entity": ["Corporate", "Pass-through"], "basis": BASIS, **ENUMS}
    asm = tbl(["Assumption", "What to enter"], [(a[3], (f"Prefilled: {r['v']}" if r["v"] is not None else "Optional" if a[5] in ("odate", "oratio") else "Required") + (": " + " or ".join(ch[a[5]]) if a[5] in ch else "")) for a, r in zip(ASM, model("PRODUCTION").T["asm"].rows)])
    w("v3-business-owner-input-guide.md", f"""# Business Owner Input Guide

Use the Production workbook for your own plan. The DEMO workbook is an example with invented figures.

## Getting started

Open the workbook in a spreadsheet application that recalculates formulas. The files include the results of the last recalculation, and Excel recalculates them on opening. Production starts as NOT READY and stays that way until the required inputs are complete.

{steps}

## How the model works

{g}

## Assumptions

Enter a value and set its Status to CONFIRMED or ESTIMATED. TBD blocks the outputs. ESTIMATED raises a warning.

{asm}
## Practical notes

- **Opening balances.** Enter every account, using 0 where there is none. Assets must equal liabilities plus equity. For receivables, payables, accruals, prepayments, deferred revenue and taxes, give the forecast month number in which they settle. Inventory, existing assets, existing debt and accrued interest come from their own sheets. Use Opening Balance Overrides to change an amount in one scenario.
- **Units.** Units with the same base convert automatically, such as kg to g. When you buy by the bag or case, fill in Base Units per Package.
- **New recipe version.** End the old version the day before the new one starts, then add the new version and its lines. To give the new version its own labour, fill in Recipe Version ID on Recipe Labour Mapping. If production in one month spans both versions, use separate supply pools.
- **Packaging.** Choose Configured when packaging lines exist and None confirmed when there are none.
- **Overhead.** Give each overhead pool a normal monthly capacity, plus normal sessions and kitchen hours if costs depend on them. Use a No overhead pool for products that carry none. Fixed overhead continues in months without production until its end date.
- **Existing assets.** Enter the remaining useful life and the depreciation already taken.
- **Loans.** The term includes grace months. For Custom loans, list repayments that add up to the principal; Scheduled Interest is optional. Interest Timing controls when accrued interest is paid. To start repayments later, add grace months.
- **Replacing a cost in one scenario.** Add the scenario's cost and name the Base cost in Replaces Cost ID. An amount of 0 removes it. Keep the same classification and recurrence.
- **Processing fees.** Choose whether fees apply before or after tax and whether they are deducted at settlement.
- **Write-offs.** Enter expected bad debts on Receivable Write-offs, with the month in which the amount would otherwise have been collected.
- **Investment analysis.** Enter incremental cash flows and a discount rate. This does not change the statements.
- **Order-based fees and packaging.** Enter Order Count on the sales line.
- **Shortening the forecast.** Deactivate plan rows that fall outside the new period.
- **Categories.** Keep each category together on Category Master. Keep the name Base.
- **Sorting.** You may sort DATA sheets other than Assumptions, Opening Balances and Category Master. Do not sort calculation or output sheets.
- **Profitability period.** Set the analysis months on Assumptions.
""")


def fmt(v):
    return f"{v:,.4f}".rstrip("0").rstrip(".") if isinstance(v, float) else str(v)


def report():
    nc, sc = Counter(r["status"] for r in NUM), Counter(r["status"] for r in STR["tests"])
    nchk = sum(len(r["checks"]) for r in NUM)
    line = lambda c: f"{c['PASS']} PASS, {c['FAIL']} FAIL, 0 NOT EVALUATED"
    sha = "\n".join(f"- `{n}`: `{hashlib.sha256((ROOT / n).read_bytes()).hexdigest()}`" for n in NAMES.values())
    by = {r["id"]: r for r in NUM}
    txt = f"""# V3 Regression Test Report

Workbook version: V3 v1.0. Tested files (SHA-256):

{sha}

| Suite | Engine | Result |
|---|---|---|
| Numerical | {ENGINE} | {line(nc)} ({nchk} assertions) |
| Structural | Python inspection of the exported XLSX XML | {line(sc)} |
| Microsoft Excel recalculation | Not available | NOT EVALUATED |
| Interactive dropdown and sorting behaviour in a spreadsheet UI | Not run | NOT EVALUATED |

Each numerical case starts from the exported workbook, changes input cells in a copy and recalculates the whole workbook. Money tolerance is 0.01. The DEMO baseline is the restored original fixture. The four-flavour (N07) and multi-month (N13) cases are separate mutations. Sorting was simulated by reordering input rows.

## Recalculation and performance

| Case | Seconds | Peak memory (MB) |
|---|---:|---:|
| DEMO baseline | {by['N01'].get('seconds')} | {by['N01'].get('peak_mb')} |
| Production template | {by['P01'].get('seconds')} | {by['P01'].get('peak_mb')} |
| Full capacity (N08) | {by['N08'].get('seconds')} | {by['N08'].get('peak_mb')} |

Times include loading, full recalculation and saving. Two cases ran in parallel on a 4-core Linux machine.

## Structural tests

""" + tbl(["ID", "Workbook", "Test", "Result", "Detail"], [(r["id"], "DEMO" if "DEMO" in r["workbook"] else "Production", r["desc"], r["status"], r["detail"]) for r in STR["tests"]])
    txt += f"\n{STR['split']} calculation columns were separated into retrieval and local calculation columns, or reclassified as pure retrievals. This includes the earlier 178 and columns added since. Composite amounts for the output sheets are now calculated on Analysis Base Calc. {len(STR['mixed'])} mixed calculation columns remain. The {len(exceptions())} validation columns that still read other sheets are justified one by one in `v3-known-limitations.md`.\n\nCached results were taken from a full recalculation of each workbook. The formulas were hashed before and after caching and are identical.\n"
    txt += "\n## Numerical tests\n\n" + tbl(["ID", "Area", "Case", "Assertions", "Seconds", "Result"], [(r["id"], r["group"], r["desc"], len(r["checks"]), r.get("seconds", ""), r["status"]) for r in NUM])
    txt += "\n## Assertions\n"
    for r in NUM:
        txt += f"\n### {r['id']} {r['desc']}\n\n" + tbl(["Check", "Expected", "Actual", "Result"], [(c["check"], fmt(c["expected"]), fmt(c["actual"]), "PASS" if c["ok"] else "FAIL") for c in r["checks"]])
    w("v3-regression-test-report.md", txt)


def ext_checks(f, here):
    """Messages of the checks in a validation chain whose condition reads another sheet."""
    out = []
    for g in re.finditer(r"IF\(", f):
        if f[max(0, g.start() - 1):g.start()].isalpha():
            continue
        a = args(f[g.end():close(f, g.end() - 1)])
        if len(a) == 3 and re.fullmatch(r'"[A-Z][A-Z ,/&-]+"', a[1]) and any(x[1] != here for x in X.finditer(a[0])):
            out.append(a[1].strip('"'))
    return list(dict.fromkeys(out))


def exceptions():
    """Validation columns that still read another sheet, each with its reason."""
    out = []
    for t in m.T.values():
        for c in t.cols:
            if c.key not in ("val", "bad") or c.kind != "C":
                continue
            f = c.f(0) if callable(c.f) else c.f
            if f is None:
                f = " ".join(str(r.get(c.key, "")) for r in t.rows)
            src = sorted({g[1] or m.names[g[3]][0] for g in X.finditer(f)} - {t.key})
            if not src:
                continue
            names = ", ".join(m.T[k].sheet for k in src)
            chk = ", ".join(ext_checks(f, t.key))
            if t.key == "ctl":
                why = "Checks that the scenario exists and compares each assumption's status with the build mode. Each row has its own rule, so one shared column cannot hold them."
            elif t.key == "mr":
                why = "Shows N/A for months after the horizon. The status is a label; outputs read the local readiness flags."
            elif t.cls == "OUTPUT":
                why = "Labels the row with the readiness gate. Nothing is calculated from this label."
            elif t.cls == "DATA":
                why = f"Input checks that need another sheet: {chk}. Keeping them in the Validation column leaves the DATA sheet free of helper columns."
            elif chk:
                why = f"Status checks that need another sheet: {chk}. The column returns only a status."
            else:
                why = "Single failure flag on a long entity x month sheet. It combines upstream flags and validity limits and returns only 0 or 1."
            out.append((t.sheet, c.hdr, names, why))
    return out


def limits():
    ex = exceptions()
    L = [
        ("Verification", "The workbooks were recalculated in LibreOffice Calc 24.2.7.2 only. Before relying on the model, open DEMO in Excel and confirm that DEMO Regression passes and Model Readiness is READY.", "V2 v1.5.4 limitation 1: no Microsoft Excel available."),
                ("Verification", "Dropdowns and sorting were not exercised through a user interface.", "Structural test S09 inspects dropdown definitions and N03 simulates sorting by reordering rows. V2 v1.5.4 likewise left Excel-only checks unevaluated."),
        ("Verification", "Several spec section 12.2 mutations were combined in one case where their effects can be separated.", "Departure from the isolated-mutation preference in spec 12.1. The exact spec 12.3 mutations run separately (N25-N29), and each combined effect has its own expected and actual result."),
        ("Scope", "One scenario is calculated at a time.", "D-109-REV defers simultaneous comparison to the web application."),
        ("Scope", "Finished goods and components are not carried between periods. Unsold output is disposed of in the same supply pool. Monthly pools do not prove daily feasibility.", "D-002 (same-day daifuku); D-110 (component inventory off); decision log Stage 3 residual defers carry-forward for storable products; I-007. V2 had no carry-forward."),
        ("Scope", "Components may contain materials only.", "Spec 03: initial nesting is components feeding finished products, deeper only by approved extension. V2 had one level."),
        ("Scope", "A SKU holds at most four products.", "V2 check S2-COV-COMP limits composition to four slots per SKU. The V3 mandate requires at least four."),
        ("Scope", "Recurring cost windows, sessions, depreciation, asset disposal, loans, owner financing, material disposal, tax adjustments, write-offs and deactivation work in whole months. Deposits, prepayments and payroll lags are in whole months. Material inventory is costed and checked by month.", "D-119 and spec 3 make monthly statements authoritative and allow a documented monthly convention. V2 planned every schedule by month. T-016 sets monthly depreciation and D-102 monthly inventory costing."),
        ("Scope", "All production in one operational key must use one recipe version, and a finished recipe cannot switch component version between its first and last production date in a month. Use separate supply pools or align the change with a month boundary.", "V2 22 held one recipe per operational key and planned production by month. D-102 costs materials by month."),
        ("Scope", "Deposits and prepayments dated before the forecast start are rejected; enter them as opening deferred revenue or prepaid expenses. Advance terms do not apply to sales, purchases or CAPEX. CAPEX cost and its recoverable tax are separate payables.", "Spec 16 puts balances at the start in opening balances. Customer advances use Deposit Share (spec 27E). V2 had no advance terms. Spec 25 separates acquisition cost from recoverable tax."),
        ("Scope", "There is no tax depreciation schedule and no separate remittance calendar. Enter tax depreciation differences on Income Tax Adjustments. Each tax type has one payment lag. On the fiscal-year basis, months before the forecast start count as zero and the current month's rate applies to year-to-date income.", "Spec 28 provides tax adjustments and forbids invented tax assumptions. V2 used one lag per tax type and had no fiscal-year or tax depreciation schedule."),
        ("Scope", "Depreciation is straight line only.", "T-016 and spec 25 define monthly straight line. V2 supported only straight line."),
        ("Scope", "Financing fees are expensed or amortized; there is no Other treatment. A first repayment date is expressed through grace months or a Custom schedule. Loan intervals must divide the term and grace months.", "D-112 and T-017 ask for expense or deferred-cost treatment and leave the policy open; V2 calculated only immediate expensing. Spec 15 and 26 provide the Custom method for other schedules."),
        ("Scope", "There is no dashboard. Investment analysis covers one case at a time.", "S5B-SCOPE excludes a dashboard. Spec 34 makes investment analysis optional."),
        ("Scope", "The model is forecast only. The actuals and cutoff in spec 3 and T-014, and the generic other asset and liability accounts in spec 16, are not modelled.", "V2 v1.5.4 had neither. The V3 mandate adopts the Stage 5B scope (S5B-SCOPE)."),
        ("Scope", "Session and hour-based variable overhead needs normal monthly drivers on the cost pool before it enters standard cost.", "D-117 requires normal-capacity drivers for standard cost."),
        ("Scope", "Each Base operating cost takes one replacement per scenario, and the replacement must have the same classification and recurrence. A mixed cost is entered as separate fixed and variable costs.", "D-109 requires explicit overrides. V2 21 calculated only Fixed and Variable costs; spec 06 allows separately identified fixed and variable components."),
        ("Scope", "Processing fees are expensed in the month of sale. Only their cash timing is configurable.", "Spec 27C derives fees from sales and recognizes them once."),
        ("Scope", "Shared fixed costs are allocated by revenue or left unallocated. With no revenue in the window they stay unallocated.", "Spec 32 requires unallocated amounts to be explicit. V2 32 set allocated shared fixed cost to 0."),
        ("Operation", "Capacities are fixed and DATA rows for all scenarios share them. Raising a capacity requires a rebuild.", "Spec 2.7 prefers preallocated rows with flagged exhaustion. The V3 mandate fixes capacities."),
        ("Operation", "Dropdowns list inactive IDs so that history remains selectable. Available for New Selection and the validation rules distinguish them.", "V3 mandate correction (b) on historical references."),
        ("Operation", "A later month can show READY after an earlier failed month even though its opening balances carry forward. Overall readiness and the affected annual totals stay NOT READY.", "V2 36 Monthly FS Readiness tested each month's own checks. The owner asked to keep per-month readiness as in V2."),
        ("Operation", "Sheets are not protected. Overwriting a formula can go unnoticed unless a reconciliation catches it.", "V2 v1.5.4 sheets were also unprotected."),
        ("Operation", f"{len(ex)} validation columns read another sheet directly. Each is listed below.", "Spec 2.3 allows documented exceptions and places validation last."),
        ("Operation", "Some green retrieval columns still include arithmetic that locates a row, combines failure flags, or finds the bounds of a fiscal year.", "Spec 2.3 permits lookups and straightforward aggregation and keeps vertical statements in their financial hierarchy."),
    ]
    txt = "# V3 Known Limitations\n\nThe earlier limitations on manual operational keys, the 200-row overflow window, whole-forecast gating, monthly-only effective dates, same-month payments, tax scope, interest timing, investment analysis, standard overhead, per-version labour, overhead overrides, fee timing, shared opening balances and mixed calculation columns were resolved. See the migration register for details.\n"
    n = 0
    for sec in ("Verification", "Scope", "Operation"):
        rows = []
        for s, a, b in L:
            if s == sec:
                n += 1; rows.append((n, a, b))
        txt += f"\n## {sec}\n\n" + tbl(["#", "Limitation", "Supporting V2 behavior, spec or decision"], rows)
    txt += "\n## Validation columns that read other sheets\n\n" + tbl(["Sheet", "Column", "Reads", "Justification"], ex)
    w("v3-known-limitations.md", txt)


if __name__ == "__main__":
    OUT.mkdir(exist_ok=True)
    register(); ids(); capacity(); guide_doc(); report(); limits()
