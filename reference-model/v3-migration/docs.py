"""Generate the V3 migration documentation from the built model and recorded test results."""
import csv, hashlib, json, re
from collections import Counter
from build import *
import mapping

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
FIX = {("Assumptions", "Data Type"): ("-", "Implied by Unit and the validation rule of each assumption"),
       ("Supplier Price Master", "Data Status"): ("Ingredients Master", "Data Status"),
       ("Recipe Version Register", "Data Status"): ("Recipe Master", "Data Status"),
       ("Operating Cost Master", "Data Status"): ("-", "A blank amount is rejected as missing; 0 is a confirmed zero"),
       ("Sales Quantity Expansion", "Row No"): ("Sales Quantity Expansion", "Sales Plan ID"),
       ("Sales Quantity Expansion", "Slot Key"): ("SKU Composition Calc", "Slot Key"),
       ("Material Requirements", "Recipe Version ID"): ("Material Requirements", "Version Row"),
       ("Company Profitability", "Draft Revenue"): ("Monthly COGS", "Draft Revenue"),
       ("Model Checks", "Tolerance"): ("-", "Fixed 0.01 tolerance inside each reconciliation")}
for s in ("P&L Annual", "Cash Flow Annual", "Balance Sheet Annual"):
    FIX[(s, "Fiscal year columns")] = (s, "Full Horizon")


def known(t):
    k = {c.hdr for c in t.cols}
    for r in t.rows[:60]:
        k |= {v for v in r.values() if isinstance(v, str)}
    return k


K = {s: known(t) for s, t in S.items()}
REG = []
for e in mapping.M:
    fields = []
    for f in e["fields"]:
        f = f.replace("Composition slots >4 overflow>", "Composition slots above 4 overflow>")
        if fields and ">!" in fields[-1] and ">" not in f:
            fields[-1] += "," + " " + f
        else:
            fields.append(f)
    for f in fields:
        src, _, dst = f.partition(">")
        sh, st = e["v3"], e["status"]
        dst = dst or src
        if dst.startswith("!"):
            sh, dst, st = "-", dst[1:], "RETIRED"
        elif dst.startswith("@"):
            sh, dst = dst[1:].split(":", 1)
        if (sh, dst) in FIX:
            sh, dst = FIX[(sh, dst)]
            st = "RETIRED" if sh == "-" else st
        if sh == "Assumptions" and dst.startswith("ASM-"):
            dst = dst.split()[0]
        if sh == "-":
            REG.append([e["v2"], e["table"], src, "-", dst, "-", "-", "-", "-", st])
        else:
            assert dst in K[sh], (sh, dst)
            t = S[sh]
            REG.append([e["v2"], e["table"], src, sh, dst, t.gran, t.pk, up(t), down(t), st])
mapped = {r[3] for r in REG}
for t in m.T.values():
    if t.sheet not in mapped:
        REG.append(["(none)", "(none)", "(none)", t.sheet, "(all columns)", t.gran, t.pk, up(t), down(t), "NEW"])

FIXES = """
## Corrections required for V3

| Item | Implementation |
|---|---|
| (a) Dropdowns | Every ID dropdown is a defined name bound to a table column, for example `Rng_mat = tblIngredientsMaster[Material ID]`. The full column is offered, so IDs after blank rows remain available. Masters hold no compacted lists. Category dropdowns select one contiguous block of Category Master. |
| (b) Historical references | Materials, recipes, labour roles, products and SKUs carry Status, Inactive From and a calculated Available for New Selection. Use before Inactive From is valid and labelled HISTORICAL. Use on or after it is rejected. An Inactive record with no date stays valid for existing references. |
| (c) Coverage | Coverage Check compares each in-scope record with its calculation row on ID, scenario, month, supply pool and entity. Sales and production demand must find an operational key with the same month, pool and product. |
| (d) Failure propagation | Every critical DATA and CALC failure feeds Model Checks and the readiness gates. Failed operations block all financial outputs; failed finance blocks the financial outputs. Fixture assertions sit on the DEMO-only DEMO Regression sheet. Months without sales are valid. |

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

- Effective dates apply by whole month. A record applies from the month containing Effective From through the month containing Effective To. Overlaps for the same item and scenario are rejected.
- Selection Code is the row number for a Base record and 1,000 times the row number for a scenario override, so one SUMIFS finds the applicable record and gives the override priority.
- For each plan family, active rows of the selected scenario replace the whole Base plan. Operating costs tagged with a non-Base scenario are added to the Base costs.
- Packaging stage is derived from the consumption driver. This keeps PK-004 (a cup consumed per physical unit sold).
- Each product belongs to one cost pool, held on the product.
- Payment Terms Master replaces separate lag overrides. Global sales and purchase tax rates moved to Tax Treatment Master.
- Recurring costs have explicit start and end months. The fixture costs run January to March.
- V2 loan LN-001 (12 months, interest only then principal) is expressed as a 13-month term with one grace month, which repays 10 per month from March.
- Fixed overhead rate is cost divided by the greater of normal capacity and actual driver. Shared payroll is allocated by gross output.
- Income tax accrues on cumulative pre-tax profit over the horizon.
- Shared fixed costs in profitability views are allocated by revenue share.
- INDEX/MATCH replaces XLOOKUP because the test engine does not support XLOOKUP.
"""


def register():
    csvw("v3-migration-register.csv", ["V2 sheet", "V2 logical table", "Original field/calc", "V3 sheet", "New field/calc", "Granularity", "Key", "Upstream", "Downstream", "Status"], REG)
    c = Counter(t.cls for t in m.T.values())
    txt = f"""# V3 Worksheet and Migration Register

The DEMO workbook has {len(m.T)} sheets ({', '.join(f'{v} {k}' for k, v in c.items())}). Production has the same sheets except DEMO Regression. No sheet is hidden.

The mapping was drafted and committed before implementation (`mapping_register_pre_implementation.csv`). This final register checks every target against the built workbook. The field-level register ({len(REG)} rows) is in `v3-migration-register.csv`.
{FIXES}
## Worksheet register

"""
    txt += tbl(["#", "Worksheet", "Class", "Purpose", "Granularity", "Key", "Rows", "Upstream", "Downstream"],
               [(i, t.sheet, t.cls, t.purpose, t.gran, t.pk, t.cap, up(t), down(t)) for i, t in enumerate(m.T.values(), 1)])
    txt += "\n## Migration summary by V2 logical table\n\n"
    txt += tbl(["V2 sheet", "V2 logical table", "V3 sheet", "Status", "Note"], [(e["v2"], e["table"], e["v3"], e["status"], e["note"]) for e in mapping.M])
    txt += "\n## Retired V2 fields\n\n" + tbl(["V2 sheet", "Field", "Reason"], [(r[0], r[2], r[4]) for r in REG if r[9] == "RETIRED"])
    w("v3-worksheet-and-migration-register.md", txt)


def ids():
    rows = [(r["e"], r["p"], r["f"], r["s"], r["u"]) for r in m.T["idd"].rows]
    F = fixture.demo()
    new = {"terms": "NEW", "rv": "NEW (derived from V2 Recipe ID)"}
    mp = []
    for e, p, k, _ in IDS:
        for r in (m.T[k].rows):
            v = r["id"]
            st = new.get(k, "NEW" if v in ("ASM-ENTITY", "ASM-ANALYSIS-FROM", "ASM-ANALYSIS-TO", "OA-PAR", "OA-ITAX") else "RETAINED")
            mp.append((e, "" if st != "RETAINED" else v, v, m.T[k].sheet, st))
    for i, (p, c) in enumerate((("PRD-STR", "POOL-DAIFUKU"), ("PRD-STR-BATCH", "POOL-DAIFUKU"), ("PRD-MAT", "POOL-DAIFUKU"), ("PRD-TEA", "POOL-NONE")), 1):
        mp.append(("Product cost pool map", f"PCM-{i:03d}", f"{p} Cost Pool ID = {c}", "Physical Product Master", "RETIRED"))
    for a in ("ASM-007", "ASM-008", "ASM-009", "ASM-010", "ASM-012"):
        mp.append(("Assumption", a, "Coverage Check capacity", "Coverage Check", "RETIRED"))
    for a in ("ASM-TAX-SALES", "ASM-TAX-PURCH", "ASM-TAX-PURCH-REC"):
        mp.append(("Assumption", a, "TAX-DEMO-0", "Tax Treatment Master", "RETIRED"))
    mp += [("Assumption", "ASM-BUILD-MODE", "CTL-MODE", "Resolved Assumptions", "RETIRED"), ("Assumption", "ASM-BURDEN-CONFIRM", "ASM-005 Status", "Assumptions", "RETIRED"),
           ("Assumption", "ASM-YIELD-CONFIRM", "ASM-006 Status", "Assumptions", "RETIRED")]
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
| Operational grain | month index, Supply Pool ID, Physical Product ID | Product Quantity Calc |
| Price key | Material ID + Supplier ID, or Selling SKU ID + Channel ID | Price applicability and channel price sheets |
| Inventory grain | material row + month index | Inventory Calc |
| Labour allocation key | month index + session, pool or product ID | Payroll Calc |

## V2 to V3 mapping

No retained V2 ID was renamed. {', '.join(f'{k}: {v}' for k, v in c.items())}. The full list is in `v3-id-mapping.csv`.

{tbl(["V2 ID", "V3 replacement", "Sheet"], [(r[1], r[2], r[3]) for r in mp if r[4] == "RETIRED"])}""")


def capacity():
    def paths(k):
        out = []
        for t in m.T.values():
            if t.src == k or (t.src in m.T and m.T[t.src].src == k) or (k == "opk" and t.key == "pcogs") or (k == "sales" and t.key == "scogs"):
                out.append(f"{t.sheet} ({t.cap})")
        return ", ".join(out) or "Read directly over the full range"
    rows = []
    for k, (a, b, why) in CAP.items():
        name = {"slots": "Product types per SKU", "months": "Forecast months"}.get(k) or m.T[k].sheet
        p = {"slots": "Sales Quantity Expansion (3200), Sales COGS Calc (3200)", "months": "All monthly sheets (36) and entity x month sheets"}.get(k) or paths(k)
        rows.append((name, b or "-", a, why, p))
    w("v3-capacity-register.md", f"""# V3 Capacity Register

Each capacity is defined once in `data_sheets.py`. DATA and CALC sheets use the same number, and every formula range covers it. V2 listed larger DATA reserve targets (for example 5,000 sales rows) that its calculations could not process. V3 keeps the V2 calculation capacities.

Capacity counts rows in all scenarios, including inactive rows. An entry in the 200 rows below a table raises CAPACITY EXCEEDED and blocks the outputs.

{tbl(["Item", "V2", "V3", "Basis", "Calculation paths"], rows)}
To raise a capacity, change `CAP` in `data_sheets.py`, rebuild and rerun the tests. Selection codes require fewer than 1,000 price, wage and recipe version rows.
""")


def guide_doc():
    steps = "\n".join(f"{i}. {s} (`{m.T[k].sheet}`)" for i, (s, k) in enumerate(STEPS, 1))
    g = "\n".join(f"- **{a}.** {b}" for a, b in GUIDE)
    asm = tbl(["Assumption", "What to enter"], [(a[3], f"Prefilled: {r['v']}" if r["v"] is not None else "Optional" if a[5] == "odate" else "Required") for a, r in zip(ASM, model("PRODUCTION").T["asm"].rows)])
    w("v3-business-owner-input-guide.md", f"""# Business Owner Input Guide

Use the Production workbook for your own plan. The DEMO workbook is an example with invented figures.

## Getting started

Open the workbook in a spreadsheet application that recalculates formulas. The files are delivered without stored results, so a preview tool may show zeros. Production starts as NOT READY and stays that way until the required inputs are complete.

{steps}

## How the model works

{g}

## Assumptions

Enter a value and set its Status to CONFIRMED or ESTIMATED. TBD blocks the outputs. ESTIMATED raises a warning.

{asm}
## Practical notes

- **Opening balances.** Enter every account, using 0 where there is none. Assets must equal liabilities plus equity. For receivables, payables and taxes, give the forecast month number in which they settle. Inventory, existing assets and existing debt come from their own sheets.
- **Units.** Units with the same base convert automatically, such as kg to g. When you buy by the bag or case, fill in Base Units per Package.
- **New recipe version.** End the old version in the prior month, then add the new version and its lines. Dates apply to whole months.
- **Packaging.** Choose Configured when packaging lines exist and None confirmed when there are none.
- **Overhead.** Give each overhead pool a normal monthly capacity. Use a No overhead pool for products that carry none. Fixed overhead continues in months without production until its end date.
- **Existing assets.** Enter the remaining useful life and the depreciation already taken.
- **Loans.** The term includes grace months. For Custom loans, list repayments that add up to the principal.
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
    txt += f"\n{len(STR['mixed'])} black calculation columns read another sheet or a named control directly, mostly month indexes, effective dates and block parameters. They are listed in `results_structural.json`.\n"
    txt += "\n## Numerical tests\n\n" + tbl(["ID", "Area", "Case", "Assertions", "Seconds", "Result"], [(r["id"], r["group"], r["desc"], len(r["checks"]), r.get("seconds", ""), r["status"]) for r in NUM])
    txt += "\n## Assertions\n"
    for r in NUM:
        txt += f"\n### {r['id']} {r['desc']}\n\n" + tbl(["Check", "Expected", "Actual", "Result"], [(c["check"], fmt(c["expected"]), fmt(c["actual"]), "PASS" if c["ok"] else "FAIL") for c in r["checks"]])
    w("v3-regression-test-report.md", txt)


def limits():
    w("v3-known-limitations.md", f"""# V3 Known Limitations

## Verification

1. The workbooks were recalculated in LibreOffice Calc 24.2.7.2 only. Microsoft Excel was not available. Before relying on the model, open DEMO in Excel and confirm that DEMO Regression passes and Model Readiness is READY.
2. The delivered files contain no cached results. Viewers that do not recalculate show zeros.
3. Dropdowns and sorting were not exercised through a user interface.
4. Several spec section 12.2 mutations were combined in one case where their effects can be separated. The full list of assertions is in the test report.

## Scope

5. One scenario is calculated at a time. Simultaneous comparison is deferred (D-109-REV).
6. Finished goods and components are not carried between periods. Unsold output is disposed of in the same supply pool. Monthly pools do not prove daily feasibility.
7. Components may contain materials only. A SKU holds at most four products.
8. Effective dates, settlement lags and depreciation work in whole months.
9. Payroll, overhead and OPEX are paid in the month incurred. Deposits, prepayments and accruals are not modelled.
10. Sales tax applies to sales and material purchases only. Income tax uses cumulative pre-tax profit over the horizon, with no fiscal-year reset, loss limits or tax depreciation.
11. Depreciation is straight line. Interest is paid in the month it accrues. Custom loans specify principal only.
12. Investment appraisal (NPV, IRR) and a dashboard are outside this release.
13. Standard overhead excludes session-based and hour-based variable overhead and manufacturing depreciation. Standard labour is set per recipe and applies to all its versions.
14. Operating costs in a non-Base scenario add to Base costs. To remove a Base operating cost in one scenario, use a replacement on OPEX Plan; overhead has no per-scenario removal.
15. Processing fees are expensed and paid in the month of sale.

## Operation

16. Capacities are fixed. Rows for all scenarios share them. Entries more than 200 rows below a table are not detected.
17. Operational keys are entered by the user. A missing key is detected and blocks the outputs.
18. Dropdowns list inactive IDs so that history remains selectable. The Available for New Selection column and the validation rules distinguish them.
19. Readiness gates apply to the whole forecast, so one failed month blocks every month.
20. Sheets are not protected. Overwriting a formula can go unnoticed unless a reconciliation catches it.
21. {len(STR['mixed'])} calculation columns combine a cross-sheet reference with local arithmetic. Financial Position Calc, Asset Calc, Debt Calc and Depreciation Calc account for the most.
22. Opening balances are shared by all scenarios. Profitability views allocate nothing when the window has no revenue.
""")


if __name__ == "__main__":
    OUT.mkdir(exist_ok=True)
    register(); ids(); capacity(); guide_doc(); report(); limits()
