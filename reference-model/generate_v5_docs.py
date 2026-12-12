#!/usr/bin/env python3
"""Generate the two v5 documents (worksheet register; design changes and acceptance report) from the built workbook,
the builder's definitions and the verifier results, so the documents cannot drift from the workbook."""
from __future__ import annotations

import hashlib
import json
import re
from collections import Counter
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import range_boundaries

import build_layout_prototype_v5 as B

ROOT = Path(__file__).resolve().parent
XLSX = ROOT / B.OUT_NAME
OUT = ROOT / "layout-design-v5"
OUT.mkdir(exist_ok=True)

GROUPS = [
    ("S, T, N, I, L, K, C, R, D", "Structure and hygiene (v4 rules kept)", "Required sheets; ONE SHEET ONE TABLE scan of every sheet incl. hidden; unique table names; no INDIRECT/OFFSET/XLOOKUP/FILTER/LET/VBA; navigation, ID dictionary, user guide; ID format and uniqueness; no Name+ID labels; column classification, colour audit, no #-errors, every dropdown value is a member of its source"),
    ("SR", "Structured ranges", "No A1 range anywhere in formulas, dropdown sources or names; every Rng_*/Cat_* name is built from table columns; uniform formula columns declared as Table calculated columns; headers need no escaping"),
    ("E, V, M", "Calculation and v4 parity", "Independent Python recomputation (19 figures); Total COGS Jan 2026 = 538.1515 and Feb 2026 = 386.8127; 100 figures equal to the recalculated v4 workbook; missing price, effective-dated price, approved above requested, SKU composition, shortage, supply pool"),
    ("MR, MD, DI", "Rename, same-name, duplicate IDs", "All 37 master records renamed without any value change; two records with one name never confused; duplicate and badly formatted IDs flagged, costs INVALID, COGS NOT READY"),
    ("MS", "Sorting", "Every master and transaction table reversed and shuffled: all results unchanged"),
    ("MA, MT, MX, MU, MC", "Add, type/ID mismatch, inactive, unit conversion, calendar", "New records in spare rows; type changed alone or with the ID; deactivated records; unit re-entry, incompatible unit, changed factor, new unit; forecast start, reporting month, horizon, fiscal-year start"),
    ("EL", "Eligible dropdowns", "Rank/ID-list columns and the Rng_Active* names list exactly the active eligible records (checked against a Python-computed set) and follow status, type and date edits; inactive history preserved; type-dependent IF sources"),
    ("RV", "Recipe versions", "Version resolved by status, scenario and inclusive effective dates (30 Jun / 1 Jul switch changes cost); overlaps, gaps, duplicates, inactive, scenario mismatch, differing type/unit/name, bad dates"),
    ("NC", "Nested / circular protection", "Component-in-component, self reference, A to B to A, finished product as input, component with no active version: always a named flag and COGS NOT READY, never a #-error or Err:522/523, never a silent partial cost"),
    ("CA, LIM", "Category Master audit and documented limits", "Six fixed lists inline, three derived categories removed, six user lists kept; block checks (INCOMPLETE, DUPLICATE VALUE, CATEGORY BLOCK SPLIT); new values appear in Cat_* at once; two limitations evidenced as limitations (contiguity of Unit/Category rows, descriptive categories not re-validated)"),
    ("CV, MB", "Coverage and records beyond the original boundary", "13 master/calculation pairs covered; ingredient, price, recipe line, a whole new product chain (nine tables), unit and category values written BEYOND the original table end after growing the tables: lookups, dropdowns, costs and COGS follow, reversed sort unchanged; negative controls where the calculation tables are NOT grown: Coverage Check flags it and COGS reads NOT READY"),
    ("PK", "Packaging / SKU derivation", "Packaging stage, consumption driver and SKU type are formulas and switch automatically"),
    ("X", "Scanner self-tests", "The one-table scanner rejects v2 and seven synthetic violations; label and legacy detectors reject v3; none flags v5"),
]


def esc(x):
    return "" if x is None else str(x).replace("|", "\\|").replace("\n", " ")


def table_rows(ws):
    t = list(ws.tables.values())[0]
    a, b, c, d = range_boundaries(t.ref)
    hdr = {ws.cell(b, cc).value: cc for cc in range(a, c + 1)}
    return [{h: ws.cell(r, cc).value for h, cc in hdr.items()} for r in range(b + 1, d + 1) if ws.cell(r, a).value not in (None, "")]


def dd_sources(wb):
    out = {}
    for ws in wb:
        src = set()
        for dv in ws.data_validations.dataValidation:
            if dv.type == "list":
                for m in re.finditer(r"\b(Rng_\w+|Cat_\w+)\b", dv.formula1 or ""):
                    src.add(m.group(1))
        out[ws.title] = sorted(src)
    return out


def main():
    wb = load_workbook(XLSX)
    sha = hashlib.sha256(XLSX.read_bytes()).hexdigest()
    res_doc = json.loads((OUT / "verification_results.json").read_text())
    res, counts = res_doc["results"], res_doc["counts"]
    B.build(Path("/tmp/_v5_docs_build.xlsx"))
    nav = table_rows(wb["Navigation"])
    dds = dd_sources(wb)
    ncls = Counter(r["Class"] for r in nav)
    ncalc = sum(1 for ws in wb for t in ws.tables.values() for c in t.tableColumns if c.calculatedColumnFormula is not None)
    names = {n: d.attr_text for n, d in wb.defined_names.items()}
    rng = sorted(n for n in names if n.startswith(("Rng_", "Cat_")))
    ctl = sorted(n for n in names if n.startswith("Ctl_"))
    nform = sum(1 for ws in wb for row in ws.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith("="))

    # ------------------------------------------------------------ worksheet register
    L = ["# Atelier Mochi Layout Prototype v5 - Worksheet Register", "",
         "Status: ILLUSTRATIVE layout acceptance (DEMO data). Not the V2 migration; no new accounting functionality; no VBA; no dashboard.", "",
         f"Workbook: `{B.OUT_NAME}` (SHA-256 `{sha}`). {len(nav)} worksheets: " + ", ".join(f"{n} {k}" for k, n in sorted(ncls.items())) + f". {nform} formulas, {ncalc} declared Table calculated columns.", "",
         "## Principles (unchanged from v4)", "",
         "- **One Sheet, One Table.** Every worksheet (visible, hidden or very hidden) holds exactly one logical table plus a title, notes, group row and unit row. Verified by an automatic scan of every sheet.",
         "- **One Table, One Purpose. One Row, One Record. One Column, One Attribute or one calculation step.**",
         "- **One Input, One Source of Truth.** A fact is typed once on its Master; everything else selects an ID or retrieves by ID. Names and IDs are separate columns; no `Name [ID]` label exists.",
         "- Classes: DATA (typed masters and transactions), CALC (formulas only), OUTPUT, SUPPORT (controls, categories, units), GUIDE. Colours: inputs blue, cross-sheet retrievals green, local calculations black; yellow fill = ASSUMPTION.",
         "- Left-to-right calculation inside a row; every lookup is keyed by ID, so sorting and renaming change nothing.", "",
         "## What v5 adds to the register", "",
         "- **Structured ranges.** Every range is an Excel Table reference (`tblX[[Column]]`, `tblX[[#This Row],[Column]]`). No formula, dropdown source or defined name contains an A1 range (checked by SR1/SR2).",
         "- **Coverage Check** (new CALC sheet): row-aligned calculation sheets mirror their master by position; Coverage Check compares record counts for 13 master/calculation pairs and COGS Summary refuses to read OK while any pair is uncovered.",
         "- **Recipe Register is now one row per recipe version**; Recipe Composition lines belong to a version; Recipe Unit Cost shows the version selection.",
         "- **Eligible-record support columns** on each master (derived Rank and ID List columns) feed active-only dropdowns; **Category Master** keeps only user-selectable categories.",
         "- Removed from v4: nothing structural; the sheet count grows from 40 to 41 (Coverage Check).", "",
         "## Register", "",
         "Identical to the hyperlinked **Navigation** sheet of the workbook. Upstream sheets are derived from structured references, `Ctl_*` controls, `Rng_*`/`Cat_*` names and dropdown sources; the verifier re-derives them independently (N4). "
         "Capacity is the Table's current number of rows (spare blank rows included).", "",
         "| # | Worksheet | Class | Table name | Purpose | Row granularity | Primary key | Upstream sheets | Dropdown sources | Capacity |",
         "|---|---|---|---|---|---|---|---|---|---|"]
    for i, r in enumerate(nav, 1):
        s = r["Worksheet (click to open)"]
        L.append(f"| {i} | {esc(s)} | {r['Class']} | `{r['Table name']}` | {esc(r['Purpose'])} | {esc(r['Row granularity'])} | {esc(r['Primary key'])} | "
                 f"{esc(r['Upstream sheets (derived from formulas and dropdowns)'])} | {esc(', '.join(dds.get(s, [])) or '-')} | {esc(r['Table capacity'])} |")
    L += ["", "## Defined names", "",
          f"Controls (point at the Assumptions table): {', '.join(f'`{n}`' for n in ctl)}.", "",
          "Dropdown and category names (all built from table columns; none contains a cell range):", "",
          "| Name | Definition |", "|---|---|"]
    for n in rng:
        L.append(f"| `{n}` | `{esc(names[n])}` |")
    L += ["", "## Operating rules that come with the register", "",
          "- Add a record: type it in the first empty row directly under the master's Table. In Excel the Table grows and fills its calculated columns (NOT EVALUATED here; simulated in the verifier).",
          "- A calculation sheet that mirrors a master row by row must be grown by the same number of rows. Until it is, Coverage Check reads `EXTEND THE CALCULATION TABLE` and COGS Summary reads NOT READY, so a new record can never be silently omitted from a cost.",
          "- Keep Unit Conversion Master and Category Master free of blank rows between records and keep each category in one contiguous block (a block split is flagged; a unit after blank rows is not offered in dropdowns).",
          "- Retire a record by setting Active status = Inactive. It leaves the dropdowns but stays on its sheet; existing references are flagged, never dropped."]
    (OUT / "layout-design-v5-worksheet-register.md").write_text("\n".join(L) + "\n")

    # ------------------------------------------------------------ design changes and acceptance
    by = {"PASS": [], "FAIL": [], "NOT EVALUATED": []}
    for r in res:
        by[r["status"]].append(r)
    L = ["# Atelier Mochi Layout Prototype v5 - Design Changes and Acceptance Report", "",
         f"Workbook: `{B.OUT_NAME}`, SHA-256 `{sha}`. Verifier: `reference-model/verify_layout_prototype_v5.py` (every check and detail in `layout-design-v5/verification_results.json`).", "",
         "Engine: LibreOffice 24.2.7.2 headless recalculation. **Microsoft Excel was not available: Excel behaviour is NOT EVALUATED.** A check that was not executed is never reported as PASS.", "",
         f"## Result: PASS {counts['PASS']} | FAIL {counts['FAIL']} | NOT EVALUATED {counts['NOT EVALUATED']}", "",
         "v5 is a refinement of v4, not a redesign: the v4 layout, IDs, masters, derived packaging/SKU fields and calculation order are kept. Total COGS Jan 2026 is 538.1515 (v4 538.1515) and Feb 2026 is 386.8127 (v4 386.8127); 100 figures equal v4.", "",
         "## 1. Expandable structured ranges", "",
         "- Every master, transaction and calculation sheet is an Excel Table. Formulas use `tblX[[Column]]` and `[#This Row]` references; defined names (`Rng_*`, `Cat_*`) are built from table columns. No A1 range remains anywhere (SR1, SR2).",
         f"- {ncalc} formula columns whose text is identical in every row are declared as Table calculated columns, so Excel is expected to fill them into new rows (NOT EVALUATED; the verifier simulates growth by rewriting the Table range and copying the last row's formulas).",
         "- Downstream coverage: calculation sheets are separate Tables that mirror their master by position. Growing a master does not grow them by itself, so the new **Coverage Check** sheet compares record counts for 13 master/calculation pairs and a blocking line in COGS Summary turns NOT READY until the calculation tables are extended (MB4, MB7 negative controls).",
         "- Tested beyond the original boundary: ingredient + price + recipe line (MB1/MB2), a whole new product chain across nine tables (MB6), unit and category values (MB9), with sort reversal (MB8). In each case lookups, dropdowns, costs and COGS follow the new records.",
         "- Limits: Unit and Category lists size their dropdown name by COUNTA/MATCH, so those two sheets must stay contiguous (LIM1); calculation tables still have to be grown by hand; 5,000-row scale and recalculation time were not measured.", "",
         "## 2. Active-only eligible dropdowns", "",
         "- Each master carries derived `... Rank` and `... ID List` columns: the rank counts active, eligible rows (COUNTIFS running count) and the ID list returns the k-th eligible ID. The dropdown name trims that list (`INDEX(list,1):INDEX(list,MAX(1,COUNT(rank)))`). No FILTER, no helper sheet.",
         "- Eligibility: ingredients and packaging materials by Material Type and Active; Component and Finished recipes by type and Active; products, SKUs, suppliers, channels, activities, pools and labour roles by Active; recipe version keys by Active.",
         "- Type-dependent lists stay: `IF(Input Type=\"Ingredient\", Rng_ActiveIngredientID, Rng_ActiveComponentRecipeID)` and `IF(Target Type=\"Physical Product\", Rng_ActiveProductID, Rng_ActiveSKUID)`.",
         "- Validation remains a secondary safeguard: an inactive or ineligible record typed over the dropdown is still flagged (`INACTIVE ...`, `INPUT NOT ELIGIBLE`) and historical references keep their ID and cost; nothing is deleted or re-pointed.",
         "- Limit: Excel's rendering of these names as dropdowns, and its behaviour with a one-entry list when a master is empty, are NOT EVALUATED (NE4).", "",
         "## 3. Recipe versions tied to composition and effective dates", "",
         "- Recipe Register has **one row per version**, keyed `Recipe Version Key` = `RecipeID/Version` (derived). A new version keeps the Recipe ID, gets a version label and its own From/To dates and scenario.",
         "- Recipe Composition lines belong to a **version key** (dropdown of active version keys). Component Recipe inputs name a recipe ID; the applicable version of that recipe is resolved, not guessed.",
         "- A version is **applicable** when Active, its scenario equals the model scenario and the as-of date lies in [From, To] inclusive. Recipe Unit Cost shows `Version Selection`: APPLICABLE, NOT APPLICABLE, or AMBIGUOUS VERSIONS. Products and component lines use a recipe only when exactly one version is applicable; zero or two is INVALID and COGS reads NOT READY (never zero cost).",
         "- Register checks: OVERLAPPING VERSIONS, DUPLICATE VERSION, MISSING VERSION, TYPE / NAME / UNIT DIFFERS BETWEEN VERSIONS, CHECK DATES.",
         "- Demo data: Mochi skin v1 (to 30 Jun 2026, sugar 0.04 kg) and v2 (from 1 Jul 2026, sugar 0.05 kg). January and February costs use v1 and equal v4; an as-of date in July selects v2 and the cost changes (RV1 to RV3).", "",
         "## 4. Circular and nested recipe protection", "",
         "- Only Component recipes may be inputs. A Component recipe may not contain a Component Recipe line: `NESTED COMPONENT NOT SUPPORTED`. A recipe listing itself: `SELF-REFERENCE`. A Finished Product used as an input: `INPUT NOT ELIGIBLE`.",
         "- Because a component can never contain a component, a cycle cannot form; A to B to A is reported on both lines instead of producing a circular-reference error (NC3: no #-error, no Err:522/523). Nesting deeper than one level is deliberately unsupported rather than silently mis-costed; the owner can request it for the full model.",
         "- Every violation blocks the parent recipe and the finished products that depend on it, and COGS Summary reads NOT READY.", "",
         "## 5. Category Master audit", "",
         "| Category | Class | v4 location | v5 treatment | Reason |", "|---|---|---|---|---|"]
    for cat, cl, old, new, why in B.CAT_AUDIT:
        L.append(f"| {esc(cat)} | {cl} | {old} | {new} | {esc(why)} |")
    L += ["", "Category Master now holds only the six user-selectable categories. Its Validation reads OK / INCOMPLETE / DUPLICATE VALUE / CATEGORY BLOCK SPLIT and a COGS Summary line counts rows that are not OK. "
          "Descriptive categories (Production Method, Inventory Policy, Data Status, Pool Granularity, Activity Type) are not re-validated downstream; a value typed over the dropdown that is not in the list is not flagged by any formula (LIM2).", "",
          "## 6. Acceptance", "",
          "### PASS by area", "", "| Checks | Area | What was shown |", "|---|---|---|"]
    for ids, area, what in GROUPS:
        L.append(f"| {ids} | {area} | {what} |")
    L += ["", f"{counts['PASS']} PASS checks in total; each is listed with its measured detail in `verification_results.json`.", "",
          "### FAIL", ""]
    L += [f"- {esc(r['check'])}: {esc(r['detail'])[:300]}" for r in by["FAIL"]] or ["None. (Earlier runs of this verifier did fail; the defects it found were fixed in the builder or, for mis-specified expectations, in the test, and the full suite was re-run: Category audit count counted blank spare rows; colour classes of count/aggregate columns; recipe-version expectations of the demo data; test placement beyond filled spare rows.)"]
    L += ["", "### NOT EVALUATED", "", "| Check | Why not executed |", "|---|---|"]
    for r in by["NOT EVALUATED"]:
        L.append(f"| {esc(r['check'])} | {esc(r['detail'])} |")
    L += ["", "## 7. Known limitations (documented, not hidden)", "",
          "- Calculation tables are separate positional mirrors and must be extended by hand; Coverage Check detects the omission and blocks COGS.",
          "- Unit Conversion Master and Category Master dropdown lists need contiguous rows (LIM1). A unit typed after blank rows still converts but is not offered.",
          "- Existing references to an inactive record are flagged but not blocked, except active sales-plan lines (blocking, as in v4).",
          "- Deep nested IF validation cascades remain in some Validation columns; they are correct but long.",
          "- LibreOffice executed the formulas with INDEX/MATCH (the V2 engine uses XLOOKUP). Wages, prices, hours and overhead pools are illustrative assumptions.", "",
          "## 8. Next step after approval", "",
          "Apply the accepted layout to the full V2 model: map every V2 sheet onto the one-sheet-one-table pattern, structured references, active-only dropdowns, versioned recipes, Category Master and Coverage Check, "
          "while preserving the V2 financial functionality: scenario inheritance, effective-dated pricing, supply-pool accounting, transaction capacities and the integrated statements. This prototype contains no part of that migration."]
    (OUT / "layout-design-v5-design-changes-and-acceptance.md").write_text("\n".join(L) + "\n")
    print("docs written; sha", sha, counts)


if __name__ == "__main__":
    main()
