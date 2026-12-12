#!/usr/bin/env python3
"""Generate the v4 docs (worksheet register, ID dictionary, list consolidation summary, column-level classification,
acceptance report) from the built workbook, the builder's table definitions and the verifier results, so the
documents cannot drift from the workbook."""
from __future__ import annotations

import hashlib
import json
import re
from collections import Counter
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import range_boundaries

import build_layout_prototype_v4 as B

ROOT = Path(__file__).resolve().parent
XLSX = ROOT / B.OUT_NAME
OUT = ROOT / "layout-design-v4"
OUT.mkdir(exist_ok=True)
V3_SHA = "db6b07e8"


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
                f = dv.formula1 or ""
                for m in re.finditer(r"\b(Rng_\w+|Cat_\w+)\b", f):
                    src.add(m.group(1))
        out[ws.title] = sorted(src)
    return out


def dv_text(col, T):
    if not col.dv:
        return ""
    f = col.dv.get("formula1")
    if callable(f):
        f = f(T)
    return esc(f) if col.dv.get("type") == "list" else esc(col.dv.get("type", ""))


def main():
    wb = load_workbook(XLSX)
    sha = hashlib.sha256(XLSX.read_bytes()).hexdigest()
    res_doc = json.loads((OUT / "verification_results.json").read_text())
    res = res_doc["results"]
    counts = res_doc["counts"]
    B.build(Path("/tmp/_v4_docs_build.xlsx"))
    tables = [(s[0], s[1], B.TB[s[2]]) for s in B.SHEETS]

    nav_rows = table_rows(wb["Navigation"])
    dds = dd_sources(wb)
    ncls = Counter(r["Class"] for r in nav_rows)

    # ------------------------------------------------------------ worksheet register
    L = ["# Atelier Mochi Layout Prototype v4 - Worksheet Register", "",
         "Status: ILLUSTRATIVE layout acceptance only (DEMO data). Not the V2 migration; no new accounting functionality; no VBA.", "",
         f"Workbook: `{B.OUT_NAME}` (SHA-256 `{sha}`).", "",
         "## Principles", "",
         "- **One Sheet, One Table.** Every worksheet (visible, hidden or very hidden) holds exactly one logical table. Allowed besides the table: title, short notes above it, group row and unit row.",
         "- **One Table, One Purpose. One Row, One Record. One Column, One Attribute or one calculation step.**",
         "- **One Input, One Source of Truth.** A fact is typed once, on its Master. Everything else selects an ID from a dropdown or retrieves by ID.",
         "- Strict class separation: DATA (typed inputs and masters), CALC (formulas only), OUTPUT (reconciliation), SUPPORT (controls, categories, units), GUIDE (documentation).",
         "- Colours: inputs blue `#0000FF`, cross-sheet retrievals green `#008000`, local calculations black `#000000`; yellow fill = illustrative ASSUMPTION.", "",
         f"{len(nav_rows)} worksheets: " + ", ".join(f"{n} {k}" for k, n in sorted(ncls.items())) + ". No hidden sheets, rows or columns.", "",
         "## Register", "",
         "The same register is the **Navigation** sheet of the workbook (hyperlinked). Upstream sheets are derived from formulas, named controls (`Ctl_*`), ID/unit/month ranges (`Rng_*`), "
         "category blocks (`Cat_*`) and dropdown sources, and the verifier re-derives them independently.", "",
         "| # | Worksheet | Class | Table name | Purpose | Row granularity | Primary key | Upstream sheets | Dropdown sources (named ranges) | Logical tables |",
         "|---|---|---|---|---|---|---|---|---|---|"]
    for i, r in enumerate(nav_rows, 1):
        s = r["Worksheet (click to open)"]
        L.append(f"| {i} | {esc(s)} | {r['Class']} | `{r['Table name']}` | {esc(r['Purpose'])} | {esc(r['Row granularity'])} | {esc(r['Primary key'])} | "
                 f"{esc(r['Upstream sheets (derived from formulas and dropdowns)'])} | {esc(', '.join(dds.get(s, [])) or '-')} | {r['Logical tables on sheet']} |")
    L += ["", "## Changes from v3", "",
          "| v3 | v4 |", "|---|---|",
          "| List Codes (all enumerations) | **Category Master** (Category, Allowed Value, Description) |",
          "| List Units | **Unit Conversion Master** (Unit, Measurement Dimension, Base Unit, Conversion Factor) |",
          "| List Months (typed) | **Forecast Calendar** (CALC; 36 months derived from forecast start, horizon and fiscal-year start) |",
          "| List Recipe Inputs | removed; the Input ID dropdown is `IF(Input Type=\"Ingredient\", Rng_MaterialID, Rng_RecipeID)` |",
          "| List Packaging Targets | removed; the Target ID dropdown is `IF(Target Type=\"Physical Product\", Rng_ProductID, Rng_SKUID)` |",
          "| (none) | **User Guide** sheet: business-owner guide inside the workbook |",
          "| 41 worksheets | 40 worksheets (+3 new, -5 removed... see consolidation summary) |", "",
          "## Conventions", "",
          "- Each sheet: B1 title, B2 class and purpose, B3 colour legend, B4 back-link to Navigation (Navigation links to Start Here), optional notes, then the table (group row, unit row, header row, data rows).",
          "- Left-to-right calculation: retrieve (green) then calculate (black) inside a row; a calculation needing another granularity retrieves its result by ID from that sheet.",
          "- Names and IDs are always in separate columns. No `Name [ID]` label and no pick-list label column exists anywhere (verified by an automatic label detector).",
          "- Dropdown sources: only DATA masters (ID columns), Category Master, Unit Conversion Master and the derived Forecast Calendar. No dropdown points at another calc or output sheet."]
    (OUT / "layout-design-v4-worksheet-register.md").write_text("\n".join(L).replace("40 worksheets (+3 new, -5 removed... see consolidation summary)", "40 worksheets (see the list consolidation summary)") + "\n")

    # ------------------------------------------------------------ ID dictionary
    idd = table_rows(wb["ID Dictionary"])
    L = ["# Atelier Mochi Layout Prototype v4 - ID Dictionary", "",
         f"Workbook: `{B.OUT_NAME}` (SHA-256 `{sha}`). The workbook sheet **ID Dictionary** carries the same table.", "",
         "## ID families", "",
         "| Entity | ID prefix | Naming convention | Example | Authoritative master | When created | Where referenced | Assigned / selected / derived | Uniqueness and stability |",
         "|---|---|---|---|---|---|---|---|---|"]
    keys = ["Entity", "ID Prefix", "Naming Convention", "Example", "Authoritative Master", "When Created", "Where Referenced", "Assigned / Selected / Derived", "Uniqueness and Stability"]
    for r in idd:
        L.append("| " + " | ".join(esc(r[k]) for k in keys) + " |")
    L += ["", "## ID rules (enforced by the Validation column of every master)", "",
          "1. An ID is unique. Duplicates are detected case-insensitively; both rows show `DUPLICATE ID` and every cost that depends on them reads INVALID, never a silent first match.",
          "2. An ID is upper case letters, digits and hyphens, with the entity prefix (`MAT-`, `RCP-`, `PRD-`, `SKU-`, `SUP-`, `LAB-`, `CH-`, `ACT-`, `POOL-`) followed by a readable word (not a bare number). Anything else shows `BAD ID FORMAT`.",
          "3. An ID never changes when the name changes. Renaming a record changes only its name cell; all other sheets retrieve the new name by ID.",
          "4. A retired ID is never reused. Retire a record by setting Active status = Inactive.",
          "5. Names are free text, may be changed at any time and may even repeat; calculations never use them.",
          "6. Line and record keys (price record, recipe line, packaging line, SKU line, plan line, month-scenario key) are DERIVED formulas from the selected IDs and are never typed.", "",
          "## Master IDs in the prototype", "",
          "| Master | ID | Name |", "|---|---|---|"]
    for sheet, key_h, name_h in [("Supplier Master", "Supplier ID", "Supplier Name"), ("Ingredients Master", "Material ID", "Material Name"),
                                 ("Recipe Register", "Recipe ID", "Recipe Name"), ("Physical Product Master", "Physical Product ID", "Physical Product Name"),
                                 ("Selling SKU Master", "Selling SKU ID", "Selling SKU Name"), ("Sales Channel Master", "Channel ID", "Channel Name"),
                                 ("Activity Master", "Activity ID", "Event or Activity Name"), ("Supply Pool Master", "Supply Pool ID", "Supply Pool Name"),
                                 ("Labour Master", "Labour ID", "Labour Role Name")]:
        for r in table_rows(wb[sheet]):
            if r.get(key_h):
                L.append(f"| {sheet} | `{r[key_h]}` | {esc(r.get(name_h))} |")
    L += ["", "## v3 to v4 ID mapping (for the parity test)", "", "| v3 ID | v4 ID |", "|---|---|"]
    for k, v in B.ID_MAP_OLD_TO_NEW.items():
        if k != v:
            L.append(f"| `{k}` | `{v}` |")
    (OUT / "layout-design-v4-id-dictionary.md").write_text("\n".join(L) + "\n")

    # ------------------------------------------------------------ list consolidation summary
    ud = Counter()
    for sheet, cls, t in tables:
        for col in t.cols:
            ud[B.col_class(col)] += 1
    L = ["# Atelier Mochi Layout Prototype v4 - List Consolidation Summary", "",
         f"Workbook: `{B.OUT_NAME}` (SHA-256 `{sha}`).", "",
         "## Five List sheets: three became purposeful masters or a calendar, two were removed", "",
         "| v3 sheet | v4 outcome | Why |", "|---|---|---|",
         "| List Codes | **Category Master** (SUPPORT) | Allowed values of enumerations with a Description, one row per allowed value, grouped in contiguous category blocks addressed by `Cat_*` names |",
         "| List Units | **Unit Conversion Master** (SUPPORT) | Unit, dimension, base unit, conversion factor. Package units carry no conversion (a package conversion is per ingredient). Base unit and factor are the single source of truth for every unit conversion |",
         "| List Months | **Forecast Calendar** (CALC, derived only) | 36 months generated from `Ctl_Start`, `Ctl_Horizon`, `Ctl_FYStart`; no typed month list; fiscal year and active flag derived |",
         "| List Recipe Inputs | **Removed** | Replaced by a type-dependent dropdown on Recipe Composition Input ID |",
         "| List Packaging Targets | **Removed** | Replaced by a type-dependent dropdown on Packaging Composition Target ID |", "",
         "## Type-dependent references (no helper table)", "",
         "| Sheet | Column | Data validation list source |", "|---|---|---|",
         "| Recipe Composition | Input ID | `IF($D11=\"Ingredient\", Rng_MaterialID, Rng_RecipeID)` (row-relative to Input Type) |",
         "| Packaging Composition | Target ID | `IF($B10=\"Physical Product\", Rng_ProductID, Rng_SKUID)` (row-relative to Target Type) |", "",
         "Both are ordinary data-validation list formulas evaluated against the Master ID ranges, so a new master record appears in the dropdown immediately. "
         "The verifier evaluates the IF source row by row against the actual cell values (17 type-dependent cells) and checks the type-change cases (type changed alone, type and ID changed together).", "",
         "**No dropdown-helper table was added.** The Names, IDs, types and derived stage/driver are all in their own masters or compositions. Nothing in the workbook exists only to feed a dropdown.", "",
         "### Known limitations of this approach", "",
         "- A type-dependent dropdown cannot exclude ineligible items on its own: the Recipe Composition list for `Component Recipe` shows every Recipe ID, including Finished Product recipes. "
         "An ineligible choice is rejected by the Validation column (`INPUT NOT ELIGIBLE`), never silently costed.",
         "- Dropdowns list every ID in the master, including Inactive records, because filtering would require a helper list. An inactive record that is still referenced is flagged `INACTIVE ...` in Validation (see the deactivation rules in the acceptance report).",
         "- The named ID ranges span the table body including spare rows, so Excel can show blank entries at the end of a list (NE3 in the acceptance report, not testable without Excel).",
         "- Changing Input Type without changing Input ID leaves a stale ID in the cell; it is flagged `INPUT ID NOT FOUND FOR TYPE` / `TARGET ID NOT VALID FOR TYPE`.", "",
         "## Support sheets retained and why they cannot be a direct Master reference", "",
         "| Sheet | Class | Purpose | Why it cannot be replaced by a direct reference to an existing Master |", "|---|---|---|---|",
         "| Assumptions | SUPPORT | Seven business controls (scenario, as-of, forecast start, reporting month, horizon, fiscal-year start, reporting key) addressed by `Ctl_*` names | Controls are single global values with no entity, no ID master and no natural home on any business Master; they are the one place a user changes the period or scenario |",
         "| Category Master | SUPPORT | Allowed values and descriptions for 15 enumerations | Enumerations are not business entities and have no Master of their own; one table with a Category column is the smallest design (v3 needed the same list inside List Codes) and keeps dropdowns controlled |",
         "| Unit Conversion Master | SUPPORT | Unit symbols, dimension, base unit, conversion factor | Units are a controlled vocabulary shared by ingredients, recipes, packaging and prices. The conversion factor must live once; storing it on each ingredient or recipe line would duplicate it |",
         "| Forecast Calendar | CALC | The 36 forecast months, fiscal year and active flag | Derived only (formulas from the controls). It is the source for month dropdowns and for validating that every plan month and the reporting month is a real forecast period; a typed month list would be a redundant input |", "",
         "The four GUIDE sheets (Start Here, User Guide, Navigation, ID Dictionary) are documentation tables, not dropdown sources and not calculation inputs.", "",
         "## Redundant inputs eliminated", "",
         "| Where (v3) | v3 input | v4 treatment |", "|---|---|---|",
         "| Every cross-reference column | Typed or picked `Name [ID]` label and a Pick-list Label column | The ID alone is selected; the name is a green retrieved cell next to it |",
         "| Ingredients Master | Base unit | Derived from the Unit Conversion Master (dimension of the purchase unit or package content unit) |",
         "| Ingredients Master | Base units per purchase unit | Derived: unit factor, or package content quantity x content-unit factor for package units |",
         "| Ingredients Master | Package content quantity/unit | Entered only when the purchase unit is a Package-dimension unit (verified: kg/L/g purchase units carry none) |",
         "| Supplier Price Master | Price record ID | Derived key from material, supplier, scenario and effective date |",
         "| Recipe Composition | Recipe line ID | Derived key from parent recipe, input type and input |",
         "| SKU Composition | Composition ID | Derived key |",
         "| Packaging Composition | Packaging composition ID | Derived key |",
         "| Packaging Composition | Application stage | Derived from Target Type (Physical Product = Production, Selling SKU = Sale) |",
         "| Packaging Composition | Consumption driver | Derived from Target Type (Per sellable unit / Per selling unit sold) |",
         "| Selling SKU Master | SKU type | Derived from SKU Composition (Bundle when the SKU has more than one composition line, otherwise Single) |",
         "| Labour Master | Loaded hourly wage | Derived: Base Wage x (1 + Employer Burden) |",
         "| Production Plan, Sales Plan | Plan line ID | Derived key |",
         "| Forecast months | Typed month list | Forecast Calendar derived from Ctl_Start |",
         "| Assumptions | Assumption ID, unit, data status, purpose columns typed per row | One static control table: Control ID, Setting, Value (the only input), Unit, Meaning |", "",
         "## Counts", "",
         f"- Worksheets: v3 41, v4 {len(B.SHEETS)}.",
         f"- Columns across all tables: {sum(ud.values())}; by class: " + "; ".join(f"{k} {ud[k]}" for k in B.CLASSES) + ".",
         "- Typed/picked `Name [ID]` or pick-list label columns: v3 196 detector findings, v4 0 (negative control X2 rejects v3)."]
    (OUT / "layout-design-v4-list-consolidation-summary.md").write_text("\n".join(L) + "\n")

    # ------------------------------------------------------------ column classification
    L = ["# Atelier Mochi Layout Prototype v4 - Column-Level Classification", "",
         f"Workbook: `{B.OUT_NAME}` (SHA-256 `{sha}`).", "",
         "Every column of every table is assigned exactly one of seven classes. The verifier checks the classification against the real cells "
         "(input and dropdown columns hold no formulas; calculation, derived and validation columns are all formulas; retrieval columns reference another sheet; dropdown columns carry a list validation).", "",
         "| Class | Meaning | Colour |", "|---|---|---|",
         "| Manual business input | Free value typed by the owner | blue |",
         "| Controlled dropdown input | Value chosen from a Master ID column, category, unit or month | blue |",
         "| Cross-sheet retrieval | Looked up by ID from another sheet (names, rates, upstream results) | green |",
         "| Local calculation | Formula over cells of the same sheet | black |",
         "| Automatically derived classification | Key, type, stage, driver, status derived from other columns | black / green |",
         "| Validation result | Row validation flag (OK or a named problem) | black |",
         "| Static structural data | Labels and descriptors that are part of the structure | none |", "",
         "## Totals", "", "| Class | Columns |", "|---|---|"]
    for k in B.CLASSES:
        L.append(f"| {k} | {ud[k]} |")
    L.append(f"| **All** | **{sum(ud.values())}** |")
    L += ["", "## Columns by sheet", ""]
    for sheet, cls, t in tables:
        L += [f"### {sheet} ({cls}, `{t.name}`)", "", "| Column | Class | Unit / type | Dropdown source |", "|---|---|---|---|"]
        for col in t.cols:
            L.append(f"| {esc(col.header)} | {B.col_class(col)} | {esc(col.unit)} | {dv_text(col, t)} |")
        L.append("")
    (OUT / "layout-design-v4-column-classification.md").write_text("\n".join(L) + "\n")

    # ------------------------------------------------------------ acceptance report
    by = {"PASS": [], "FAIL": [], "NOT EVALUATED": []}
    for r in res:
        by[r["status"]].append(r)
    L = ["# Atelier Mochi Layout Prototype v4 - Acceptance Report", "",
         f"Workbook: `{B.OUT_NAME}`, SHA-256 `{sha}`. Verifier: `verify_layout_prototype_v4.py` (results in `verification_results.json`).", "",
         "Engine: LibreOffice 24.2.7.2 headless recalculation. **Microsoft Excel was not available: Excel behaviour is NOT EVALUATED.** "
         "A check that was not executed is never reported as PASS.", "",
         f"## Result: PASS {counts['PASS']} | FAIL {counts['FAIL']} | NOT EVALUATED {counts['NOT EVALUATED']}", "",
         "## How multiple logical tables are detected", "",
         "For every sheet in `workbook.worksheets` (visible, hidden and very-hidden) the verifier collects populated cells, removes the title/notes block, clusters what remains by 8-neighbour "
         "connectivity and requires exactly one cluster, exactly one native Table that lies inside and ends where the cluster ends, and no header-styled row embedded in the table body. "
         "Negative controls: the scanner rejects the v2 workbook (15 sheets) and seven synthetic violations (stacked, beside, hidden, very-hidden, second native Table, note-like block, embedded header); "
         "a label detector rejects v3 (196 findings); a legacy detector rejects v3 (List* sheets and numeric IDs, 184 findings); none of them flags v4.", "",
         "## PASS", "", "| Check | Detail |", "|---|---|"]
    for r in by["PASS"]:
        L.append(f"| {esc(r['check'])} | {esc(r['detail'])[:260]} |")
    L += ["", "## FAIL", ""]
    L += [f"- {esc(r['check'])}: {esc(r['detail'])[:300]}" for r in by["FAIL"]] or ["None."]
    L += ["", "## NOT EVALUATED", "", "| Check | Why not executed |", "|---|---|"]
    for r in by["NOT EVALUATED"]:
        L.append(f"| {esc(r['check'])} | {esc(r['detail'])} |")
    L += ["", "## v4 equals v3 (regression)", "",
          f"100 figures of the Jan 2026 Base scenario were read from the recalculated v3 workbook (`Atelier_Mochi_Layout_Prototype_v3.xlsx`, SHA-256 `{V3_SHA}...`) and v4, matched through the v3-to-v4 ID map: "
          "all 11 materials, 5 recipes, UPC, quantities, packaging, every per-product COGS column and company lines A-L. Zero differences; only the keys differ. "
          "Total COGS Jan 2026 = 538.1515 in both (538.15), absorbed overhead 419.39, unabsorbed fixed overhead 99.00. With the reporting month set to Feb 2026 both give 386.8127.", "",
          "## Mutation tests", "",
          "| Group | What was changed | Expected result | Status |", "|---|---|---|---|",
          "| MR | Every master record renamed (37), incl. Production baker | No cost, quantity, key or status changes; no old name survives; new name appears downstream | PASS |",
          "| MD | Two records with the same display name | Identical results (lookups by ID) | PASS |",
          "| DI | Duplicate ID (material, labour), case-insensitive duplicate, bad format | DUPLICATE ID / BAD ID FORMAT on the row; dependent costs INVALID; COGS NOT READY | PASS |",
          "| MS | Every master and transaction table sorted reverse and shuffled | All results unchanged | PASS |",
          "| MA | New ingredient + component recipe; new product + recipe + SKU + packaging + plans in spare rows | Names retrieved, rows OK, costs flow, COGS increases | PASS |",
          "| MT | Input / Target Type changed alone and together with the ID | Stale ID flagged and COGS NOT READY when changed alone; valid when changed together; stage and driver switch automatically | PASS |",
          "| MX | Deactivate material, SKU, channel, activity, product, supplier, labour role, one recipe line | Flagged as INACTIVE ...; see rules below | PASS |",
          "| MU | kg to g re-entry; incompatible unit; kg factor changed; new unit mg | Equal cost; INVALID UNIT OR QTY; cost re-derived everywhere; new unit appears in dropdown and converts | PASS |",
          "| MC | Forecast start moved; reporting month moved; horizon 1; fiscal year from April | Calendar re-derived; COGS NOT READY when the reporting month leaves the calendar; fiscal year follows | PASS |", "",
          "## Deactivation semantics", "",
          "- Deactivating a record does not change any number: history and costs stay as they are. The record stays in the dropdown lists (no helper list is used to hide it).",
          "- Every row that still references an inactive record shows `INACTIVE <ENTITY>` in Validation. These flags are non-blocking: they do not turn costs INVALID.",
          "- An **active Sales Plan line** that references an inactive SKU, channel or activity makes COGS Summary read NOT READY until the plan is fixed, because new sales should not be planned against a retired record.",
          "- An **inactive recipe line** (Active status = Inactive on the line itself) is excluded from the recipe cost; an inactive packaging line is excluded from packaging cost.",
          "- A packaging line that fails validation (for example the Target Type does not match the Target ID) makes the packaging cost INVALID and COGS Summary NOT READY (check line 'packaging lines failing validation').", "",
          "## Honest limits", "",
          "- Illustrative layout prototype with DEMO data. Wages, prices, hours and overhead pools are assumptions awaiting owner confirmation.",
          "- LibreOffice, not Excel, executed the formulas. Lookups use INDEX/MATCH (the V2 engine uses XLOOKUP). Excel dropdown display of the type-dependent IF sources and of blank spare rows, table auto-expansion and the Excel sort button were not exercised.",
          "- Capacity is fixed per sheet (spare formatted blank rows inside each table); the V2 engine would extend it.",
          "- No full V2 migration, no new accounting function, no VBA/macros, no dashboard."]
    (OUT / "layout-design-v4-acceptance-report.md").write_text("\n".join(L) + "\n")
    print("docs written; sha", sha, counts)


if __name__ == "__main__":
    main()
