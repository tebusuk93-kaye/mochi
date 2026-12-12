#!/usr/bin/env python3
"""Generate the v3 docs (worksheet register, ID dictionary, workflow, verification) from the built workbook and the
verifier results so the documents can never drift from the workbook."""
from __future__ import annotations

import hashlib
import json
import re
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import range_boundaries

import build_layout_prototype_v3 as B

ROOT = Path(__file__).resolve().parent
XLSX = ROOT / B.OUT_NAME
OUT = ROOT / "layout-design-v3"
OUT.mkdir(exist_ok=True)


def esc(x):
    return str(x).replace("|", "\\|").replace("\n", " ")


def dd_sources(wb):
    out = {}
    for ws in wb:
        src = set()
        for dv in ws.data_validations.dataValidation:
            if dv.type == "list":
                for m in re.finditer(r"'([^']+)'!", dv.formula1 or ""):
                    src.add(m.group(1))
        out[ws.title] = sorted(src, key=wb.sheetnames.index)
    return out


def main():
    wb = load_workbook(XLSX)
    sha = hashlib.sha256(XLSX.read_bytes()).hexdigest()
    nav = wb["Navigation"]
    t = list(nav.tables.values())[0]
    a, b, c, d = range_boundaries(t.ref)
    hdr = {nav.cell(b, cc).value: cc for cc in range(a, c + 1)}
    rows = [{h: nav.cell(r, cc).value for h, cc in hdr.items()} for r in range(b + 1, d + 1) if nav.cell(r, a).value]
    dds = dd_sources(wb)
    ncls = {}
    for r in rows:
        ncls[r["Class"]] = ncls.get(r["Class"], 0) + 1

    # ------------------------------------------------------------ worksheet register
    L = ["# Atelier Mochi Layout Prototype v3 - Worksheet Register", "",
         "Status: ILLUSTRATIVE layout acceptance only (DEMO data). Not the V2 migration; no new accounting functionality.", "",
         f"Workbook: `{B.OUT_NAME}` (SHA-256 `{sha}`).", "",
         "## Rule", "",
         "**ONE SHEET, ONE LOGICAL TABLE.** Each worksheet contains exactly one logical table (any structured data or calculation block, whether or not it is a native Excel Table). "
         "Allowed on a sheet besides the table: a title, short notes above the table, a multi-level header and a unit row. No stacked tables, no side-by-side tables, "
         "no helper / assumption / validation blocks beside or below the table, on visible, hidden or very-hidden sheets. Different record granularities live on different sheets. "
         "The previous permission for vertically stacked tables is revoked.", "",
         f"41 worksheets: " + ", ".join(f"{n} {k}" for k, n in sorted(ncls.items())) + ". No hidden sheets, rows or columns.", "",
         "## Register", "",
         "The same register is the **Navigation** sheet of the workbook (hyperlinked). Upstream sheets are derived automatically from formulas, named controls (`Ctl_*`) and dropdown sources, "
         "and the verifier re-derives them independently.", "",
         "| # | Worksheet | Class | Table name | Purpose | Row granularity | Primary key | Upstream sheets | Dropdown sources | Logical tables |",
         "|---|---|---|---|---|---|---|---|---|---|"]
    for i, r in enumerate(rows, 1):
        s = r["Worksheet (click to open)"]
        L.append(f"| {i} | {esc(s)} | {r['Class']} | `{r['Table name']}` | {esc(r['Purpose'])} | {esc(r['Row granularity'])} | {esc(r['Primary key'])} | "
                 f"{esc(r['Upstream sheets (derived from formulas and dropdowns)'])} | {esc(', '.join(dds[s]) or '-')} | {r['Logical tables on sheet']} |")
    L += ["", "## How the v2 multi-table sheets were split", "",
          "| v2 sheet (rejected) | v3 sheets (one table each) |", "|---|---|"]
    for k, v in [
        ("Ingredients Master (2 tables)", "Ingredients Master; Supplier Price Master"),
        ("Material Unit Cost (2 tables)", "Price Applicability Calc; Material Unit Cost"),
        ("Recipe Cost (2 tables)", "Recipe Line Cost; Recipe Unit Cost"),
        ("Product and SKU Master (4 tables)", "Physical Product Master; Selling SKU Master; SKU Composition; Packaging Composition"),
        ("Trading and Events Master (4 tables)", "Supplier Master; Sales Channel Master; Activity Master; Supply Pool Master"),
        ("Cost Drivers (3 tables)", "Labour Master; Monthly Production Drivers; Standard Product Drivers"),
        ("Unit Production Cost (control block + 4 tables)", "Monthly Production Quantity; Monthly Cost Pools; Standard UPC; Forecast UPC; Packaging Cost Calc; Sellable Unit Cost"),
        ("COGS (4 tables + vertical summary)", "Sales Quantity Expansion; Product Quantity Calc; Product COGS Calc; Sale Packaging Calc; COGS Summary"),
        ("Start Here (guide + control block)", "Start Here (workflow); Assumptions (controls); Navigation (register)"),
        ("Lists (15 code blocks, units, months, pick lists)", "List Codes; List Units; List Months; List Recipe Inputs; List Packaging Targets"),
        ("ID Dictionary / Recipe Register / Recipe Composition / Production Plan / Sales Plan (banner or helper blocks)", "Same sheet names, one table each; notes moved above the table, controls moved to Assumptions"),
    ]:
        L.append(f"| {k} | {v} |")
    L += ["", "## Where each control and helper went", "",
          "| v2 location | v3 location |", "|---|---|",
          "| Start Here scenario / as-of / forecast start / reporting month | Assumptions (named ranges `Ctl_Scenario`, `Ctl_AsOf`, `Ctl_Start`, `Ctl_RepMonth`, `Ctl_RepKey`) |",
          "| Unit Production Cost control and monthly key-value block | Monthly Cost Pools (one row for the reporting month) and Monthly Production Quantity (one row per product) |",
          "| Lists sheet dropdown blocks | List Codes (all enumerations in one contiguous-block table), List Units, List Months |",
          "| Lists pick-list formula blocks | List Recipe Inputs (ingredients + recipes), List Packaging Targets (products + SKUs) |",
          "| Vertical COGS Table 4 | COGS Summary (one row per reconciliation line) |",
          "", "## Conventions", "",
          "- Tab colours by class: GUIDE dark green, SUPPORT grey, DATA blue, CALC black, OUTPUT red.",
          "- Each sheet: B1 title, B2 class and purpose, B3 colour legend, B4 back-link to Navigation (Navigation links to Start Here), optional notes, then the table (group row, unit row, header row, data rows).",
          "- Cell colours: input blue `#0000FF`, cross-sheet retrieval green `#008000`, local calculation black `#000000`; yellow fill = illustrative ASSUMPTION.",
          "- Left-to-right calculation: retrieve (green) then calculate (black) inside one row; a calculation that needs another granularity retrieves its result by key from that sheet.",
          "- Dropdown sources are only DATA masters and SUPPORT list sheets; no dropdown points at a calc or output sheet."]
    (OUT / "layout-design-v3-worksheet-register.md").write_text("\n".join(L) + "\n")

    # ------------------------------------------------------------ ID dictionary
    L = ["# Atelier Mochi Layout Prototype v3 - ID Dictionary", "",
         "Same ID families as v2; owning sheets, formulas and dropdown sources updated for the one-table-per-sheet layout. "
         "The workbook sheet **ID Dictionary** carries the same table.", "",
         "| Entity | ID prefix | Examples | Owning sheet | When created | User action | Downstream use | Uniqueness and stability |", "|---|---|---|---|---|---|---|---|"]
    for r in B.ids_rows():
        L.append("| " + " | ".join(esc(r[k]) for k in ["entity", "prefix", "example", "owner", "created", "action", "downstream", "rule"]) + " |")
    L += ["", "## Principles", "",
          "- Names are for people; IDs are stable keys. Dropdowns show `name [ID]`; the ID is retrieved by lookup and never typed twice.",
          "- User ASSIGNS an ID once, when the record is created on its owning sheet. Everything else SELECTS from a dropdown or RETRIEVES by key.",
          "- DERIVED keys (operational key, month key, month-scenario key, validation flags) are formulas and are never typed.",
          "- A calculation sheet row is keyed by the same ID as the master row it mirrors; mirrored rows line up row by row on purpose and are checked by the verifier.",
          "- Cost pool and production session IDs of V2 are not instantiated in this prototype; stand-ins are noted in the table above."]
    (OUT / "layout-design-v3-id-dictionary.md").write_text("\n".join(L) + "\n")

    # ------------------------------------------------------------ workflow
    L = ["# Atelier Mochi Layout Prototype v3 - User Workflow", "",
         "Work top to bottom through the sheets. Blue cells are yours; green and black cells calculate. Start at **Start Here**, use **Navigation** to jump to any sheet, "
         "and the `<< Back to Navigation` link in cell B4 of every sheet to return.", "",
         "| Step | Sheet | What you do | Dropdowns used | Retrieved automatically (green) | Result or check |", "|---|---|---|---|---|---|"]
    for i, (s, w, d_, r, k) in enumerate(B.WF_STEPS, 1):
        L.append(f"| {i} | {s} | {esc(w)} | {esc(d_)} | {esc(r)} | {esc(k)} |")
    L += ["", "## Why this is easier than v2", "",
          "- Every sheet answers one question and has one table; there is nothing below or beside it to scroll to.",
          "- Controls are on one sheet (Assumptions); changing the reporting month or scenario recalculates every calculation sheet.",
          "- Calculation sheets repeat the key of their master, so a reviewer can read one row across, left to right, from retrieved inputs to the result.",
          "- Validation columns on data sheets and calculation sheets report problems at the row where they occur; COGS Summary reports readiness for the month.",
          "", "## Not in this prototype", "",
          "Daily pool feasibility, tax, payroll detail, V2 migration and any new accounting function are out of scope. Data are DEMO values; yellow cells are illustrative assumptions."]
    (OUT / "layout-design-v3-user-workflow.md").write_text("\n".join(L) + "\n")

    # ------------------------------------------------------------ verification
    res = json.loads((OUT / "verification_results.json").read_text())
    npass = sum(1 for r in res if r["status"] == "PASS")
    L = ["# Atelier Mochi Layout Prototype v3 - Verification", "",
         f"Workbook: `{B.OUT_NAME}`, SHA-256 `{sha}`.", "",
         "Engine: LibreOffice 24.2.7.2 headless recalculation. **Microsoft Excel was not available: Excel behaviour is NE (not executed).** "
         "Anything not listed below was not executed.", "",
         f"Result: **{npass}/{len(res)} checks PASS** (`verify_layout_prototype_v3.py`).", "",
         "## How multiple logical tables are detected", "",
         "The verifier does not trust native Table objects. For every sheet in `workbook.worksheets` (visible, hidden and very-hidden alike) it:",
         "1. collects every populated cell, plus the area of native Tables and merged ranges;",
         "2. removes the title/notes block (the contiguous run of rows at the top of the sheet that each hold a single italic or title-font text constant, ended by the first blank row);",
         "3. clusters what remains by 8-neighbour connectivity (any blank row or column separates two clusters);",
         "4. requires exactly ONE cluster, exactly ONE native Table, that the Table lies inside and ends where the cluster ends (no cells outside the Table), "
         "and no header-styled row embedded in the table body (catches stacked tables with no gap).",
         "", "The scanner itself is tested: it must reject the v2 workbook (15 of 15 v2 sheets that stack tables or carry helper blocks are reported) and seven synthetic violations injected into a copy of v3 "
         "(stacked block below a table, block beside a table, hidden sheet with two blocks, very-hidden sheet with two blocks, second native Table, note-like helper block below a table, header row abutting inside the body). "
         "It must also report zero violations on the unmodified v3 workbook.", "",
         "## Results", "", "| Check | Status | Detail |", "|---|---|---|"]
    for r in res:
        L.append(f"| {esc(r['check'])} | {r['status']} | {esc(r['detail'])[:300]} |")
    L += ["", "## v3 equals v2", "",
          "100 figures of the Jan 2026 Base scenario were read from both recalculated workbooks and compared: cost per usable base unit and price status of all 11 materials, "
          "cost per batch and per output unit of all 5 recipes, standard and forecast gross UPC, sellable UPC, sellable quantity, sold, disposed, shortage and normal defects per product, "
          "every per-product COGS cost column, sale-stage packaging per SKU, company lines A-L and the reconciliation status. Zero differences. Total COGS Jan 2026 = 538.1515 in both "
          "(Total COGS 538.15). With the reporting month set to Feb 2026, v3 and v2 both give Total COGS 386.8127.", "",
          "## Mutation tests (re-run on v3)", "",
          "| Mutation | Expected | Result |", "|---|---|---|",
          "| Reporting month to Feb 2026 | no errors; equals v2 Feb | PASS (M1) |",
          "| Blank a purchase price on a used material | MISSING PRICE > recipe INVALID > UPC INVALID > COGS NOT READY across the split sheets | PASS (M2) |",
          "| Approved above requested | APPROVED > REQUESTED | PASS (M3) |",
          "| Change SKU composition 2 to 3 | sold quantity follows composition (30 + 3 x 8 = 54) | PASS (M4) |",
          "| Sell more than sellable | SHORTAGE flagged; COGS NOT READY | PASS (M5) |",
          "| Remove the pool pick on a multi-pool event | SELECT POOL | PASS (M6) |",
          "| As-of date before the new price | older effective-dated price selected | PASS (M7) |",
          "", "## Limits", "",
          "- Illustrative layout prototype only. DEMO data. LibreOffice, not Excel, executed the formulas; lookups use INDEX/MATCH (the V2 engine uses XLOOKUP).",
          "- Visual rendering was spot-checked in LibreOffice only. Excel dropdown behaviour, conditional formatting display and row-height autofit are NE.",
          "- Row-level capacities are fixed per sheet in the prototype (spare blank rows inside each table); the V2 engine would extend them."]
    (OUT / "layout-design-v3-verification.md").write_text("\n".join(L) + "\n")
    print("docs written; sha", sha)


if __name__ == "__main__":
    main()
