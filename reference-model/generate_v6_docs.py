#!/usr/bin/env python3
"""Generate the two v6 documents (worksheet register; change report) from the workbook and verifier results."""
from __future__ import annotations

import hashlib
import json
import re
from collections import Counter
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import range_boundaries

import build_layout_prototype_v6 as B

ROOT = Path(__file__).resolve().parent
XLSX = ROOT / B.OUT_NAME
OUT = ROOT / "layout-design-v6"
OUT.mkdir(exist_ok=True)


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
    B.build(Path("/tmp/_v6_docs_build.xlsx"))
    nav = table_rows(wb["Navigation"])
    dds = dd_sources(wb)
    ncls = Counter(r["Class"] for r in nav)
    names = {n: d.attr_text for n, d in wb.defined_names.items()}
    rng = sorted(n for n in names if n.startswith(("Rng_", "Cat_")))
    nform = sum(1 for ws in wb for row in ws.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith("="))
    rank_cols = []
    for ws in wb:
        if not ws.tables:
            continue
        a, b, c, d = range_boundaries(list(ws.tables.values())[0].ref)
        for cc in range(a, c + 1):
            h = ws.cell(b, cc).value
            if h and ("Rank" in str(h) or str(h).endswith("ID List")):
                rank_cols.append(f"{ws.title}:{h}")

    L = ["# Atelier Mochi Layout Prototype v6 - Worksheet Register", "",
         "Status: ILLUSTRATIVE layout acceptance (DEMO data). Bounded corrections to accepted v5. Not the V2 migration; no dashboard; no VBA.", "",
         f"Workbook: `{B.OUT_NAME}` (SHA-256 `{sha}`). {len(nav)} worksheets: " + ", ".join(f"{n} {k}" for k, n in sorted(ncls.items())) + f". {nform} formulas.", "",
         "## Principles (unchanged)", "",
         "- One Sheet, One Logical Table. One Row, One Record. One Input, One Source of Truth.",
         "- Stable IDs separate from mutable names. DATA / CALC / OUTPUT / SUPPORT / GUIDE. Blue / green / black. Left-to-right.",
         "- Structured table references. Type-dependent dropdowns. Category Master, Unit Conversion Master, Forecast Calendar. Coverage Check.", "",
         "## What v6 changed in the register", "",
         "- **Recipe Register split** into **Recipe Master** (one row per Recipe ID) + **Recipe Version Register** (one row per version) + **Recipe Composition** (unchanged role).",
         "- **Compacted Active Rank / ID List columns removed** from every business master. Dropdowns point at the master ID column directly.",
         "- **CALC capacities unchanged** from v5 and pre-filled for every spare row. Adding a DATA record inside capacity needs no CALC edit. Coverage Check reports `CAPACITY EXCEEDED` on overflow.",
         f"- Rank/ID List columns remaining on masters: **{len(rank_cols)}** (must be zero).", "",
         "## Register", "",
         "| # | Worksheet | Class | Table name | Purpose | Row granularity | Primary key | Upstream sheets | Dropdown sources | Capacity |",
         "|---|---|---|---|---|---|---|---|---|---|"]
    for i, r in enumerate(nav, 1):
        s = r["Worksheet (click to open)"]
        L.append(f"| {i} | {esc(s)} | {r['Class']} | `{r['Table name']}` | {esc(r['Purpose'])} | {esc(r['Row granularity'])} | {esc(r['Primary key'])} | "
                 f"{esc(r['Upstream sheets (derived from formulas and dropdowns)'])} | {esc(', '.join(dds.get(s, [])) or '-')} | {esc(r['Table capacity'])} |")
    L += ["", "## Defined names (direct master columns)", "", "| Name | Definition |", "|---|---|"]
    for n in rng:
        L.append(f"| `{n}` | `{esc(names[n])}` |")
    (OUT / "layout-design-v6-worksheet-register.md").write_text("\n".join(L) + "\n")

    by = {"PASS": [], "FAIL": [], "NOT EVALUATED": []}
    for r in res:
        by[r["status"]].append(r)
    demos = [r for r in res if r["check"].startswith("DEMO")]

    L = ["# Atelier Mochi Layout Prototype v6 - Change Report and Acceptance", "",
         f"Workbook: `{B.OUT_NAME}`, SHA-256 `{sha}`. Verifier: `verify_layout_prototype_v6.py`.", "",
         "Engine: LibreOffice 24.2.7.2 headless. **Microsoft Excel was not available: Excel behaviour is NOT EVALUATED.**", "",
         f"## Result: PASS {counts['PASS']} | FAIL {counts['FAIL']} | NOT EVALUATED {counts['NOT EVALUATED']}", "",
         "v6 is a bounded correction of accepted v5 (not a redesign). Total COGS Jan 2026 = 538.1515; Feb 2026 = 386.8127 (v4/v5 parity).", "",
         "## Corrections", "",
         "### 1. One Sheet, One Logical Table — compacted lists removed", "",
         "- Removed every Active Rank / ID List column from business masters (Labour, Ingredients, Recipes, Products, SKUs, Suppliers, Channels, Activities, Pools).",
         "- Dropdowns use the master ID column via `Rng_*` names trimmed by COUNTA. Eligibility (Active, type) is enforced by Validation.",
         "- Deactivating LAB-BAKER no longer places LAB-SALES on the LAB-BAKER row (DEMO1).", "",
         "### 2. Recipe identity separated from versions", "",
         "| Sheet | Granularity | Editable | Retrieved |", "|---|---|---|---|",
         "| Recipe Master | One row per Recipe ID | Name, Type, Output Unit, Active status | — |",
         "| Recipe Version Register | One row per Recipe ID + Version | Recipe ID, Version, Batch qty, dates, scenario, status | Name, Type, Output Unit from Master |",
         "| Recipe Composition | One row per version + input | Parent version key, input type/ID, qty, unit | Parent name/type; input name/type |",
         "- Renaming a recipe = one Master Name cell (DEMO2). Version applicability by status, scenario and inclusive dates preserved (DEMO3).",
         "- Nesting / self-reference / circularity still blocked.", "",
         "### 3. No manual CALC maintenance inside capacity", "",
         "- CALC table capacities equal their source masters (same approved numbers as v5; **not raised**).",
         "- Spare CALC rows are pre-filled with formulas. Adding a DATA record in a spare row needs no CALC edit (DEMO4).",
         "- Coverage Check reads `CAPACITY EXCEEDED` (and COGS NOT READY) when a master is expanded beyond calc capacity (DEMO5).",
         "- User Guide no longer instructs manual CALC extension.", "",
         "## Six demonstration points", "",
         "| # | Requirement | Check | Status |", "|---|---|---|---|"]
    for r in demos:
        L.append(f"| {esc(r['check'][:8])} | {esc(r['check'])} | {esc(r['detail'])[:160]} | {r['status']} |")
    L += ["", "## PASS / FAIL / NOT EVALUATED", "",
          f"{counts['PASS']} PASS (full list in `verification_results.json`).", "",
          "### FAIL", ""]
    L += [f"- {esc(r['check'])}: {esc(r['detail'])[:300]}" for r in by["FAIL"]] or ["None."]
    L += ["", "### NOT EVALUATED", "", "| Check | Why |", "|---|---|"]
    for r in by["NOT EVALUATED"]:
        L.append(f"| {esc(r['check'])} | {esc(r['detail'])} |")
    L += ["", "## Next step after approval", "",
          "Migrate the full V2 model into this architecture (preserve financial functionality, scenario inheritance, effective-dated pricing, supply-pool accounting, transaction capacities and integrated statements). No dashboard."]
    (OUT / "layout-design-v6-change-report.md").write_text("\n".join(L) + "\n")
    print("docs written", sha, counts)


if __name__ == "__main__":
    main()
