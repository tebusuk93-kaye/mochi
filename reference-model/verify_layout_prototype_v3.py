#!/usr/bin/env python3
"""Verification for Atelier_Mochi_Layout_Prototype_v3.xlsx (ONE SHEET, ONE LOGICAL TABLE).

Excel itself is not available: LibreOffice 24.2 headless recalculation is the engine, Excel = NE.
Main new capability: scan_regions() inspects ALL populated cells of EVERY sheet (hidden and very-hidden
included) and counts logical tables by connected-component (gap) analysis. Native Table objects alone
are never trusted. The scanner is itself tested against v2 (must FAIL) and synthetic violations (must FAIL).
"""
from __future__ import annotations

import datetime as dt
import json
import re
import shutil
import subprocess
import sys
from collections import deque
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.worksheet.table import Table

ROOT = Path(__file__).resolve().parent
SRC = ROOT / "Atelier_Mochi_Layout_Prototype_v3.xlsx"
V2 = ROOT / "Atelier_Mochi_Layout_Prototype_v2.xlsx"
TMP = Path("/tmp/lo_verify_v3")
RESULTS: list[tuple[str, str, str]] = []
HDR_FILL = "00E8F0E8"


def rec(name, ok, detail=""):
    RESULTS.append((name, "PASS" if ok else "FAIL", detail))
    print(("PASS" if ok else "FAIL"), name, detail)


def recalc(path: Path) -> Path:
    out = TMP / "out"
    out.mkdir(parents=True, exist_ok=True)
    target = out / path.name
    if target.exists():
        target.unlink()
    subprocess.run(["soffice", "--headless", "--calc", "--convert-to", "xlsx", "--outdir", str(out), str(path)],
                   check=True, capture_output=True, timeout=240)
    return target


def mutate(name, edits, base=None):
    wb = load_workbook(base or SRC)
    for sheet, addr, val in edits:
        wb[sheet][addr] = val
    p = TMP / f"{name}.xlsx"
    wb.save(p)
    return recalc(p)


def find_cell(wb, sheet, header, key_header, key_value):
    ws = wb[sheet]
    for row in ws.iter_rows():
        for c in row:
            if c.value == header:
                hr, hc = c.row, c.column
                for cc in range(1, ws.max_column + 1):
                    if ws.cell(hr, cc).value == key_header:
                        for r in range(hr + 1, ws.max_row + 1):
                            if ws.cell(r, cc).value == key_value:
                                return ws.cell(r, hc)
    return None


def locate(wb, sheet, header):
    for row in wb[sheet].iter_rows():
        for c in row:
            if c.value == header:
                return c
    return None


# ----------------------------------------------------------------- logical table scanner
def _is_note_cell(c):
    if not isinstance(c.value, str) or c.value.startswith("="):
        return False
    f = c.font
    return bool(f is not None and (f.i or (f.b and (f.sz or 0) >= 14)))


def scan_regions(ws):
    """Return dict(regions=[(r1,c1,r2,c2,ncells)], notes_rows=[...], native_tables=n, embedded_headers=[rows]).

    Notes/title = the contiguous block at the top of the sheet (terminated by the first blank row) in which every
    row holds exactly ONE populated cell that is a string constant in italic or title font.
    Everything else populated (plus the area of native tables and merged ranges) is clustered by 8-neighbour
    connectivity; each cluster is one LOGICAL table. A blank row or column between blocks separates them.
    """
    cells = {}
    for row in ws.iter_rows():
        for c in row:
            if c.value is not None:
                cells[(c.row, c.column)] = c
    if not cells:
        return dict(regions=[], note_rows=[], native=0, embedded=[])
    rows_used = sorted({r for r, _ in cells})
    note_rows = []
    r = rows_used[0]
    while True:
        rc = [cc for (rr, cc) in cells if rr == r]
        if len(rc) == 1 and _is_note_cell(cells[(r, rc[0])]):
            note_rows.append(r)
            r += 1
            continue
        break
    pop = {k for k in cells if k[0] not in note_rows}
    for t in ws.tables.values():
        a, b, c2, d = range_boundaries(t.ref)
        for rr in range(b, d + 1):
            for cc in range(a, c2 + 1):
                pop.add((rr, cc))
    for m in ws.merged_cells.ranges:
        for rr in range(m.min_row, m.max_row + 1):
            for cc in range(m.min_col, m.max_col + 1):
                pop.add((rr, cc))
    seen, regions = set(), []
    for start in sorted(pop):
        if start in seen:
            continue
        q = deque([start])
        seen.add(start)
        comp = [start]
        while q:
            r0, c0 = q.popleft()
            for dr in (-1, 0, 1):
                for dc in (-1, 0, 1):
                    nb = (r0 + dr, c0 + dc)
                    if nb in pop and nb not in seen:
                        seen.add(nb)
                        q.append(nb)
                        comp.append(nb)
        rs = [p[0] for p in comp]
        cs = [p[1] for p in comp]
        regions.append((min(rs), min(cs), max(rs), max(cs), len(comp)))
    embedded = []
    for t in ws.tables.values():
        a, b, c2, d = range_boundaries(t.ref)
        for rr in range(b + 1, d + 1):
            filled = sum(1 for cc in range(a, c2 + 1)
                         if ws.cell(rr, cc).fill is not None and ws.cell(rr, cc).fill.fgColor is not None
                         and ws.cell(rr, cc).fill.fgColor.rgb == HDR_FILL and ws.cell(rr, cc).font.b)
            if filled >= 2:
                embedded.append(rr)
    return dict(regions=regions, note_rows=note_rows, native=len(ws.tables), embedded=embedded)


def table_violations(path):
    """List (sheet, state, problem) for every sheet that is not exactly one logical table."""
    wb = load_workbook(path)
    out, info = [], {}
    for ws in wb.worksheets:
        s = scan_regions(ws)
        info[ws.title] = s
        n = len(s["regions"])
        if n != 1:
            out.append((ws.title, ws.sheet_state, f"{n} populated regions"))
        if s["native"] != 1:
            out.append((ws.title, ws.sheet_state, f"{s['native']} native Table objects"))
        if s["embedded"]:
            out.append((ws.title, ws.sheet_state, f"embedded header rows {s['embedded']}"))
    return out, info


# ----------------------------------------------------------------- main
def main():
    TMP.mkdir(exist_ok=True)
    sys.path.insert(0, str(ROOT))
    import build_layout_prototype_v3 as B

    wb = load_workbook(SRC)
    expected = [s[0] for s in B.SHEETS]
    cls_of = {s[0]: s[1] for s in B.SHEETS}

    # ---------------------------------------------------------------- structure
    rec("S1 required sheets present, in order", wb.sheetnames == expected, f"{len(wb.sheetnames)} sheets")
    required_splits = {
        "Ingredients Master": ["Ingredients Master", "Supplier Price Master"],
        "Material Unit Cost": ["Price Applicability Calc", "Material Unit Cost"],
        "Recipe Cost": ["Recipe Line Cost", "Recipe Unit Cost"],
        "Product and SKU Master": ["Physical Product Master", "Selling SKU Master", "SKU Composition", "Packaging Composition"],
        "Trading and Events Master": ["Supplier Master", "Sales Channel Master", "Activity Master", "Supply Pool Master"],
        "Cost Drivers": ["Labour Master", "Monthly Production Drivers", "Standard Product Drivers"],
        "Unit Production Cost": ["Standard UPC", "Forecast UPC", "Sellable Unit Cost", "Packaging Cost Calc"],
        "COGS": ["Sales Quantity Expansion", "Product Quantity Calc", "Product COGS Calc", "Sale Packaging Calc", "COGS Summary"],
        "Support": ["Assumptions", "Navigation", "Start Here", "ID Dictionary", "List Codes", "List Units", "List Months"],
    }
    missing = [(k, s) for k, v in required_splits.items() for s in v if s not in wb.sheetnames]
    rec("S2 every owner-required split exists as its own sheet", not missing,
        f"{sum(len(v) for v in required_splits.values())} required sheets; missing={missing}")

    viol, info = table_violations(SRC)
    states = {ws.title: ws.sheet_state for ws in wb.worksheets}
    rec("T1 ONE SHEET ONE TABLE: every sheet (hidden included) has exactly one populated region",
        not viol, f"{len(wb.worksheets)} sheets scanned, hidden={[s for s, st in states.items() if st != 'visible']}; violations={viol}")
    rec("T2 exactly one native Excel Table per sheet, covering the single logical region",
        all(info[s]["native"] == 1 and len(info[s]["regions"]) == 1 for s in info), "")
    cover_bad = []
    for ws in wb.worksheets:
        t = list(ws.tables.values())[0]
        a, b, c2, d = range_boundaries(t.ref)
        r1, c1, r2, c2r, _ = info[ws.title]["regions"][0]
        if not (r1 <= b and c1 <= a and r2 == d and c2r == c2):
            cover_bad.append((ws.title, t.ref, (r1, c1, r2, c2r)))
    rec("T3 native Table lies inside, and ends where, the logical region (no cells beyond the table)", not cover_bad, str(cover_bad[:3]))
    hid = []
    for ws in wb.worksheets:
        hr = [r for r, d in ws.row_dimensions.items() if d.hidden]
        hc = [c for c, d in ws.column_dimensions.items() if d.hidden]
        if hr or hc:
            hid.append((ws.title, hr[:3], hc[:3]))
    rec("T4 no hidden rows or columns", not hid, str(hid))

    dup_hdr, merged_in_table = [], []
    for ws in wb:
        for t in ws.tables.values():
            a, b, c, d = range_boundaries(t.ref)
            hdrs = [ws.cell(b, cc).value for cc in range(a, c + 1)]
            if len(set(hdrs)) != len(hdrs) or any(not isinstance(h, str) or not h for h in hdrs):
                dup_hdr.append((ws.title, t.name))
            for m in ws.merged_cells.ranges:
                if not (m.max_row < b or m.min_row > d or m.max_col < a or m.min_col > c):
                    merged_in_table.append((ws.title, t.name, str(m)))
    rec("S3 Excel Tables have unique non-empty headers; no merged cells inside a table body", not dup_hdr and not merged_in_table,
        f"{len(wb.worksheets)} tables; problems={dup_hdr}, merged={merged_in_table}")
    names = [t.name for ws in wb for t in ws.tables.values()]
    rec("S4 table names unique", len(names) == len(set(names)), f"{len(names)} tables")
    ndv = sum(len(ws.data_validations.dataValidation) for ws in wb)
    nlist = sum(1 for ws in wb for dv in ws.data_validations.dataValidation if dv.type == "list")
    rec("S5 Data Validation rules present", ndv > 60 and nlist > 40, f"{ndv} rules ({nlist} dropdown lists)")
    forbidden, formulas = [], 0
    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    formulas += 1
                    if re.search(r"\b(INDIRECT|OFFSET|XLOOKUP|LET|LAMBDA|FILTER)\(", c.value, re.I):
                        forbidden.append((ws.title, c.coordinate))
    rec("S6 no INDIRECT/OFFSET/XLOOKUP/dynamic-array functions", not forbidden, f"{formulas} formulas; {forbidden[:5]}")
    tabcol = {ws.title: (ws.sheet_properties.tabColor.rgb if ws.sheet_properties.tabColor else None) for ws in wb}
    bad_tab = [(s, tabcol[s]) for s in expected if tabcol[s] != "00" + B.CLASS_TAB[cls_of[s]]]
    rec("S7 tab colour matches worksheet class", not bad_tab, str(bad_tab[:4]))
    dn = {n: wb.defined_names[n].attr_text for n in wb.defined_names}
    need = {B.CT_SCEN, B.CT_ASOF, B.CT_START, B.CT_REP, B.CT_KEY}
    rec("S8 control named ranges defined and point at Assumptions", need <= set(dn) and all("Assumptions" in dn[n] for n in need), str(dn))
    refs_to_old = []
    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    for m in re.finditer(r"'([^']+)'!", c.value):
                        if m.group(1) not in wb.sheetnames:
                            refs_to_old.append((ws.title, c.coordinate, m.group(1)))
    rec("S9 every cross-sheet reference points to an existing v3 sheet (no stale v2 sheet names)", not refs_to_old, str(refs_to_old[:5]))

    # ---------------------------------------------------------------- navigation / register
    nav = wb["Navigation"]
    t = list(nav.tables.values())[0]
    a, b, c2, d = range_boundaries(t.ref)
    hdr = {nav.cell(b, cc).value: cc for cc in range(a, c2 + 1)}
    rows = []
    for r in range(b + 1, d + 1):
        if nav.cell(r, a).value:
            rows.append({h: nav.cell(r, cc).value for h, cc in hdr.items()} | {"_cell": nav.cell(r, a)})
    nav_names = [r["Worksheet (click to open)"] for r in rows]
    rec("N1 Navigation lists every worksheet exactly once", sorted(nav_names) == sorted(wb.sheetnames) and len(nav_names) == len(set(nav_names)),
        f"{len(nav_names)} rows vs {len(wb.sheetnames)} sheets")
    bad = []
    for r in rows:
        s = r["Worksheet (click to open)"]
        if s not in wb.sheetnames:
            bad.append((s, "missing sheet"))
            continue
        tname = list(wb[s].tables.values())[0].name
        if r["Table name"] != tname:
            bad.append((s, "table name", r["Table name"], tname))
        if r["Class"] != cls_of.get(s):
            bad.append((s, "class"))
        if r["Logical tables on sheet"] != len(info[s]["regions"]):
            bad.append((s, "logical table count", r["Logical tables on sheet"], len(info[s]["regions"])))
        if not r["Primary key"] or not r["Row granularity"] or not r["Purpose"]:
            bad.append((s, "incomplete register"))
        h = r["_cell"].hyperlink
        if h is None or (h.location or h.target or "").replace("#", "").split("!")[0].strip("'") != s:
            bad.append((s, "hyperlink", getattr(h, "location", None) or getattr(h, "target", None)))
    rec("N2 register complete: class, table name, purpose, granularity, primary key, logical-table count (=scanned), working hyperlink",
        not bad, str(bad[:5]))
    backs = []
    for ws in wb:
        h = ws["B4"].hyperlink
        want = "Start Here" if ws.title == "Navigation" else "Navigation"
        loc = (h.location or h.target or "") if h else ""
        if want not in loc:
            backs.append((ws.title, loc))
    rec("N3 every sheet has a back-link in B4 (Navigation, or Start Here for Navigation)", not backs, str(backs[:4]))
    # upstream column vs formula scan
    known = set(wb.sheetnames)
    mism = []
    for r in rows:
        s = r["Worksheet (click to open)"]
        if s in ("Start Here", "Navigation", "ID Dictionary"):
            continue
        refs = set()
        for row in wb[s].iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    for m in re.finditer(r"'([^']+)'!", c.value):
                        if m.group(1) in known and m.group(1) != s:
                            refs.add(m.group(1))
                    if "Ctl_" in c.value and s != "Assumptions":
                        refs.add("Assumptions")
        for dv in wb[s].data_validations.dataValidation:
            for m in re.finditer(r"'([^']+)'!", dv.formula1 or ""):
                if m.group(1) in known and m.group(1) != s:
                    refs.add(m.group(1))
        listed = set() if r["Upstream sheets (derived from formulas and dropdowns)"] == "-" else set(
            x.strip() for x in r["Upstream sheets (derived from formulas and dropdowns)"].split(","))
        if refs != listed:
            mism.append((s, sorted(refs ^ listed)))
    rec("N4 register upstream dependencies equal dependencies re-derived from formulas, Ctl_ names and dropdown sources", not mism, str(mism[:4]))
    idd = wb["ID Dictionary"]
    idtext = " ".join(str(c.value) for row in idd.iter_rows() for c in row if c.value)
    id_sheets = {s for s in wb.sheetnames if s in idtext}
    rec("N5 ID Dictionary names the v3 owning sheets", {"Supplier Master", "Supplier Price Master", "Recipe Composition", "Physical Product Master",
                                                         "Selling SKU Master", "SKU Composition", "Packaging Composition", "Production Plan",
                                                         "Sales Plan", "Assumptions", "Labour Master"} <= id_sheets, f"{len(id_sheets)} v3 sheets referenced")

    # ---------------------------------------------------------------- colour audit
    BLUE, GREEN, BLACK = "000000FF", "00008000", "00000000"
    viol_c, nblue, ngreen, nblack = [], 0, 0, 0
    for ws in wb:
        if cls_of[ws.title] == "GUIDE":
            continue
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if v is None or c.font is None:
                    continue
                col = c.font.color.rgb if c.font.color is not None and c.font.color.type == "rgb" else None
                if isinstance(v, str) and v.startswith("="):
                    if col == BLUE:
                        viol_c.append((ws.title, c.coordinate, "formula in blue"))
                    if col == GREEN and re.search(r"[*+]|SUM|COUNT|MAX|MIN|ROUND", v.replace('"+"', "")):
                        viol_c.append((ws.title, c.coordinate, "green cell has arithmetic/aggregation"))
                    ngreen += col == GREEN
                    nblack += col == BLACK
                elif isinstance(v, (int, float, dt.date, dt.datetime)) and not isinstance(v, bool):
                    if col == BLUE:
                        nblue += 1
                    else:
                        viol_c.append((ws.title, c.coordinate, f"numeric/date constant not blue ({col})"))
    rec("C1 colour audit: constants blue, formulas green/black, green = retrieval only", not viol_c,
        f"blue constants={nblue}, green formulas={ngreen}, black formulas={nblack}; violations={viol_c[:8]}")

    # ---------------------------------------------------------------- recalc
    rc = recalc(SRC)
    v = load_workbook(rc, data_only=True)
    errs = [(ws.title, c.coordinate, c.value) for ws in v for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]
    rec("R1 LibreOffice recalculation: no #-errors or Err: values anywhere", not errs, str(errs[:5]))
    nf = [(ws.title, c.coordinate) for ws in v for row in ws.iter_rows() for c in row if isinstance(c.value, str) and c.value == "NOT FOUND"]
    rec("R2 no unresolved lookups (NOT FOUND)", not nf, str(nf[:5]))

    # ---------------------------------------------------------------- dropdown membership
    def resolve_name(f1):
        return dn.get(f1, f1)

    bad_members, checked, sources = [], 0, set()
    for ws in wb:
        wv = v[ws.title]
        for dv in ws.data_validations.dataValidation:
            if dv.type != "list":
                continue
            f1 = resolve_name((dv.formula1 or "").lstrip("="))
            if f1.startswith('"'):
                allowed = {x.strip() for x in f1.strip('"').split(",")}
            else:
                m = re.match(r"^(?:'([^']+)'|([A-Za-z0-9_]+))!(\$?[A-Z]+\$?\d+:\$?[A-Z]+\$?\d+)$", f1)
                if not m:
                    bad_members.append((ws.title, str(dv.sqref), f"unparsed {f1}"))
                    continue
                sh = m.group(1) or m.group(2)
                sources.add(sh)
                a, b, c2, d = range_boundaries(m.group(3).replace("$", ""))
                allowed = {v[sh].cell(r, cc).value for r in range(b, d + 1) for cc in range(a, c2 + 1)} - {None, ""}
            for rng in str(dv.sqref).split():
                a, b, c2, d = range_boundaries(rng)
                for r in range(b, d + 1):
                    for cc in range(a, c2 + 1):
                        val = wv.cell(r, cc).value
                        if val in (None, ""):
                            continue
                        checked += 1
                        ok = any(isinstance(x, dt.datetime) and x == val for x in allowed) if isinstance(val, dt.datetime) else val in allowed
                        if not ok:
                            bad_members.append((ws.title, wv.cell(r, cc).coordinate, val))
    rec("D1 every example dropdown value is a member of its dropdown source (sources re-pointed to v3 sheets)", not bad_members,
        f"{checked} values checked; failures={bad_members[:6]}")
    allowed_src = {s for s in wb.sheetnames if cls_of[s] in ("DATA", "SUPPORT")}
    rec("D2 every dropdown source lives on a DATA or SUPPORT sheet (never on a calc/output sheet)", sources <= allowed_src, str(sorted(sources - allowed_src)))
    cal_src = {s for s in sources if s.startswith("List ") or s in ("List Codes",)}
    rec("D3 dedicated List* sheets serve as dropdown sources", {"List Codes", "List Units", "List Months", "List Recipe Inputs", "List Packaging Targets"} <= sources,
        str(sorted(sources)))

    # ---------------------------------------------------------------- expected numbers
    price = {"MAT-001": 22.5 / 5, "MAT-002": 18 / 10, "MAT-003": 28 / 2, "MAT-004": 9.6, "MAT-005": 18, "MAT-006": 25,
             "MAT-007": 0, "MAT-009": 8, "MAT-010": 40, "MAT-011": 9}
    cp = dict(price)
    bu = {"MAT-001": 1000, "MAT-002": 1000, "MAT-003": 1000, "MAT-004": 12, "MAT-005": 100, "MAT-006": 500, "MAT-007": 1000,
          "MAT-009": 100, "MAT-010": 50, "MAT-011": 50}
    yl = {"MAT-004": 0.9}
    cu = {k: cp[k] / bu[k] / yl.get(k, 1) for k in cp}
    skin = (120 * cu["MAT-001"] + 40 * cu["MAT-002"] + 100 * cu["MAT-007"]) / 10
    fill = (150 * cu["MAT-003"] + 50 * cu["MAT-002"]) / 10
    dm = {"PRD-001": (10 * skin + 10 * fill + 10 * cu["MAT-004"]) / 10, "PRD-002": (10 * skin + 10 * fill + 8 * cu["MAT-005"]) / 10,
          "PRD-003": (20 * cu["MAT-006"] + 2000 * cu["MAT-007"]) / 10}
    hrs = {"PRD-001": 0.03, "PRD-002": 0.03, "PRD-003": 0.02}
    voh = {"PRD-001": 0.05, "PRD-002": 0.05, "PRD-003": 0.02}
    gross = {"PRD-001": 62, "PRD-002": 40, "PRD-003": 32}
    abn = {"PRD-001": 2, "PRD-002": 0, "PRD-003": 0}
    yld = {"PRD-001": .95, "PRD-002": .95, "PRD-003": 1.0}
    pack = {"PRD-001": .08, "PRD-002": .08, "PRD-003": .18}
    payroll = 5 * 24
    sh = sum(hrs[p] * gross[p] for p in gross)
    tg = sum(gross.values())
    foh_u = 300 / max(tg, 200)
    fupc = {p: dm[p] + payroll * hrs[p] / sh + voh[p] + foh_u for p in gross}
    sellq = {p: int(round((gross[p] - abn[p]) * yld[p], 6)) for p in gross}
    sold = {"PRD-001": 30 + 2 * 8, "PRD-002": 18 + 2 * 8, "PRD-003": 30}
    disp = {p: max(sellq[p] - sold[p], 0) for p in gross}
    mfg = {p: (gross[p] - abn[p]) * fupc[p] / sellq[p] for p in gross}
    absorbed = sum(gross[p] * fupc[p] for p in gross)
    abncost = sum(abn[p] * fupc[p] for p in gross)
    soldm = sum(sold[p] * mfg[p] for p in gross)
    soldp = sum(sold[p] * pack[p] for p in gross)
    dispm = sum(disp[p] * mfg[p] for p in gross)
    dispp = sum(disp[p] * pack[p] for p in gross)
    salep = 8 * 0.8
    unabs = 300 - 300 / max(tg, 200) * tg
    cogs = soldm + soldp + salep + dispm + dispp + abncost + unabs

    def val(sheet, header, keyh, keyv, wbk=None):
        c = find_cell(wbk or v, sheet, header, keyh, keyv)
        return None if c is None else c.value

    checks = []
    for p in gross:
        checks.append((f"DM {p}", val("Standard UPC", "Direct materials", "Product ID", p), dm[p]))
        checks.append((f"forecast gross UPC {p}", val("Forecast UPC", "Gross manufacturing unit cost (forecast)", "Product ID", p), fupc[p]))
        checks.append((f"sellable qty {p}", val("Sellable Unit Cost", "Planned sellable quantity", "Product ID", p), sellq[p]))
        checks.append((f"sold qty {p}", val("Product Quantity Calc", "Approved sold quantity (from SKU composition)", "Product ID", p), sold[p]))
        checks.append((f"disposed {p}", val("Product Quantity Calc", "Unsold sellable units disposed", "Product ID", p), disp[p]))

    def line(label_start):
        for r in range(1, v["COGS Summary"].max_row + 1):
            x = v["COGS Summary"].cell(r, 2).value
            if x and str(x).startswith(label_start):
                return v["COGS Summary"].cell(r, 4).value
        return None

    checks += [("T4 A absorbed", line("A. Manufacturing cost absorbed"), absorbed), ("T4 D sold mfg", line("D. Sold manufacturing"), soldm),
               ("T4 K unabsorbed FOH", line("K. Unabsorbed"), unabs), ("T4 L total COGS", line("L. Total COGS"), cogs)]
    bad = [(n, a, e) for n, a, e in checks if a is None or abs(a - e) > 1e-6]
    rec("E1 recalculated values match independent Python computation", not bad, f"{len(checks)} figures; mismatches={bad}")
    rec("E1b Total COGS Jan 2026 = 538.15", abs(line("L. Total COGS") - 538.15) < 0.005, f"{line('L. Total COGS')}")
    rec("E2 missing price != confirmed zero",
        val("Material Unit Cost", "Price status", "Material ID", "MAT-008") == "MISSING PRICE"
        and val("Material Unit Cost", "Price status", "Material ID", "MAT-007") == "CONFIRMED ZERO"
        and val("Material Unit Cost", "Cost per usable base unit", "Material ID", "MAT-007") == 0, "")
    rec("E3 effective-dated selection: old price record not used",
        val("Material Unit Cost", "Purchase price", "Material ID", "MAT-001") == 22.5, "MAT-001 uses PRC-001 not PRC-001-OLD")
    rec("E4 company COGS reconciliation reads OK", val("COGS Summary", "Validation", "Line", "L. Total COGS for the month (H + I + J + K)") == "OK", "")

    # ---------------------------------------------------------------- v2 == v3
    ref_dir = TMP / "v2"
    ref_dir.mkdir(exist_ok=True)
    shutil.copy(V2, ref_dir / V2.name)
    v2rc = recalc(ref_dir / V2.name)
    w2 = load_workbook(v2rc, data_only=True)
    prods = ["PRD-001", "PRD-002", "PRD-003"]
    mats = [f"MAT-{i:03d}" for i in range(1, 12)]
    rcps = [f"RCP-{i:03d}" for i in range(1, 6)]
    pairs = []

    def add(label, s2, h2, k2h, s3, h3, k3h, keys):
        for k in keys:
            pairs.append((f"{label} {k}", val(s2, h2, k2h, k, w2), val(s3, h3, k3h, k)))

    add("material cost per usable base unit", "Material Unit Cost", "Cost per usable base unit", "Material ID", "Material Unit Cost", "Cost per usable base unit", "Material ID", mats)
    add("material price status", "Material Unit Cost", "Price status", "Material ID", "Material Unit Cost", "Price status", "Material ID", mats)
    add("recipe cost per output unit", "Recipe Cost", "Cost per output unit", "Recipe ID", "Recipe Unit Cost", "Cost per output unit", "Recipe ID", rcps)
    add("recipe batch cost", "Recipe Cost", "Total cost per batch", "Recipe ID", "Recipe Unit Cost", "Total cost per batch", "Recipe ID", rcps)
    add("DM", "Unit Production Cost", "Direct materials", "Product ID", "Standard UPC", "Direct materials", "Product ID", prods)
    add("standard gross UPC", "Unit Production Cost", "Gross manufacturing unit cost (standard)", "Product ID", "Standard UPC", "Gross manufacturing unit cost (standard)", "Product ID", prods)
    add("forecast gross UPC", "Unit Production Cost", "Gross manufacturing unit cost (forecast)", "Product ID", "Forecast UPC", "Gross manufacturing unit cost (forecast)", "Product ID", prods)
    add("standard sellable UPC", "Unit Production Cost", "Standard sellable UPC", "Product ID", "Sellable Unit Cost", "Standard sellable UPC", "Product ID", prods)
    add("forecast sellable UPC", "Unit Production Cost", "Forecast sellable UPC", "Product ID", "Sellable Unit Cost", "Forecast sellable UPC", "Product ID", prods)
    add("sellable qty", "Unit Production Cost", "Planned sellable quantity", "Product ID", "Sellable Unit Cost", "Planned sellable quantity", "Product ID", prods)
    for hdr_ in ["Approved sold quantity (from SKU composition)", "Unsold sellable units disposed", "Shortage (sold above sellable)", "Normal defects"]:
        add(hdr_, "COGS", hdr_, "Product ID", "Product Quantity Calc", hdr_, "Product ID", prods)
    for hdr_ in ["Manufacturing cost absorbed", "Abnormal loss cost (expensed)", "Sold manufacturing cost", "Sold production-stage packaging",
                 "Disposal manufacturing cost", "Disposal production-stage packaging", "Normal defect cost (memo, already absorbed)"]:
        add(hdr_, "COGS", hdr_, "Product ID", "Product COGS Calc", hdr_, "Product ID", prods)
    add("sale packaging cost", "COGS", "Sale-stage packaging cost", "Selling SKU ID", "Sale Packaging Calc", "Sale-stage packaging cost", "Selling SKU ID",
        ["SKU-001", "SKU-002", "SKU-003", "SKU-004"])
    labels = ["A. Manufacturing cost absorbed into production", "B. Less: abnormal loss expensed", "C. Cost allocated to sellable units (A - B)",
              "D. Sold manufacturing cost", "E. Disposal manufacturing cost (unsold sellable units)", "F. Sold production-stage packaging",
              "G. Sale-stage packaging (SKU level)", "H. Cost of units sold (D + F + G)", "I. Disposal of unsold units (E + disposal packaging)",
              "J. Abnormal loss (B)", "K. Unabsorbed fixed overhead", "L. Total COGS for the month (H + I + J + K)"]
    for lb in labels:
        pairs.append((f"company line {lb[:2]}", val("COGS", "Amount (CAD)", "Line", lb, w2), val("COGS Summary", "Amount (CAD)", "Line", lb)))
    pairs.append(("company reconciliation status", val("COGS", "Validation", "Line", labels[-1], w2), val("COGS Summary", "Validation", "Line", labels[-1])))
    badp = [(n, a, b_) for n, a, b_ in pairs if a is None or b_ is None or (abs(a - b_) > 1e-9 if isinstance(a, (int, float)) and isinstance(b_, (int, float)) else a != b_)]
    rec("V1 v3 results equal v2 results (Jan 2026 base): materials, recipes, UPC, quantities, COGS lines", not badp,
        f"{len(pairs)} figures compared; mismatches={badp[:6]}; v2 Total COGS={val('COGS','Amount (CAD)','Line',labels[-1],w2)} v3={line('L. Total COGS')}")

    # ---------------------------------------------------------------- scenario mutations
    def get(w, sheet, header, keyh, keyv):
        return val(sheet, header, keyh, keyv, w)

    ah = locate(wb, "Assumptions", "Value")
    rep_addr = f"{ah.column_letter}{ah.row + 1 + 3}"
    m1 = load_workbook(mutate("feb", [("Assumptions", rep_addr, dt.datetime(2026, 2, 1))]), data_only=True)
    errs = [(ws.title, c.coordinate, c.value) for ws in m1 for row in ws.iter_rows() for c in row if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]
    feb = get(m1, "COGS Summary", "Amount (CAD)", "Line", labels[-1])
    fg = get(m1, "Monthly Production Quantity", "Planned gross production", "Product ID", "PRD-001")
    m1v2 = load_workbook(mutate("feb_v2", [("Start Here", "C8", dt.datetime(2026, 2, 1))], base=V2), data_only=True)
    feb2 = get(m1v2, "COGS", "Amount (CAD)", "Line", labels[-1])
    rec("M1 reporting month Feb 2026: no errors, equals v2 Feb result", not errs and isinstance(feb, (int, float)) and fg == 30 and feb2 is not None and abs(feb - feb2) < 1e-9,
        f"errors={errs[:3]} v3 total COGS={feb} v2={feb2} strawberry gross={fg}")

    pc = locate(wb, "Supplier Price Master", "Purchase price")
    m2 = load_workbook(mutate("miss", [("Supplier Price Master", f"{pc.column_letter}{pc.row + 1}", None)]), data_only=True)
    st = get(m2, "Material Unit Cost", "Price status", "Material ID", "MAT-001")
    rv = get(m2, "Recipe Unit Cost", "Validation", "Recipe ID", "RCP-003")
    uv = get(m2, "Sellable Unit Cost", "Validation", "Product ID", "PRD-001")
    cv = get(m2, "COGS Summary", "Validation", "Line", labels[-1])
    rec("M2 missing price propagates: MISSING PRICE > recipe INVALID > UPC INVALID > COGS NOT READY (across split sheets)",
        st == "MISSING PRICE" and rv == "INVALID" and uv == "INVALID" and cv == "NOT READY", f"status={st} recipe={rv} upc={uv} cogs={cv}")

    appr = locate(wb, "Sales Plan", "Approved forecast selling quantity")
    m3 = load_workbook(mutate("appr", [("Sales Plan", f"{appr.column_letter}{appr.row + 2}", 99)]), data_only=True)
    v3_ = get(m3, "Sales Plan", "Validation", "Sales plan ID", "SP-002")
    rec("M3 approved > requested flagged", v3_ == "APPROVED > REQUESTED", str(v3_))

    q = locate(wb, "SKU Composition", "Physical quantity per selling unit")
    m4 = load_workbook(mutate("box3", [("SKU Composition", f"{q.column_letter}{q.row + 3}", 3)]), data_only=True)
    ss = get(m4, "Product Quantity Calc", "Approved sold quantity (from SKU composition)", "Product ID", "PRD-001")
    rec("M4 SKU composition (not a hardcoded x4) drives sold quantity", ss == 30 + 3 * 8, f"strawberry sold = {ss} (expect 54)")

    req = locate(wb, "Sales Plan", "Requested selling quantity")
    m5 = load_workbook(mutate("short", [("Sales Plan", f"{req.column_letter}{req.row + 1}", 100), ("Sales Plan", f"{appr.column_letter}{appr.row + 1}", 100)]), data_only=True)
    sv = get(m5, "Product Quantity Calc", "Validation", "Product ID", "PRD-001")
    cv = get(m5, "COGS Summary", "Validation", "Line", labels[-1])
    rec("M5 sold above sellable flagged as shortage and blocks COGS readiness", isinstance(sv, str) and sv.startswith("SHORTAGE") and cv == "NOT READY", f"qty validation={sv}; cogs={cv}")

    pcol = locate(wb, "Sales Plan", "Supply pool (only if the event has several)")
    m6 = load_workbook(mutate("pool", [("Sales Plan", f"{pcol.column_letter}{pcol.row + 5}", None)]), data_only=True)
    pv = get(m6, "Sales Plan", "Validation", "Sales plan ID", "SP-005")
    pv0 = get(v, "Sales Plan", "Validation", "Sales plan ID", "SP-005")
    pa = get(v, "Sales Plan", "Supply pool ID used", "Sales plan ID", "SP-001")
    rec("M6 supply pool auto-retrieved when unique, selection required when ambiguous", pa == "POOL-001" and pv0 == "OK" and pv == "SELECT POOL", f"auto={pa}; picked={pv0}; removed={pv}")

    # price applicability: change as-of date to before the new price (PRC-001-OLD should apply)
    asof_addr = f"{ah.column_letter}{ah.row + 1 + 1}"
    m7 = load_workbook(mutate("asof", [("Assumptions", asof_addr, dt.datetime(2025, 6, 1))]), data_only=True)
    old = get(m7, "Material Unit Cost", "Purchase price", "Material ID", "MAT-001")
    rec("M7 as-of date change selects the older effective-dated price (Price Applicability Calc > Material Unit Cost)", old not in (None, 22.5) and isinstance(old, (int, float)), f"MAT-001 purchase price at 2025-06-01 = {old}")

    # ---------------------------------------------------------------- verifier self-tests (scanner must catch violations)
    neg, _ = table_violations(V2)
    rec("X1 verifier REJECTS the v2 workbook (stacked tables on multiple sheets)", len(neg) >= 6, f"{len({n[0] for n in neg})} v2 sheets violate: {sorted({n[0] for n in neg})}")

    def synth(name, fn):
        w = load_workbook(SRC)
        fn(w)
        p = TMP / f"syn_{name}.xlsx"
        w.save(p)
        res, _ = table_violations(p)
        return res

    def stacked(w):
        ws = w["Supplier Master"]
        for i in range(3):
            ws.cell(18, 2 + i, f"h{i}").font = Font(bold=True)
            ws.cell(19, 2 + i, i)
    def beside(w):
        ws = w["Labour Master"]
        for r in range(9, 12):
            ws.cell(r, 10, "x")
    def hidden_two(w):
        ws = w.create_sheet("Hidden Helper")
        ws.sheet_state = "hidden"
        ws["B2"] = "a"
        ws["B3"] = "b"
        ws["B10"] = "c"
        ws["B11"] = "d"
    def hidden_very(w):
        ws = w.create_sheet("VeryHidden Calc")
        ws.sheet_state = "veryHidden"
        ws["A1"] = 1
        ws["D5"] = 2
    def second_native(w):
        ws = w["Sales Channel Master"]
        ws["B30"], ws["C30"] = "k", "v"
        ws["B31"], ws["C31"] = 1, 2
        ws.add_table(Table(displayName="tblSecond", ref="B30:C31"))
    def below_note_like(w):
        ws = w["Activity Master"]
        ws["B20"] = "Helper: values for something"
        ws["B20"].font = Font(italic=True)
    def abutting(w):
        ws = w["Supplier Master"]
        t = list(ws.tables.values())[0]
        a, b, c2, d = range_boundaries(t.ref)
        for cc in range(a, c2 + 1):
            cell = ws.cell(d, cc)
            cell.value = "H"
            cell.font = Font(bold=True)
            from openpyxl.styles import PatternFill
            cell.fill = PatternFill("solid", fgColor="E8F0E8")
    cases = {"stacked below with gap": stacked, "block beside table": beside, "hidden sheet with two blocks": hidden_two,
             "veryHidden sheet with two blocks": hidden_very, "second native Table object": second_native, "note-like helper block below table": below_note_like,
             "header row abutting inside body": abutting}
    caught = {k: bool(synth(k.replace(' ', '_'), fn)) for k, fn in cases.items()}
    rec("X2 verifier detects every synthetic multi-table violation (stacked, beside, hidden, veryHidden, second native, note-like block, embedded header)",
        all(caught.values()), json.dumps(caught))
    cl = synth("clean", lambda w: None)
    rec("X3 verifier does not flag the unmodified v3 workbook (no false positives)", not cl, str(cl))

    n_pass = sum(1 for r in RESULTS if r[1] == "PASS")
    print(f"\n{n_pass}/{len(RESULTS)} PASS")
    out = ROOT / "layout-design-v3" / "verification_results.json"
    out.parent.mkdir(exist_ok=True)
    out.write_text(json.dumps([dict(check=a, status=b, detail=c) for a, b, c in RESULTS], indent=2))
    shutil.copy(rc, TMP / "recalculated_by_libreoffice.xlsx")
    sys.exit(0 if n_pass == len(RESULTS) else 1)


if __name__ == "__main__":
    main()
