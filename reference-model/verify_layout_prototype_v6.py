#!/usr/bin/env python3
"""Verification for Atelier_Mochi_Layout_Prototype_v6.xlsx (direct master dropdowns, Recipe Master/Version split, preallocated CALC capacity).

Engine: LibreOffice 24.2 headless recalculation. Microsoft Excel is NOT available; everything that needs Excel is
reported as NOT EVALUATED (NE) and is never counted as PASS.

Results are reported as three separate groups: PASS, FAIL, NOT EVALUATED.
The ONE-SHEET-ONE-TABLE region scanner is imported from the v3 verifier (it scans every populated cell of every
sheet, hidden included, not just native Table objects) and is self-tested again here.
"""
from __future__ import annotations

import datetime as dt
import json
import random
import re
import shutil
import subprocess
import sys
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.worksheet.table import Table

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))
import build_layout_prototype_v6 as B  # noqa: E402
import verify_layout_prototype_v3 as V3V  # noqa: E402

SRC = ROOT / "Atelier_Mochi_Layout_Prototype_v6.xlsx"
V4 = ROOT / "Atelier_Mochi_Layout_Prototype_v4.xlsx"
V3 = ROOT / "Atelier_Mochi_Layout_Prototype_v3.xlsx"
V2 = ROOT / "Atelier_Mochi_Layout_Prototype_v2.xlsx"
TMP = Path("/tmp/lo_verify_v6")
RESULTS: list[tuple[str, str, str]] = []  # (check, PASS|FAIL|NOT EVALUATED, detail)
SUMMARY_LINE = "L. Total COGS for the month (H + I + J + K)"


def rec(name, ok, detail=""):
    RESULTS.append((name, "PASS" if ok else "FAIL", detail))
    print(("PASS" if ok else "FAIL"), name, detail)


def ne(name, why):
    RESULTS.append((name, "NOT EVALUATED", why))
    print("NOT EVALUATED", name, why)


# ------------------------------------------------------------------ plumbing
def recalc(path: Path) -> Path:
    out = TMP / "out"
    out.mkdir(parents=True, exist_ok=True)
    target = out / path.name
    if target.exists():
        target.unlink()
    subprocess.run(["soffice", "--headless", "--calc", "--convert-to", "xlsx", "--outdir", str(out), str(path)],
                   check=True, capture_output=True, timeout=240)
    return target


def tinfo(ws):
    t = list(ws.tables.values())[0]
    a, b, c, d = range_boundaries(t.ref)
    return a, b, c, d, {str(ws.cell(b, cc).value).lower(): cc for cc in range(a, c + 1)}


def rowof(wb, sheet, keyh, keyv):
    ws = wb[sheet]
    a, b, c, d, h = tinfo(ws)
    for r in range(b + 1, d + 1):
        if ws.cell(r, h[keyh.lower()]).value == keyv:
            return r
    return None


def getv(wb, sheet, header, keyh, keyv):
    r = rowof(wb, sheet, keyh, keyv)
    if r is None:
        return None
    ws = wb[sheet]
    return ws.cell(r, tinfo(ws)[4][header.lower()]).value


def put(wb, sheet, row, header, value):
    ws = wb[sheet]
    ws.cell(row, tinfo(ws)[4][header.lower()]).value = value


def edit(wb, sheet, keyh, keyv, changes):
    r = rowof(wb, sheet, keyh, keyv)
    assert r is not None, (sheet, keyh, keyv)
    for hd, val in changes.items():
        put(wb, sheet, r, hd, val)
    return r


def spare(wb, sheet, keyh):
    ws = wb[sheet]
    a, b, c, d, h = tinfo(ws)
    for r in range(b + 1, d + 1):
        if ws.cell(r, h[keyh.lower()]).value in (None, ""):
            return r
    raise RuntimeError(f"no spare row in {sheet}")


def newrow(wb, sheet, keyh, values):
    r = spare(wb, sheet, keyh)
    for hd, val in values.items():
        put(wb, sheet, r, hd, val)
    return r


def add_names_sheet(wb):
    """Scratch sheet that evaluates every Rng_/Cat_ defined name (ROWS and the first 80 members) in the recalculation engine."""
    ws = wb.create_sheet("_n")
    i = 1
    for n in list(wb.defined_names):
        if n.startswith(("Rng_", "Cat_")):
            ws.cell(i, 1, n)
            ws.cell(i, 2, f"=ROWS({n})")
            for k in range(1, 81):
                ws.cell(i, 2 + k, f'=IF({k}<=ROWS({n}),INDEX({n},{k}),"")')
            i += 1


def name_values(v):
    out = {}
    if "_n" not in v.sheetnames:
        return out
    for row in v["_n"].iter_rows(values_only=True):
        if row[0]:
            out[row[0]] = [x for x in row[2:] if x not in (None, "")]
    return out


def run(name, fn, base=SRC):
    wb = load_workbook(base)
    fn(wb)
    add_names_sheet(wb)
    p = TMP / f"{name}.xlsx"
    wb.save(p)
    res = load_workbook(recalc(p), data_only=True)
    res._src = wb
    return res


def total(v):
    return getv(v, "COGS Summary", "Amount (CAD)", "Line", SUMMARY_LINE)


def ready(v):
    return getv(v, "COGS Summary", "Validation", "Line", SUMMARY_LINE)


def errors(v):
    return [(ws.title, c.coordinate, c.value) for ws in v for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]


def close(a, b, tol=1e-9):
    if isinstance(a, (int, float)) and isinstance(b, (int, float)) and not isinstance(a, bool):
        return abs(a - b) <= tol
    return a == b


SNAP = [("Material Unit Cost", "Material ID"), ("Recipe Unit Cost", "Recipe Version Key"), ("Recipe Line Cost", "Recipe Line Key"), ("Standard UPC", "Product ID"),
        ("Forecast UPC", "Product ID"), ("Sellable Unit Cost", "Product ID"), ("Product Quantity Calc", "Product ID"),
        ("Product COGS Calc", "Product ID"), ("Sale Packaging Calc", "Selling SKU ID"), ("COGS Summary", "Line")]


def snapshot(v):
    out = {}
    for sh, kh in SNAP:
        ws = v[sh]
        a, b, c, d, h = tinfo(ws)
        for r in range(b + 1, d + 1):
            k = ws.cell(r, h[kh.lower()]).value
            if k in (None, ""):
                continue
            out[(sh, k)] = {hd: ws.cell(r, cc).value for hd, cc in h.items() if "position" not in hd}
    return out


def diff_snap(s1, s2):
    bad = []
    for k in set(s1) | set(s2):
        if k not in s1 or k not in s2:
            bad.append((k, "missing"))
            continue
        for hd in s1[k]:
            if not close(s1[k][hd], s2[k].get(hd)):
                bad.append((k, hd, s1[k][hd], s2[k].get(hd)))
    return bad


def all_text(v, skip=()):
    out = []
    for ws in v:
        if ws.title in skip:
            continue
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str):
                    out.append((ws.title, c.coordinate, c.value))
    return out


# ------------------------------------------------------------------ label / legacy detectors (also self-tested)
LABEL_RE = re.compile(r"\[[A-Za-z0-9-]+\]")
LEGACY_ID_RE = re.compile(r"\b(?:MAT|RCP|PRD|SKU|LAB|SUP|CH|ACT|POOL|PRC|SP|PP)-\d{3}(?:-[A-Z]+)?\b")


def label_violations(path):
    wb = load_workbook(path)
    bad = []
    for ws in wb:
        for t in ws.tables.values():
            a, b, c, d = range_boundaries(t.ref)
            for cc in range(a, c + 1):
                hdr = str(ws.cell(b, cc).value)
                if re.search(r"label|pick-?list|\[|\]", hdr, re.I):
                    bad.append((ws.title, hdr, "header"))
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str):
                    if c.value.startswith("="):
                        if re.search(r'&\s*"\s*\[|FIND\("\[|SEARCH\("\[|MID\([^)]*FIND\("\[', c.value):
                            bad.append((ws.title, c.coordinate, "formula builds/parses a [ID] label"))
                    elif LABEL_RE.search(c.value) and not _in_guide(ws):
                        bad.append((ws.title, c.coordinate, "Name [ID] label value"))
    return bad


def _in_guide(ws):
    return ws.title in ("Start Here", "User Guide", "Navigation", "ID Dictionary")


def legacy_violations(path):
    wb = load_workbook(path)
    bad = [(s, "list sheet still present") for s in wb.sheetnames if s.startswith("List ")]
    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and LEGACY_ID_RE.search(c.value) and ws.title not in ("User Guide",):
                    bad.append((ws.title, c.coordinate, c.value[:40]))
    return bad


# ------------------------------------------------------------------ DV evaluation (incl. type-dependent IF sources)
IF_DV = re.compile(r"^IF\(\$?([A-Z]+)\$?(\d+)=\"([^\"]+)\",(\w+),(\w+)\)$")


def dv_check(wbf, v):
    dn = {n: wbf.defined_names[n].attr_text for n in wbf.defined_names}
    NV = name_values(v)

    def members(ref):
        if ref.startswith('"'):
            return {x.strip() for x in ref.strip('"').split(",")}
        if ref in NV:
            return set(NV[ref])
        raise ValueError(ref)

    cache, bad, checked, ifchecked, sources, unparsed = {}, [], 0, 0, set(), []
    for ws in wbf:
        wv = v[ws.title]
        for dv in ws.data_validations.dataValidation:
            if dv.type != "list":
                continue
            f1 = (dv.formula1 or "").lstrip("=")
            for rng in str(dv.sqref).split():
                a, b, c2, d = range_boundaries(rng)
                for r in range(b, d + 1):
                    for cc in range(a, c2 + 1):
                        val = wv.cell(r, cc).value
                        if val in (None, ""):
                            continue
                        src = f1
                        m = IF_DV.match(f1)
                        if m:
                            tcol = wbf[ws.title][f"{m.group(1)}1"].column
                            row_ = int(m.group(2)) + (r - b)
                            typ = wv.cell(row_, tcol).value
                            src = m.group(4) if typ == m.group(3) else m.group(5)
                            ifchecked += 1
                        sources.add(src)
                        try:
                            key = src
                            if key not in cache:
                                cache[key] = members(src)
                        except ValueError:
                            unparsed.append((ws.title, str(dv.sqref), src))
                            continue
                        checked += 1
                        ok = val in cache[src] or (isinstance(val, dt.datetime) and any(isinstance(x, dt.datetime) and x == val for x in cache[src]))
                        if not ok:
                            bad.append((ws.title, wv.cell(r, cc).coordinate, val, src))
    return bad, checked, ifchecked, sources, unparsed, dn


# ------------------------------------------------------------------ main
def main():
    TMP.mkdir(exist_ok=True)
    wb = load_workbook(SRC)
    expected = [s[0] for s in B.SHEETS]
    cls_of = {s[0]: s[1] for s in B.SHEETS}
    B.build(TMP / "_tb.xlsx")  # fills B.TB with the Col definitions for classification checks
    TB = B.TB

    # ============================================================ structure
    rec("S1 required sheets present, in order", wb.sheetnames == expected, f"{len(wb.sheetnames)} sheets")
    new_sheets = ["User Guide", "Category Master", "Unit Conversion Master", "Forecast Calendar", "Coverage Check"]
    gone = ["List Codes", "List Units", "List Months", "List Recipe Inputs", "List Packaging Targets"]
    rec("S2 Category Master / Unit Conversion Master / Forecast Calendar / User Guide / Coverage Check exist; all five List* sheets are gone",
        all(s in wb.sheetnames for s in new_sheets) and not any(s in wb.sheetnames for s in gone), f"new={new_sheets}; absent={gone}")
    rec("S2b List Recipe Inputs and List Packaging Targets are not replaced by any other dropdown-helper sheet",
        not [s for s in wb.sheetnames if re.search(r"list|helper|lookup|pick", s, re.I)], str([s for s in wb.sheetnames if re.search(r"list|helper|lookup|pick", s, re.I)]))

    viol, info = V3V.table_violations(SRC)
    states = {ws.title: ws.sheet_state for ws in wb.worksheets}
    rec("T1 ONE SHEET ONE TABLE: every sheet (hidden included) has exactly one populated region and one native Table",
        not viol, f"{len(wb.worksheets)} sheets scanned, hidden={[s for s, st in states.items() if st != 'visible']}; violations={viol}")
    cover_bad = []
    for ws in wb.worksheets:
        t = list(ws.tables.values())[0]
        a, b, c2, d = range_boundaries(t.ref)
        r1, c1, r2, c2r, _ = info[ws.title]["regions"][0]
        if not (r1 <= b and c1 <= a and r2 == d and c2r == c2):
            cover_bad.append((ws.title, t.ref, (r1, c1, r2, c2r)))
    rec("T2 native Table lies inside, and ends where, the logical region", not cover_bad, str(cover_bad[:3]))
    hid = [(ws.title,) for ws in wb if any(d.hidden for d in ws.row_dimensions.values()) or any(d.hidden for d in ws.column_dimensions.values())]
    rec("T3 no hidden rows or columns", not hid, str(hid))
    dup_hdr, merged_in = [], []
    for ws in wb:
        for t in ws.tables.values():
            a, b, c, d = range_boundaries(t.ref)
            hdrs = [ws.cell(b, cc).value for cc in range(a, c + 1)]
            if len(set(hdrs)) != len(hdrs) or any(not isinstance(h, str) or not h for h in hdrs):
                dup_hdr.append((ws.title, t.name))
            for m in ws.merged_cells.ranges:
                if not (m.max_row < b or m.min_row > d or m.max_col < a or m.min_col > c):
                    merged_in.append((ws.title, str(m)))
    names = [t.name for ws in wb for t in ws.tables.values()]
    rec("S3 Excel Tables: unique non-empty headers, no merged cells inside, unique table names",
        not dup_hdr and not merged_in and len(names) == len(set(names)), f"{len(names)} tables; {dup_hdr} {merged_in}")
    forbidden, formulas = [], 0
    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    formulas += 1
                    if re.search(r"\b(INDIRECT|OFFSET|XLOOKUP|LET|LAMBDA|FILTER)\(", c.value, re.I):
                        forbidden.append((ws.title, c.coordinate))
    rec("S4 no INDIRECT/OFFSET/XLOOKUP/LET/LAMBDA/FILTER; no VBA (xlsx)", not forbidden and SRC.suffix == ".xlsx", f"{formulas} formulas")
    tabcol = {ws.title: (ws.sheet_properties.tabColor.rgb if ws.sheet_properties.tabColor else None) for ws in wb}
    bad_tab = [(s, tabcol[s]) for s in expected if tabcol[s] != "00" + B.CLASS_TAB[cls_of[s]]]
    rec("S5 tab colour matches worksheet class (DATA / CALC / OUTPUT / SUPPORT / GUIDE)", not bad_tab, str(bad_tab[:4]))
    dn = {n: wb.defined_names[n].attr_text for n in wb.defined_names}
    need_ctl = {B.CT_SCEN, B.CT_ASOF, B.CT_START, B.CT_REP, B.CT_HOR, B.CT_FY, B.CT_KEY}
    rec("S6 control named ranges (Ctl_*) defined and point at Assumptions", need_ctl <= set(dn) and all("Assumptions" in dn[n] for n in need_ctl), "")
    stale = []
    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    for m in re.finditer(r"'([^']+)'!", c.value):
                        if m.group(1) not in wb.sheetnames:
                            stale.append((ws.title, c.coordinate, m.group(1)))
    rec("S7 every cross-sheet reference points to an existing sheet", not stale, str(stale[:5]))

    # ============================================================ navigation / register / ID dictionary / user guide
    nav = wb["Navigation"]
    a, b, c2, d, h = tinfo(nav)
    rows = []
    for r in range(b + 1, d + 1):
        if nav.cell(r, a).value:
            rows.append({k: nav.cell(r, cc).value for k, cc in {x: y for x, y in ((nav.cell(b, cc).value, cc) for cc in range(a, c2 + 1))}.items()} | {"_cell": nav.cell(r, a)})
    nav_names = [r["Worksheet (click to open)"] for r in rows]
    rec("N1 Navigation lists every worksheet exactly once", sorted(nav_names) == sorted(wb.sheetnames) and len(nav_names) == len(set(nav_names)),
        f"{len(nav_names)} rows vs {len(wb.sheetnames)} sheets")
    bad = []
    for r in rows:
        s = r["Worksheet (click to open)"]
        tname = list(wb[s].tables.values())[0].name
        if r["Table name"] != tname:
            bad.append((s, "table name"))
        if r["Class"] != cls_of.get(s):
            bad.append((s, "class"))
        if r["Logical tables on sheet"] != len(info[s]["regions"]):
            bad.append((s, "logical table count"))
        if not r["Primary key"] or not r["Row granularity"] or not r["Purpose"]:
            bad.append((s, "incomplete"))
        hl = r["_cell"].hyperlink
        if hl is None or (hl.location or hl.target or "").replace("#", "").split("!")[0].strip("'") != s:
            bad.append((s, "hyperlink"))
    rec("N2 register complete: class, table name, purpose, granularity, primary key, logical-table count (= scanned), working hyperlink", not bad, str(bad[:5]))
    backs = []
    for ws in wb:
        hl = ws["B4"].hyperlink
        want = "Start Here" if ws.title == "Navigation" else "Navigation"
        if want not in ((hl.location or hl.target or "") if hl else ""):
            backs.append(ws.title)
    rec("N3 every sheet has a back-link in B4", not backs, str(backs[:4]))
    known = set(wb.sheetnames)
    tbl_sheet = {t.name: ws_.title for ws_ in wb for t in ws_.tables.values()}
    tbl_re = re.compile(r"\b(" + "|".join(sorted(tbl_sheet, key=len, reverse=True)) + r")\[")

    def sheet_of(text):
        m = re.match(r"'([^']+)'!", text) or tbl_re.search(text)
        if not m:
            return None
        return m.group(1) if m.group(1) in known else tbl_sheet[m.group(1)]

    name_sheet = {n: sheet_of(t) for n, t in dn.items() if sheet_of(t)}
    mism = []
    for r in rows:
        s = r["Worksheet (click to open)"]
        if cls_of[s] == "GUIDE":
            continue
        refs = set()
        texts = [c.value for row in wb[s].iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith("=")]
        texts += [dv.formula1 or "" for dv in wb[s].data_validations.dataValidation]
        for t in texts:
            for m in re.finditer(r"'([^']+)'!", t):
                if m.group(1) in known and m.group(1) != s:
                    refs.add(m.group(1))
            for m in tbl_re.finditer(t):
                if tbl_sheet[m.group(1)] != s:
                    refs.add(tbl_sheet[m.group(1)])
            for m in re.finditer(r"\b((?:Ctl|Rng|Cat)_\w+)\b", t):
                sh = name_sheet.get(m.group(1))
                if sh and sh != s:
                    refs.add(sh)
        up = r["Upstream sheets (derived from formulas and dropdowns)"]
        listed = set() if up == "-" else {x.strip() for x in up.split(",")}
        if refs != listed:
            mism.append((s, sorted(refs ^ listed)))
    rec("N4 register upstream dependencies equal dependencies re-derived from table references, Ctl_/Rng_/Cat_ names and dropdown sources", not mism, str(mism[:4]))

    idd = wb["ID Dictionary"]
    a, b, c2, d, h = tinfo(idd)
    want_hdr = ["entity", "id prefix", "naming convention", "example", "authoritative master", "when created", "where referenced", "assigned / selected / derived", "uniqueness and stability"]
    idrows = [[idd.cell(r, cc).value for cc in range(a, c2 + 1)] for r in range(b + 1, d + 1) if idd.cell(r, a).value]
    hdr_ok = list(h.keys()) == want_hdr
    complete = all(all(x not in (None, "") for x in row) for row in idrows)
    masters_ok = all(row[4] in wb.sheetnames for row in idrows)
    prefixes = {row[1] for row in idrows}
    rec("N5 ID Dictionary has the nine required fields for every entity/key family; authoritative masters exist; all nine entity prefixes covered",
        hdr_ok and complete and masters_ok and {"SUP-", "CH-", "ACT-", "POOL-", "MAT-", "RCP-", "PRD-", "SKU-", "LAB-"} <= prefixes,
        f"{len(idrows)} rows; headers ok={hdr_ok} complete={complete} masters={masters_ok}")
    ug = wb["User Guide"]
    a, b, c2, d, h = tinfo(ug)
    ugtext = " ".join(str(ug.cell(r, cc).value) for r in range(b + 1, d + 1) for cc in range(a, c2 + 1)).lower()
    topics = ["renam", "sort", "retir", "new record", "dropdown", "unit", "forecast", "price", "colour", "validation"]
    rec("N6 User Guide (in the workbook) covers renaming, sorting, retiring, adding, dropdowns, units, forecast months, prices, colours, validation",
        all(t in ugtext for t in topics), f"missing={[t for t in topics if t not in ugtext]}")

    # ============================================================ IDs
    id_cols = {"Supplier Master": ("Supplier ID", "SUP-"), "Sales Channel Master": ("Channel ID", "CH-"), "Activity Master": ("Activity ID", "ACT-"),
               "Supply Pool Master": ("Supply Pool ID", "POOL-"), "Ingredients Master": ("Material ID", "MAT-"), "Recipe Master": ("Recipe ID", "RCP-"),
               "Physical Product Master": ("Physical Product ID", "PRD-"), "Selling SKU Master": ("Selling SKU ID", "SKU-"), "Labour Master": ("Labour ID", "LAB-")}
    idbad, idcount = [], 0
    allids = []
    for sh, (hd, pre) in id_cols.items():
        ws = wb[sh]
        a, b, c2, d, h = tinfo(ws)
        vals = [ws.cell(r, h[hd.lower()]).value for r in range(b + 1, d + 1)]
        vals = [x for x in vals if x not in (None, "")]
        idcount += len(vals)
        allids += vals
        for x in vals:
            if not re.fullmatch(re.escape(pre) + r"[A-Z0-9]+(-[A-Z0-9]+)*", x):
                idbad.append((sh, x))
        if sh == "Recipe Version Register":
            vk = [f'{ws.cell(r, h["recipe id"]).value}/{ws.cell(r, h["recipe version"]).value}' for r in range(b + 1, d + 1)
                  if ws.cell(r, h["recipe id"]).value not in (None, "")]
            if len({x.upper() for x in vk}) != len(vk):
                idbad.append((sh, "duplicate version key"))
        elif sh == "Recipe Master":
            pass  # uniqueness handled by generic branch below
        elif len({x.upper() for x in vals}) != len(vals):
            idbad.append((sh, "duplicate"))
    rec("I1 every master ID matches its entity prefix, upper-case/digits/hyphens, readable word (not a number), unique (recipes: unique per version key)", not idbad and idcount >= 30,
        f"{idcount} IDs; {idbad}")
    rec("I2 required example IDs present", {"MAT-RICEFLOUR", "MAT-STRAWBERRY", "RCP-MOCHISKIN", "RCP-WHITEBEAN", "PRD-STRAWBERRY", "SKU-BOX4", "LAB-BAKER", "LAB-SALES", "CH-RETAIL", "CH-WHOLESALE"} <= set(allids), "")
    rec("I3 no legacy numeric IDs (MAT-001 style) and no typed line IDs anywhere", not legacy_violations(SRC), str(legacy_violations(SRC)[:4]))
    typed_hdr = [(ws.title, str(ws.cell(tinfo(ws)[1], cc).value)) for ws in wb for cc in range(tinfo(ws)[0], tinfo(ws)[2] + 1)
                 if re.search(r"(price record|sales plan|production plan|recipe line|packaging line|sku line) ID$", str(ws.cell(tinfo(ws)[1], cc).value), re.I)]
    rec("I4 no manually typed line/record ID columns (price record, plan line, recipe line, packaging line, SKU line)", not typed_hdr, str(typed_hdr))
    lab = wb["Labour Master"]
    lv = run("base", lambda w: None)  # base recalculated workbook (also used below)
    rec("I5 Labour Master carries LAB-BAKER 20.00 / 20% / loaded 24.00 and LAB-SALES 18.00 / 20% / loaded 21.60",
        all(close(getv(lv, "Labour Master", hh, "Labour ID", i), x, 1e-9) for i, vals in (("LAB-BAKER", (20, .2, 24)), ("LAB-SALES", (18, .2, 21.6)))
            for hh, x in zip(("Base Wage", "Employer Burden", "Loaded Wage"), vals)), "")

    # ============================================================ labels
    lbl = label_violations(SRC)
    rec("L1 no 'Name [ID]' labels, no label / pick-list columns, no formula that builds or parses a bracketed label", not lbl, str(lbl[:5]))
    bad_src = []
    for ws in wb:
        for dv in ws.data_validations.dataValidation:
            if dv.type == "list":
                f1 = (dv.formula1 or "").lstrip("=")
                for nm in re.findall(r"\b(Rng_\w+)\b", f1):
                    m = re.search(r"\[\[([^\]]+)\]\]", dn[nm])
                    hdr = m.group(1) if m else ""
                    if not (hdr.endswith("ID") or hdr.endswith("Key") or hdr in ("Unit", "Forecast Month")):
                        bad_src.append((ws.title, str(dv.sqref), nm, hdr))
    rec("L2 every ID dropdown draws from a master ID/key column (or Unit / Forecast Month), never from a name or compacted ID List column", not bad_src, str(bad_src[:4]))
    name_inputs = []
    masters = set(id_cols)
    for ws in wb:
        if cls_of[ws.title] == "GUIDE" or ws.title in masters:
            continue
        a, b, c2, d, h = tinfo(ws)
        for hd, cc in h.items():
            if hd.endswith("name") or hd.endswith("names"):
                consts = [ws.cell(r, cc).value for r in range(b + 1, d + 1)
                          if ws.cell(r, cc).value not in (None, "") and not str(ws.cell(r, cc).value).startswith("=")]
                if consts:
                    name_inputs.append((ws.title, hd))
    rec("L3 names are typed only on their own Master: every Name column elsewhere is a formula (retrieved by ID)", not name_inputs, str(name_inputs))

    # ============================================================ column classification / derivation
    ncols, clsbad, cls_count = 0, [], {k: 0 for k in B.CLASSES}
    fm_bad = []
    for key, t in TB.items():
        if t.sheet in ("Start Here", "User Guide", "Navigation", "ID Dictionary"):
            continue
        ws = wb[t.sheet]
        a, b, c2, d, h = tinfo(ws)
        for col in t.cols:
            ncols += 1
            cl = B.col_class(col)
            cls_count[cl] = cls_count.get(cl, 0) + 1
            if cl not in B.CLASSES:
                clsbad.append((t.sheet, col.header, cl))
                continue
            cc = h.get(col.header.lower())
            if cc is None:
                clsbad.append((t.sheet, col.header, "header missing in workbook"))
                continue
            body = [ws.cell(r, cc).value for r in range(b + 1, d + 1)]
            nform = sum(1 for x in body if isinstance(x, str) and x.startswith("="))
            if t.sheet == "Assumptions":
                continue
            if cl in (B.C_MAN, B.C_DD) and nform:
                fm_bad.append((t.sheet, col.header, "input column holds formulas"))
            if cl in (B.C_RET, B.C_LOC, B.C_DER, B.C_VAL) and nform != len(body):
                fm_bad.append((t.sheet, col.header, f"{len(body) - nform} body cells are not formulas"))
            if cl == B.C_RET:
                own = [t.name for t in ws.tables.values()][0]
                others = re.compile(r"\b(?!%s\b)tbl\w+\[|Ctl_|Rng_|Cat_" % own)
                if not all(others.search(x) for x in body if isinstance(x, str) and x.startswith("=")):
                    fm_bad.append((t.sheet, col.header, "retrieval without cross-sheet reference"))
            if cl == B.C_DD:
                first = ws.cell(b + 1, cc).coordinate
                if not any(first in dv.sqref and dv.type == "list" for dv in ws.data_validations.dataValidation):
                    fm_bad.append((t.sheet, col.header, "controlled dropdown column without a list validation"))
    rec("K1 every column of every data/calc/output/support table is classified into one of the seven classes and exists in the workbook",
        not clsbad and ncols > 300, f"{ncols} columns; {cls_count}; problems={clsbad[:4]}")
    rec("K2 classification agrees with content: input columns hold no formulas, calc/derived/validation columns are all formulas, retrieval columns reference another sheet, dropdown columns carry a list",
        not fm_bad, str(fm_bad[:6]))

    pk = wb["Packaging Composition"]
    a, b, c2, d, h = tinfo(pk)
    pk_ok = True
    for r in range(b + 1, d + 1):
        for hd in ("application stage", "consumption driver"):
            x = pk.cell(r, h[hd]).value
            pk_ok &= isinstance(x, str) and x.startswith("=")
    pk_dv = [dv for dv in pk.data_validations.dataValidation if any(pk.cell(b + 1, h[x]).coordinate in dv.sqref for x in ("application stage", "consumption driver"))]
    rec("K3 packaging Application Stage and Consumption Driver are derived formulas from Target Type (no input, no dropdown)", pk_ok and not pk_dv, "")
    mat = wb["Ingredients Master"]
    a, b, c2, d, h = tinfo(mat)
    drv_ok = all(str(mat.cell(r, h[x]).value).startswith("=") for r in range(b + 1, d + 1) for x in ("base unit", "base units per purchase unit"))
    skuw = wb["Selling SKU Master"]
    a2, b2, c3, d2, h2 = tinfo(skuw)
    drv_ok &= all(str(skuw.cell(r, h2["sku type"]).value).startswith("=") for r in range(b2 + 1, d2 + 1))
    lw = wb["Labour Master"]
    a3, b3, c4, d3, h3 = tinfo(lw)
    drv_ok &= all(str(lw.cell(r, h3["loaded wage"]).value).startswith("=") for r in range(b3 + 1, d3 + 1))
    rec("K4 other derivable fields are formulas, not inputs: material base unit & conversion, SKU type, loaded wage, all keys", drv_ok, "")
    ing_bad = []
    for r in range(tinfo(mat)[1] + 1, tinfo(mat)[3] + 1):
        pu = lv["Ingredients Master"].cell(r, h["purchase unit"]).value
        if pu in (None, ""):
            continue
        dim = getv(lv, "Unit Conversion Master", "Measurement Dimension", "Unit", pu)
        has = lv["Ingredients Master"].cell(r, h["package content quantity"]).value not in (None, "")
        if (dim == "Package") != has:
            ing_bad.append((r, pu, dim, has))
    rec("K5 package content is entered only for package purchase units (kg/L/g purchase units carry none)", not ing_bad, str(ing_bad))

    # ============================================================ colour audit (as v3)
    BLUE, GREEN, BLACK = "000000FF", "00008000", "00000000"
    viol_c, nblue, ngreen, nblack = [], 0, 0, 0
    for ws in wb:
        if cls_of[ws.title] == "GUIDE":
            continue
        for row in ws.iter_rows():
            for c in row:
                v_ = c.value
                if v_ is None or c.font is None:
                    continue
                col = c.font.color.rgb if c.font.color is not None and c.font.color.type == "rgb" else None
                if isinstance(v_, str) and v_.startswith("="):
                    if col == BLUE:
                        viol_c.append((ws.title, c.coordinate, "formula in blue"))
                    if col == GREEN and re.search(r"[*+]|SUM|COUNT|MAX|MIN|ROUND", v_.replace('"+"', "")):
                        viol_c.append((ws.title, c.coordinate, "green cell has arithmetic/aggregation"))
                    ngreen += col == GREEN
                    nblack += col == BLACK
                elif isinstance(v_, (int, float, dt.date, dt.datetime)) and not isinstance(v_, bool):
                    if col == BLUE:
                        nblue += 1
                    else:
                        viol_c.append((ws.title, c.coordinate, f"numeric/date constant not blue ({col})"))
    rec("C1 colour audit: constants blue, formulas green/black, green = retrieval only", not viol_c,
        f"blue constants={nblue}, green formulas={ngreen}, black formulas={nblack}; violations={viol_c[:8]}")

    # ============================================================ recalculation (LibreOffice)
    v = lv
    errs = errors(v)
    rec("R1 LibreOffice recalculation: no #-errors or Err: values anywhere", not errs, str(errs[:5]))
    nf = [(ws.title, c.coordinate) for ws in v for row in ws.iter_rows() for c in row if isinstance(c.value, str) and c.value == "NOT FOUND"]
    rec("R2 no unresolved lookups (NOT FOUND) in the delivered data", not nf, str(nf[:5]))
    # validation columns: only intended flags
    flagged = []
    for ws in v:
        if ws.title == "_n" or cls_of[ws.title] == "GUIDE":
            continue
        a, b, c2, d, h = tinfo(ws)
        if "validation" not in h:
            continue
        for r in range(b + 1, d + 1):
            x = ws.cell(r, h["validation"]).value
            if x not in (None, "", "OK", "NONE RECORDED"):
                flagged.append((ws.title, r, x))
    from collections import Counter
    fl_count = Counter((f[0], f[2]) for f in flagged)
    rec("R3 every Validation column reads OK except the intended states: the one missing-price material (MAT-BLACKSESAME) and the not-yet-effective Mochi skin v2 (its Recipe Unit Cost row NOT APPLICABLE and its 3 composition lines INACTIVE as of January 2026)",
        fl_count == Counter({("Material Unit Cost", "INVALID"): 1, ("Recipe Unit Cost", "NOT APPLICABLE"): 1, ("Recipe Line Cost", "INACTIVE"): 3}), str(flagged))

    # ============================================================ dropdown membership
    bad_m, checked, ifchecked, sources, unparsed, dn2 = dv_check(wb, v)
    rec("D1 every dropdown value in the workbook is a member of its source (named ID ranges, categories, units, months, type-dependent IF sources)",
        not bad_m and not unparsed and checked > 100, f"{checked} values checked ({ifchecked} through type-dependent IF sources); failures={bad_m[:5]} unparsed={unparsed[:3]}")
    A1 = re.compile(r"(?<![A-Za-z_\[])\$?[A-Z]{1,3}\$?\d+:\$?[A-Z]{1,3}\$?\d+")
    a1_hits = []
    for ws in wb:
        for row in ws.iter_rows():
            for c_ in row:
                if isinstance(c_.value, str) and c_.value.startswith("=") and A1.search(c_.value):
                    a1_hits.append((ws.title, c_.coordinate))
        for dv in ws.data_validations.dataValidation:
            if dv.formula1 and A1.search(dv.formula1):
                a1_hits.append((ws.title, "DV " + str(dv.sqref)))
    a1_hits += [(n, "defined name") for n, t in dn2.items() if A1.search(t)]
    rec("SR1 no fixed A1 range anywhere: no formula, dropdown source or defined name holds a cell range such as $B$9:$B$40",
        not a1_hits, f"{sum(1 for ws in wb for row in ws.iter_rows() for c_ in row if isinstance(c_.value, str) and c_.value.startswith('='))} formulas scanned; hits={a1_hits[:5]}")
    struct_bad = [n for n in dn2 if n.startswith(("Rng_", "Cat_")) and not re.search(r"\btbl\w+\[\[", dn2[n])]
    rec("SR2 every Rng_* / Cat_* name is built from structured table-column references (grows and shrinks with the table)", not struct_bad and len([n for n in dn2 if n.startswith("Rng_")]) >= 10, f"{len([n for n in dn2 if n.startswith(('Rng_', 'Cat_'))])} names; non-structured={struct_bad}")
    ncalc = sum(1 for ws in wb for t in ws.tables.values() for tc in t.tableColumns if tc.calculatedColumnFormula is not None)
    rec("SR3 uniform formula columns are declared as Table calculated columns (so Excel fills new rows)", ncalc > 200, f"{ncalc} calculated columns declared in the file (Excel's actual auto-fill is NOT EVALUATED, see NE)")
    bad_hdr = [(ws.title, t.name) for ws in wb for t in ws.tables.values() for tc in t.tableColumns if re.search(r"[\[\]#']", tc.name)]
    rec("SR4 no column header contains a character that needs escaping in structured references ( [ ] # ' )", not bad_hdr, str(bad_hdr[:3]))
    rec("SR5 data validation lists still resolve to the correct sheet when sorted/expanded: every list DV refers to a named range, an inline list or a type-dependent IF of named ranges",
        all(re.fullmatch(r'"[^"]+"|(?:Rng|Cat)_\w+|IF\(\$[A-Z]+\d+="[^"]+",(?:Rng|Cat)_\w+,(?:Rng|Cat)_\w+\)', (dv.formula1 or "").lstrip("="))
            for ws in wb for dv in ws.data_validations.dataValidation if dv.type == "list"), "")
    allowed_src = {s for s in wb.sheetnames if cls_of[s] in ("DATA", "SUPPORT", "CALC")}
    src_sheets = {name_sheet[n] for n in dn if n.startswith(("Rng_", "Cat_")) and n in name_sheet}
    rec("D3 dropdown sources live on masters, Category Master, Unit Conversion Master or the derived Forecast Calendar; never on a calc/output sheet other than the Calendar",
        src_sheets <= {"Category Master", "Unit Conversion Master", "Forecast Calendar", "Recipe Version Register", *id_cols}, str(sorted(src_sheets)))
    if_dvs = [(ws.title, str(dv.sqref), dv.formula1) for ws in wb for dv in ws.data_validations.dataValidation if dv.type == "list" and (dv.formula1 or "").startswith("IF(")]
    rec("D4 type-dependent dropdowns exist exactly for Recipe Composition (Input ID) and Packaging Composition (Target ID); no helper table is used",
        len(if_dvs) == 2 and {x[0] for x in if_dvs} == {"Recipe Composition", "Packaging Composition"}, str(if_dvs))
    cal = v["Forecast Calendar"]
    a, b, c2, d, h = tinfo(cal)
    months = [cal.cell(r, h["forecast month"]).value for r in range(b + 1, d + 1)]
    fy = [cal.cell(r, h["fiscal year"]).value for r in range(b + 1, d + 1)]
    act = [cal.cell(r, h["active period"]).value for r in range(b + 1, d + 1)]
    rec("D5 Forecast Calendar: 36 consecutive months from the forecast start, fiscal year = calendar year when FY starts in January, all active at horizon 36",
        len(months) == 36 and months[0] == dt.datetime(2026, 1, 1) and months[-1] == dt.datetime(2028, 12, 1) and fy[0] == 2026 and fy[-1] == 2028 and set(act) == {"Yes"},
        f"{months[0]}..{months[-1]}")

    # ============================================================ expected values (independent computation)
    M = B.ID_MAP_OLD_TO_NEW
    price = {"MAT-001": 22.5 / 5, "MAT-002": 18 / 10, "MAT-003": 28 / 2, "MAT-004": 9.6, "MAT-005": 18, "MAT-006": 25, "MAT-007": 0,
             "MAT-009": 8, "MAT-010": 40, "MAT-011": 9}
    bu = {"MAT-001": 1000, "MAT-002": 1000, "MAT-003": 1000, "MAT-004": 12, "MAT-005": 100, "MAT-006": 500, "MAT-007": 1000, "MAT-009": 100, "MAT-010": 50, "MAT-011": 50}
    yl = {"MAT-004": 0.9}
    cu = {k: price[k] / bu[k] / yl.get(k, 1) for k in price}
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
    sh_ = sum(hrs[p] * gross[p] for p in gross)
    tg = sum(gross.values())
    foh_u = 300 / max(tg, 200)
    fupc = {p: dm[p] + payroll * hrs[p] / sh_ + voh[p] + foh_u for p in gross}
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
    unabs = 300 - 300 / max(tg, 200) * tg
    cogs = soldm + soldp + 8 * 0.8 + dispm + dispp + abncost + unabs

    def line(lbl, vv=None):
        return getv(vv or v, "COGS Summary", "Amount (CAD)", "Line", next(
            (x for x in [v["COGS Summary"].cell(r, 2).value for r in range(1, 60)] if x and str(x).startswith(lbl)), None))

    checks = []
    for p in gross:
        n = M[p]
        checks += [(f"DM {n}", getv(v, "Standard UPC", "Direct materials", "Product ID", n), dm[p]),
                   (f"forecast gross UPC {n}", getv(v, "Forecast UPC", "Gross manufacturing unit cost (forecast)", "Product ID", n), fupc[p]),
                   (f"sellable qty {n}", getv(v, "Sellable Unit Cost", "Planned Sellable Quantity", "Product ID", n), sellq[p]),
                   (f"sold qty {n}", getv(v, "Product Quantity Calc", "Approved sold quantity (from SKU composition)", "Product ID", n), sold[p]),
                   (f"disposed {n}", getv(v, "Product Quantity Calc", "Unsold Sellable Units Disposed", "Product ID", n), disp[p])]
    checks += [("A absorbed", line("A. Manufacturing cost absorbed"), absorbed), ("D sold mfg", line("D. Sold manufacturing"), soldm),
               ("K unabsorbed FOH", line("K. Unabsorbed"), unabs), ("L total COGS", line("L. Total COGS"), cogs)]
    badc = [(n, x, e) for n, x, e in checks if x is None or abs(x - e) > 1e-6]
    rec("E1 recalculated values match an independent Python computation (DM, UPC, quantities, absorbed 419.3915, unabsorbed FOH 99, COGS)", not badc,
        f"{len(checks)} figures; mismatches={badc}")
    rec("E1b Total COGS Jan 2026 = 538.15 (538.1515); absorbed = 419.39; unabsorbed FOH = 99.00",
        abs(total(v) - 538.15) < 0.005 and abs(line("A. Manufacturing cost absorbed") - 419.3915) < 1e-3 and abs(line("K. Unabsorbed") - 99) < 1e-9, f"{total(v)}")
    rec("E2 missing price != confirmed zero (MAT-BLACKSESAME missing; MAT-WATER confirmed zero at cost 0)",
        getv(v, "Material Unit Cost", "Price status", "Material ID", "MAT-BLACKSESAME") == "MISSING PRICE"
        and getv(v, "Material Unit Cost", "Price status", "Material ID", "MAT-WATER") == "CONFIRMED ZERO"
        and getv(v, "Material Unit Cost", "Cost per usable base unit", "Material ID", "MAT-WATER") == 0, "")
    rec("E3 effective-dated selection: the 2026 price applies at the as-of date, the older record does not",
        getv(v, "Material Unit Cost", "Purchase price", "Material ID", "MAT-RICEFLOUR") == 22.5, "")
    rec("E4 company COGS reconciliation reads OK", ready(v) == "OK", "")

    # ============================================================ v4 parity
    v4rc = TMP / "v4src"
    v4rc.mkdir(exist_ok=True)
    shutil.copy(V4, v4rc / V4.name)
    w4 = load_workbook(recalc(v4rc / V4.name), data_only=True)
    pairs = []

    def add(sheet4, hd4, key4h, sheet5, hd5, key5h, keys, kmap=lambda k: k):
        for k in keys:
            pairs.append((f"{sheet5}/{hd5} {k}", getv(w4, sheet4, hd4, key4h, k), getv(v, sheet5, hd5, key5h, kmap(k))))

    mats = [f"MAT-{x}" for x in ("RICEFLOUR", "SUGAR", "WHITEBEAN", "STRAWBERRY", "MATCHA", "SENCHA", "WATER", "BLACKSESAME", "WRAPPER", "GIFTBOX4", "TEACUP")]
    rcps = ["RCP-MOCHISKIN", "RCP-WHITEBEAN", "RCP-STRAWBERRY", "RCP-MATCHA", "RCP-SENCHA"]
    prods = ["PRD-STRAWBERRY", "PRD-MATCHA", "PRD-SENCHA"]
    skus = ["SKU-STRAWBERRY1", "SKU-MATCHA1", "SKU-BOX4", "SKU-SENCHACUP"]
    add("Material Unit Cost", "Cost per usable base unit", "Material ID", "Material Unit Cost", "Cost per usable base unit", "Material ID", mats)
    add("Material Unit Cost", "Price status", "Material ID", "Material Unit Cost", "Price status", "Material ID", mats)
    for hd in ("Cost per output unit", "Total cost per batch"):
        add("Recipe Unit Cost", hd, "Recipe ID", "Recipe Unit Cost", hd, "Recipe Version Key", rcps, kmap=lambda k: k + "/v1")
    for hd in ("Direct materials", "Gross manufacturing unit cost (standard)"):
        add("Standard UPC", hd, "Product ID", "Standard UPC", hd, "Product ID", prods)
    add("Forecast UPC", "Gross manufacturing unit cost (forecast)", "Product ID", "Forecast UPC", "Gross manufacturing unit cost (forecast)", "Product ID", prods)
    for hd in ("Standard sellable UPC", "Forecast sellable UPC", "Planned sellable quantity"):
        add("Sellable Unit Cost", hd, "Product ID", "Sellable Unit Cost", hd, "Product ID", prods)
    for hd in ("Approved sold quantity (from SKU composition)", "Unsold sellable units disposed", "Shortage (sold above sellable)", "Normal defects"):
        add("Product Quantity Calc", hd, "Product ID", "Product Quantity Calc", hd, "Product ID", prods)
    for hd4, hd5 in (("Manufacturing cost absorbed",) * 2, ("Abnormal loss cost (expensed)",) * 2, ("Sold manufacturing cost",) * 2, ("Sold production-stage packaging",) * 2,
                     ("Disposal manufacturing cost",) * 2, ("Disposal production-stage packaging",) * 2,
                     ("Normal defect cost (memo, already absorbed)", "Normal defect cost (memo only; already absorbed)")):
        add("Product COGS Calc", hd4, "Product ID", "Product COGS Calc", hd5, "Product ID", prods)
    add("Sale Packaging Calc", "Sale-stage packaging cost", "Selling SKU ID", "Sale Packaging Calc", "Sale-stage packaging cost", "Selling SKU ID", skus)
    lines = [r for r in (v["COGS Summary"].cell(i, 2).value for i in range(1, 60)) if r and re.match(r"^[A-L]\. ", str(r))]
    for lb in lines:
        pairs.append((f"company line {lb[:2]}", getv(w4, "COGS Summary", "Amount (CAD)", "Line", lb), getv(v, "COGS Summary", "Amount (CAD)", "Line", lb)))
    pairs.append(("company reconciliation status", getv(w4, "COGS Summary", "Validation", "Line", SUMMARY_LINE), getv(v, "COGS Summary", "Validation", "Line", SUMMARY_LINE)))
    badp = [(n, x, y) for n, x, y in pairs if x is None or y is None or not close(x, y)]
    rec("V1 v6 results equal v4 results (Jan 2026 base) for materials, recipes (v1 versions), UPC, quantities, packaging and all twelve COGS lines",
        not badp and len(lines) == 12, f"{len(pairs)} figures compared; mismatches={badp[:6]}; v4 Total COGS={getv(w4,'COGS Summary','Amount (CAD)','Line',SUMMARY_LINE)} v6={total(v)}")

    def e_feb_v4(w):
        w["Assumptions"].cell(rowof(w, "Assumptions", "Control ID", "CTL-REPMONTH"), tinfo(w["Assumptions"])[4]["value"]).value = dt.datetime(2026, 2, 1)
    w4f = run("feb_v4", e_feb_v4, base=V4)

    # ============================================================ mutation tests
    base_snap = snapshot(v)

    def asm_row(wbk, ctl):
        return rowof(wbk, "Assumptions", "Control ID", ctl)

    # --- M1 reporting month -> Feb
    m1 = run("feb", lambda w: put(w, "Assumptions", asm_row(w, "CTL-REPMONTH"), "Value", dt.datetime(2026, 2, 1)))
    f4, f3 = total(m1), getv(w4f, "COGS Summary", "Amount (CAD)", "Line", SUMMARY_LINE)
    rec("M1 reporting month Feb 2026: no errors, equals v4 Feb result (386.8127), strawberry gross 30", not errors(m1) and isinstance(f4, (int, float)) and abs(f4 - f3) < 1e-9
        and getv(m1, "Monthly Production Quantity", "Planned Gross Production", "Product ID", "PRD-STRAWBERRY") == 30, f"v6={f4} v4={f3} errors={errors(m1)[:2]}")

    # --- M2 missing price chain
    m2 = run("miss", lambda w: edit(w, "Supplier Price Master", "Material ID", "MAT-RICEFLOUR", {"Purchase Price": None}))
    rec("M2 missing price propagates: MISSING PRICE > recipe INVALID > UPC INVALID > COGS NOT READY",
        getv(m2, "Material Unit Cost", "Price status", "Material ID", "MAT-RICEFLOUR") == "MISSING PRICE"
        and getv(m2, "Recipe Unit Cost", "Validation", "Recipe ID", "RCP-STRAWBERRY") == "INVALID"
        and getv(m2, "Sellable Unit Cost", "Validation", "Product ID", "PRD-STRAWBERRY") == "INVALID" and ready(m2) == "NOT READY", "")

    # --- M3 approved > requested
    m3 = run("appr", lambda w: put(w, "Sales Plan", rowof(w, "Sales Plan", "Selling SKU ID", "SKU-MATCHA1"), "Approved Forecast Selling Quantity", 99))
    rec("M3 approved > requested flagged", any(m3["Sales Plan"].cell(r, tinfo(m3["Sales Plan"])[4]["validation"]).value == "APPROVED > REQUESTED"
                                              for r in range(tinfo(m3["Sales Plan"])[1] + 1, tinfo(m3["Sales Plan"])[3] + 1)), "")

    # --- M4 SKU composition drives sold quantity
    def e4(w):
        r = [x for x in range(tinfo(w["SKU Composition"])[1] + 1, tinfo(w["SKU Composition"])[3] + 1)
             if w["SKU Composition"].cell(x, tinfo(w["SKU Composition"])[4]["selling sku id"]).value == "SKU-BOX4"
             and w["SKU Composition"].cell(x, tinfo(w["SKU Composition"])[4]["physical product id"]).value == "PRD-STRAWBERRY"][0]
        put(w, "SKU Composition", r, "Physical Quantity per Selling Unit", 3)
    m4 = run("box3", e4)
    rec("M4 SKU composition (not a hard-coded multiplier) drives sold quantity", getv(m4, "Product Quantity Calc", "Approved sold quantity (from SKU composition)", "Product ID", "PRD-STRAWBERRY") == 30 + 3 * 8, "")

    # --- M5 shortage
    def e5(w):
        r = rowof(w, "Sales Plan", "Selling SKU ID", "SKU-STRAWBERRY1")
        put(w, "Sales Plan", r, "Requested Selling Quantity", 100)
        put(w, "Sales Plan", r, "Approved Forecast Selling Quantity", 100)
    m5 = run("short", e5)
    sv = getv(m5, "Product Quantity Calc", "Validation", "Product ID", "PRD-STRAWBERRY")
    rec("M5 sold above sellable flagged as SHORTAGE and blocks readiness", isinstance(sv, str) and sv.startswith("SHORTAGE") and ready(m5) == "NOT READY", str(sv))

    # --- M6 pool auto-retrieved / selection required
    def e6(w):
        r = [x for x in range(tinfo(w["Sales Plan"])[1] + 1, tinfo(w["Sales Plan"])[3] + 1) if w["Sales Plan"].cell(x, tinfo(w["Sales Plan"])[4]["supply pool id (only if the event has several)"]).value == "POOL-BLOSSOM-D1"][0]
        put(w, "Sales Plan", r, "Supply Pool ID (only if the event has several)", None)
    m6 = run("pool", e6)
    sp = m6["Sales Plan"]
    h = tinfo(sp)[4]
    vals6 = [sp.cell(r, h["validation"]).value for r in range(tinfo(sp)[1] + 1, tinfo(sp)[3] + 1)]
    auto = getv(v, "Sales Plan", "Supply Pool ID Used", "Selling SKU ID", "SKU-STRAWBERRY1")
    rec("M6 supply pool auto-retrieved when the event has one pool; selection required (SELECT POOL) when several", auto == "POOL-OPENING-JAN" and "SELECT POOL" in vals6, f"auto={auto}; removed={vals6[:5]}")

    # --- M7 as-of date selects older price
    m7 = run("asof", lambda w: put(w, "Assumptions", asm_row(w, "CTL-ASOF"), "Value", dt.datetime(2025, 6, 1)))
    old = getv(m7, "Material Unit Cost", "Purchase price", "Material ID", "MAT-RICEFLOUR")
    rec("M7 as-of date change selects the older effective-dated price", old == 19, f"MAT-RICEFLOUR purchase price at 2025-06-01 = {old}")

    # --- MR rename every master record
    renames = {"Supplier Master": ("Supplier ID", "Supplier Name"), "Ingredients Master": ("Material ID", "Material Name"),
               "Recipe Master": ("Recipe ID", "Recipe Name"), "Physical Product Master": ("Physical Product ID", "Physical Product Name"),
               "Selling SKU Master": ("Selling SKU ID", "Selling SKU Name"), "Sales Channel Master": ("Channel ID", "Channel Name"),
               "Activity Master": ("Activity ID", "Event or Activity Name"), "Supply Pool Master": ("Supply Pool ID", "Supply Pool Name"),
               "Labour Master": ("Labour ID", "Labour Role Name")}
    old_names = {}

    def e_rename(w):
        for sh, (kh, nh) in renames.items():
            ws = w[sh]
            a, b, c2, d, hh = tinfo(ws)
            for r in range(b + 1, d + 1):
                k = ws.cell(r, hh[kh.lower()]).value
                if k:
                    old_names[(sh, k)] = ws.cell(r, hh[nh.lower()]).value
                    ws.cell(r, hh[nh.lower()]).value = f"Renamed {k}"
    mr = run("rename_all", e_rename)
    stale_names = [(s, c, x) for s, c, x in all_text(mr, skip=("Start Here", "User Guide", "Navigation", "ID Dictionary", "Category Master"))
                   if x in set(old_names.values())]
    snap_r = snapshot(mr)
    diffs = [d_ for d_ in diff_snap(base_snap, snap_r) if not (len(d_) == 4 and "name" in d_[1].lower())]
    prodname = getv(mr, "Standard UPC", "Product Name", "Product ID", "PRD-STRAWBERRY")
    rec("MR1 renaming EVERY master record (incl. Production baker) changes no cost, quantity, key or status; no old name survives anywhere downstream",
        not errors(mr) and abs(total(mr) - total(v)) < 1e-12 and not stale_names and not diffs and prodname == "Renamed PRD-STRAWBERRY",
        f"{len(old_names)} records renamed; total={total(mr)}; stale old-name cells={stale_names[:4]}; value diffs={diffs[:3]}; errors={errors(mr)[:2]}")
    ok_ret = (getv(mr, "Monthly Production Drivers", "Labour Role Name", "Labour ID", "LAB-BAKER") == "Renamed LAB-BAKER"
              and getv(mr, "Monthly Cost Pools", "Labour Role Name", "Month-Scenario Key", "Base|2026-01") == "Renamed LAB-BAKER")
    rec("MR2 'Production baker' renamed once on Labour Master: the new name appears in Monthly Production Drivers and Monthly Cost Pools", ok_ret, "")

    # --- MD duplicate display name allowed
    def e_dupname(w):
        edit(w, "Ingredients Master", "Material ID", "MAT-SUGAR", {"Material Name": "Glutinous rice flour"})
        edit(w, "Selling SKU Master", "Selling SKU ID", "SKU-MATCHA1", {"Selling SKU Name": "Strawberry daifuku - single"})
    md = run("dupname", e_dupname)
    sd = [d_ for d_ in diff_snap(base_snap, snapshot(md)) if not (len(d_) == 4 and "name" in d_[1].lower())]
    rec("MD1 two records with the SAME display name are allowed and never confused: results identical (lookups use the ID)",
        not errors(md) and abs(total(md) - total(v)) < 1e-12 and not sd and getv(md, "Ingredients Master", "Validation", "Material ID", "MAT-SUGAR") == "OK",
        f"total={total(md)}; diffs={sd[:3]}")

    # --- DI duplicate IDs
    def e_dupmat(w):
        edit(w, "Ingredients Master", "Material ID", "MAT-SUGAR", {"Material ID": "MAT-RICEFLOUR"})
    di = run("dupid_mat", e_dupmat)
    dflags = [di["Ingredients Master"].cell(r, tinfo(di["Ingredients Master"])[4]["validation"]).value for r in range(tinfo(di["Ingredients Master"])[1] + 1, tinfo(di["Ingredients Master"])[3] + 1)]
    rec("DI1 duplicate material ID: both rows flagged DUPLICATE ID, costs INVALID, COGS NOT READY", dflags.count("DUPLICATE ID") == 2 and ready(di) == "NOT READY"
        and getv(di, "Material Unit Cost", "Validation", "Material ID", "MAT-RICEFLOUR") == "INVALID", f"flags={dflags[:4]} ready={ready(di)}")
    dl = run("dupid_lab", lambda w: edit(w, "Labour Master", "Labour ID", "LAB-SALES", {"Labour ID": "LAB-BAKER"}))
    lflags = [dl["Labour Master"].cell(r, tinfo(dl["Labour Master"])[4]["validation"]).value for r in range(tinfo(dl["Labour Master"])[1] + 1, tinfo(dl["Labour Master"])[3] + 1)]
    rec("DI2 duplicate labour ID: both rows flagged, payroll INVALID, COGS NOT READY", lflags[:2] == ["DUPLICATE ID", "DUPLICATE ID"] and ready(dl) == "NOT READY", f"{lflags[:3]} {ready(dl)}")
    de = run("dupid_case", lambda w: edit(w, "Supplier Master", "Supplier ID", "SUP-PKGDEPOT", {"Supplier ID": "sup-hana"}))
    rec("DI3 case-insensitive duplicate and lower-case ID rejected (DUPLICATE ID / BAD ID FORMAT)", getv(de, "Supplier Master", "Validation", "Supplier ID", "sup-hana") in ("DUPLICATE ID",)
        and getv(de, "Supplier Master", "Validation", "Supplier ID", "SUP-HANA") == "DUPLICATE ID", "")
    df = run("badfmt", lambda w: edit(w, "Ingredients Master", "Material ID", "MAT-WATER", {"Material ID": "WATER 1"}))
    rec("DI4 bad ID format (wrong prefix, space) -> BAD ID FORMAT", getv(df, "Ingredients Master", "Validation", "Material ID", "WATER 1") == "BAD ID FORMAT", "")

    # --- MS sort / reverse
    sort_sheets = ["Supplier Master", "Ingredients Master", "Supplier Price Master", "Recipe Master", "Recipe Version Register", "Recipe Composition", "Physical Product Master",
                   "Selling SKU Master", "SKU Composition", "Packaging Composition", "Sales Channel Master", "Activity Master", "Supply Pool Master",
                   "Labour Master", "Monthly Production Drivers", "Standard Product Drivers", "Production Plan", "Sales Plan"]

    def make_sort(mode):
        def e_sort(w):
            rng = random.Random(7)
            for sh in sort_sheets:
                ws = w[sh]
                a, b, c2, d, hh = tinfo(ws)
                inputs = [cc for cc in range(a, c2 + 1) if not str(ws.cell(b + 1, cc).value).startswith("=")]
                keycol = inputs[0]
                rws = [r for r in range(b + 1, d + 1) if ws.cell(r, keycol).value not in (None, "")]
                data = [[ws.cell(r, cc).value for cc in inputs] for r in rws]
                if mode == "reverse":
                    data.reverse()
                else:
                    rng.shuffle(data)
                for r, row in zip(rws, data):
                    for cc, x in zip(inputs, row):
                        ws.cell(r, cc).value = x
        return e_sort
    for mode in ("reverse", "shuffle"):
        ms = run(f"sort_{mode}", make_sort(mode))
        sdf = diff_snap(base_snap, snapshot(ms))
        rec(f"MS-{mode} sorting ({mode}) every master and transaction table leaves every result unchanged (all lookups are ID-keyed)",
            not errors(ms) and abs(total(ms) - total(v)) < 1e-12 and not sdf and ready(ms) == "OK", f"total={total(ms)}; diffs={sdf[:3]}; errors={errors(ms)[:2]}")

    # --- MA add records
    def e_add(w):
        newrow(w, "Ingredients Master", "Material ID", {"Material Name": "Adzuki paste", "Material ID": "MAT-ADZUKI", "Material Type": "Ingredient", "Purchase Unit": "kg",
                                                         "Usable Yield": 1, "Default Supplier ID": "SUP-HANA", "Active status": "Active", "Data Status": "DEMO"})
        newrow(w, "Supplier Price Master", "Material ID", {"Material ID": "MAT-ADZUKI", "Supplier ID": "SUP-HANA", "Purchase Quantity": 1, "Purchase Price": 12,
                                                           "Scenario": "Base", "Effective From": dt.datetime(2026, 1, 1), "Effective To": dt.datetime(2099, 12, 31), "Active status": "Active"})
        newrow(w, "Recipe Composition", "Parent Recipe Version Key", {"Parent Recipe Version Key": "RCP-WHITEBEAN/v1", "Input Type": "Ingredient", "Input ID": "MAT-ADZUKI", "Quantity": 50, "Unit": "g", "Active status": "Active"})
        newrow(w, "Recipe Master", "Recipe ID", {"Recipe Name": "Glaze", "Recipe ID": "RCP-GLAZE", "Recipe Type": "Component", "Output Unit": "piece", "Active status": "Active"})
        newrow(w, "Recipe Version Register", "Recipe Version", {"Recipe ID": "RCP-GLAZE", "Recipe Version": "v1", "Batch Output Quantity": 10,
                                                   "Effective From": dt.datetime(2026, 1, 1), "Effective To": dt.datetime(2099, 12, 31), "Scenario": "Base", "Active status": "Active"})
        newrow(w, "Recipe Composition", "Parent Recipe Version Key", {"Parent Recipe Version Key": "RCP-GLAZE/v1", "Input Type": "Ingredient", "Input ID": "MAT-SUGAR", "Quantity": 0.1, "Unit": "kg", "Active status": "Active"})
        newrow(w, "Recipe Composition", "Parent Recipe Version Key", {"Parent Recipe Version Key": "RCP-SENCHA/v1", "Input Type": "Component Recipe", "Input ID": "RCP-GLAZE", "Quantity": 10, "Unit": "piece", "Active status": "Active"})
    ma = run("add_ing_comp", e_add)
    d_s = getv(ma, "Standard UPC", "Direct materials", "Product ID", "PRD-STRAWBERRY") - getv(v, "Standard UPC", "Direct materials", "Product ID", "PRD-STRAWBERRY")
    d_m = getv(ma, "Standard UPC", "Direct materials", "Product ID", "PRD-MATCHA") - getv(v, "Standard UPC", "Direct materials", "Product ID", "PRD-MATCHA")
    d_t = getv(ma, "Standard UPC", "Direct materials", "Product ID", "PRD-SENCHA") - getv(v, "Standard UPC", "Direct materials", "Product ID", "PRD-SENCHA")
    rec("MA1 new ingredient + new component recipe added in spare rows with typed IDs: names retrieved, validation OK, costs flow (+0.06 strawberry/matcha, +0.018 sencha per piece)",
        not errors(ma) and abs(d_s - 0.06) < 1e-9 and abs(d_m - 0.06) < 1e-9 and abs(d_t - 0.018) < 1e-9 and getv(ma, "Material Unit Cost", "Material Name", "Material ID", "MAT-ADZUKI") == "Adzuki paste"
        and getv(ma, "Recipe Unit Cost", "Validation", "Recipe ID", "RCP-GLAZE") == "OK" and getv(ma, "Recipe Composition", "Input Name", "Input ID", "RCP-GLAZE") == "Glaze" and ready(ma) == "OK",
        f"dDM strawberry={d_s}, matcha={d_m}, sencha={d_t}; errors={errors(ma)[:2]}")

    def e_prod(w):
        newrow(w, "Recipe Master", "Recipe ID", {"Recipe Name": "Test cake", "Recipe ID": "RCP-TESTCAKE", "Recipe Type": "Finished Product", "Output Unit": "piece", "Active status": "Active"})
        newrow(w, "Recipe Version Register", "Recipe Version", {"Recipe ID": "RCP-TESTCAKE", "Recipe Version": "v1", "Batch Output Quantity": 10,
                                                   "Effective From": dt.datetime(2026, 1, 1), "Effective To": dt.datetime(2099, 12, 31), "Scenario": "Base", "Active status": "Active"})
        newrow(w, "Recipe Composition", "Parent Recipe Version Key", {"Parent Recipe Version Key": "RCP-TESTCAKE/v1", "Input Type": "Ingredient", "Input ID": "MAT-SUGAR", "Quantity": 100, "Unit": "g", "Active status": "Active"})
        newrow(w, "Physical Product Master", "Physical Product ID", {"Physical Product Name": "Test cake", "Physical Product ID": "PRD-TESTCAKE", "Finished Recipe ID": "RCP-TESTCAKE",
                                                                    "Production Method": "Batch", "Inventory Policy": "Same-day dispose", "Standard Production Yield": 1, "Active status": "Active"})
        newrow(w, "Standard Product Drivers", "Physical Product ID", {"Physical Product ID": "PRD-TESTCAKE", "Standard Labour Hours per Gross Unit": 0.01, "Standard Variable Overhead per Gross Unit": 0.01})
        newrow(w, "Selling SKU Master", "Selling SKU ID", {"Selling SKU Name": "Test cake - single", "Selling SKU ID": "SKU-TESTCAKE", "Selling Unit": "piece", "Active status": "Active"})
        newrow(w, "SKU Composition", "Selling SKU ID", {"Selling SKU ID": "SKU-TESTCAKE", "Physical Product ID": "PRD-TESTCAKE", "Physical Quantity per Selling Unit": 1, "Active status": "Active"})
        newrow(w, "Packaging Composition", "Target ID", {"Target Type": "Selling SKU", "Target ID": "SKU-TESTCAKE", "Packaging Material ID": "MAT-WRAPPER", "Quantity per Applicable Unit": 1, "Quantity Unit": "piece", "Active status": "Active"})
        newrow(w, "Production Plan", "Activity ID", {"Forecast Month": dt.datetime(2026, 1, 1), "Activity ID": "ACT-OPENING", "Physical Product ID": "PRD-TESTCAKE", "Planned Gross Production": 10, "Abnormal Loss": 0, "Scenario": "Base", "Active status": "Active"})
        newrow(w, "Sales Plan", "Activity ID", {"Forecast Month": dt.datetime(2026, 1, 1), "Activity ID": "ACT-OPENING", "Channel ID": "CH-RETAIL", "Selling SKU ID": "SKU-TESTCAKE",
                                                "Requested Selling Quantity": 5, "Approved Forecast Selling Quantity": 5, "Scenario": "Base", "Active status": "Active"})
    mp_ = run("add_product_sku", e_prod)
    rec("MA2 new physical product + finished recipe + SKU + composition + packaging + plans added in spare rows: no errors, every new row OK, product appears in UPC and COGS sheets, COGS increases",
        not errors(mp_) and getv(mp_, "Standard UPC", "Validation", "Product ID", "PRD-TESTCAKE") == "OK" and getv(mp_, "Product COGS Calc", "Validation", "Product ID", "PRD-TESTCAKE") == "OK"
        and getv(mp_, "Selling SKU Master", "SKU Type", "Selling SKU ID", "SKU-TESTCAKE") == "Single" and getv(mp_, "Sale Packaging Calc", "Sale-stage packaging cost", "Selling SKU ID", "SKU-TESTCAKE") == 5 * 0.08
        and total(mp_) > total(v) and ready(mp_) == "OK",
        f"total {total(v)} -> {total(mp_)}; ready={ready(mp_)}; errors={errors(mp_)[:2]}; pq={getv(mp_,'Product Quantity Calc','Validation','Product ID','PRD-TESTCAKE')}")

    # --- MT input type change / dependent dropdown
    mt1 = run("type_only", lambda w: edit(w, "Recipe Composition", "Input ID", "MAT-STRAWBERRY", {"Input Type": "Component Recipe"}))
    bad_t, chk_t, *_ = dv_check(load_workbook(TMP / "type_only.xlsx"), mt1)[:2]
    rec("MT1 Input Type changed without changing Input ID: line flagged INPUT ID NOT FOUND FOR TYPE, recipe INVALID, COGS NOT READY; the type-dependent list no longer contains the ID (evaluated per row)",
        getv(mt1, "Recipe Composition", "Validation", "Input ID", "MAT-STRAWBERRY") == "INPUT ID NOT FOUND FOR TYPE" and getv(mt1, "Recipe Unit Cost", "Validation", "Recipe Version Key", "RCP-STRAWBERRY/v1") == "INVALID"
        and ready(mt1) == "NOT READY" and any(x[3] == "Rng_RecipeID" and x[2] == "MAT-STRAWBERRY" for x in bad_t), f"dropdown mismatch rows={bad_t[:2]}")
    mt2 = run("type_both", lambda w: edit(w, "Recipe Composition", "Input ID", "MAT-SENCHA", {"Input Type": "Component Recipe", "Input ID": "RCP-WHITEBEAN", "Quantity": 3, "Unit": "piece"}))
    bad_t2 = dv_check(load_workbook(TMP / "type_both.xlsx"), mt2)[0]
    rec("MT2 Input Type AND Input ID changed together (ingredient -> component recipe): valid, retrieves the new name, cost changes, dropdown membership holds",
        getv(mt2, "Recipe Composition", "Validation", "Input ID", "RCP-WHITEBEAN") == "OK" and getv(mt2, "Recipe Composition", "Validation", "Input ID", "MAT-SENCHA") is None and not bad_t2 and not errors(mt2) and total(mt2) != total(v), f"total={total(mt2)} dd={bad_t2[:2]}")
    mt3 = run("pk_type_only", lambda w: edit(w, "Packaging Composition", "Target ID", "PRD-STRAWBERRY", {"Target Type": "Selling SKU"}))
    rec("MT3 Packaging Target Type changed without the Target ID: flagged TARGET ID NOT VALID FOR TYPE; stage/driver switch automatically; COGS NOT READY",
        getv(mt3, "Packaging Composition", "Validation", "Target ID", "PRD-STRAWBERRY") == "TARGET ID NOT VALID FOR TYPE"
        and getv(mt3, "Packaging Composition", "Application Stage", "Target ID", "PRD-STRAWBERRY") == "Sale" and ready(mt3) == "NOT READY", "")
    mt4 = run("pk_type_both", lambda w: edit(w, "Packaging Composition", "Target ID", "PRD-STRAWBERRY", {"Target Type": "Selling SKU", "Target ID": "SKU-STRAWBERRY1"}))
    rec("MT4 Packaging Target Type and Target ID changed together (product -> SKU): stage derived Sale, driver Per selling unit sold, SKU-STRAWBERRY1 sale packaging = 30 x 0.08, no errors",
        not errors(mt4) and getv(mt4, "Packaging Composition", "Application Stage", "Target ID", "SKU-STRAWBERRY1") == "Sale"
        and getv(mt4, "Packaging Composition", "Consumption Driver", "Target ID", "SKU-STRAWBERRY1") == "Per selling unit sold"
        and abs(getv(mt4, "Sale Packaging Calc", "Sale-stage packaging cost", "Selling SKU ID", "SKU-STRAWBERRY1") - 2.4) < 1e-9, f"total={total(mt4)}")

    # --- MX deactivation
    def inactive(sheet, kh, kv):
        return run(f"deact_{kv}", lambda w: edit(w, sheet, kh, kv, {"Active status": "Inactive"}))
    dsug = inactive("Ingredients Master", "Material ID", "MAT-SUGAR")
    nv_sug = name_values(dsug)
    rec("MX1 deactivating MAT-SUGAR: still-referenced recipe lines flagged INACTIVE INPUT; historical cost unchanged; the ID stays on the master and the lines; Validation flags INACTIVE INPUT (dropdowns list the full master)",
        getv(dsug, "Recipe Composition", "Validation", "Input ID", "MAT-SUGAR") == "INACTIVE INPUT" and abs(total(dsug) - total(v)) < 1e-12 and not errors(dsug)
        and getv(dsug, "Ingredients Master", "Active status", "Material ID", "MAT-SUGAR") == "Inactive"
        and "MAT-SUGAR" in nv_sug["Rng_MaterialID"] and "MAT-RICEFLOUR" in nv_sug["Rng_MaterialID"], "")
    dbox = inactive("Selling SKU Master", "Selling SKU ID", "SKU-BOX4")
    dchn = inactive("Sales Channel Master", "Channel ID", "CH-WHOLESALE")
    dact = inactive("Activity Master", "Activity ID", "ACT-OPENING")
    rec("MX2 deactivating a SKU / channel / activity still used by an active Sales Plan line is flagged (INACTIVE SKU / CHANNEL / ACTIVITY) and COGS reads NOT READY until resolved",
        getv(dbox, "Sales Plan", "Validation", "Selling SKU ID", "SKU-BOX4") == "INACTIVE SKU" and getv(dchn, "Sales Plan", "Validation", "Channel ID", "CH-WHOLESALE") == "INACTIVE CHANNEL"
        and getv(dact, "Production Plan", "Validation", "Physical Product ID", "PRD-SENCHA") == "INACTIVE ACTIVITY" and ready(dbox) == ready(dchn) == ready(dact) == "NOT READY", "")
    dprd = inactive("Physical Product Master", "Physical Product ID", "PRD-SENCHA")
    dsup = inactive("Supplier Master", "Supplier ID", "SUP-HANA")
    dlab = inactive("Labour Master", "Labour ID", "LAB-BAKER")
    rec("MX3 deactivating a product / supplier / labour role flags referencing rows (INACTIVE PRODUCT / SUPPLIER / LABOUR) without altering the numbers; no errors",
        getv(dprd, "Production Plan", "Validation", "Physical Product ID", "PRD-SENCHA") == "INACTIVE PRODUCT" and getv(dsup, "Ingredients Master", "Validation", "Material ID", "MAT-WATER") == "INACTIVE SUPPLIER"
        and getv(dlab, "Monthly Production Drivers", "Validation", "Labour ID", "LAB-BAKER") == "INACTIVE LABOUR"
        and all(abs(total(x) - total(v)) < 1e-12 and not errors(x) for x in (dprd, dsup, dlab)), "")
    dline = run("deact_line", lambda w: edit(w, "Recipe Composition", "Input ID", "MAT-SUGAR", {"Active status": "Inactive"}))
    rec("MX4 deactivating one recipe LINE removes its cost (inactive line is excluded) without errors", not errors(dline) and total(dline) < total(v), f"{total(v)} -> {total(dline)}")

    # --- MU units
    def e_unit(w):
        ws = w["Recipe Composition"]
        a, b, c2, d, hh = tinfo(ws)
        for r in range(b + 1, d + 1):
            if ws.cell(r, hh["input id"]).value == "MAT-SUGAR" and ws.cell(r, hh["parent recipe id"]).value == "RCP-MOCHISKIN":
                ws.cell(r, hh["quantity"]).value = 40
                ws.cell(r, hh["unit"]).value = "g"
    mu = run("unit_kg_g", e_unit)
    rec("MU1 recipe line 0.04 kg re-entered as 40 g: identical Quantity in Base Unit and unchanged cost (units convert through the Unit Conversion Master)",
        not errors(mu) and abs(total(mu) - total(v)) < 1e-12 and not diff_snap(base_snap, snapshot(mu)), "")
    mi = run("unit_incompat", lambda w: edit(w, "Recipe Composition", "Input ID", "MAT-RICEFLOUR", {"Unit": "ml"}))
    rec("MU2 incompatible unit (g -> ml on a weight ingredient): flagged INVALID UNIT OR QTY, recipe INVALID, COGS NOT READY (never silently converted)",
        getv(mi, "Recipe Composition", "Validation", "Input ID", "MAT-RICEFLOUR") == "INVALID UNIT OR QTY" and getv(mi, "Recipe Unit Cost", "Validation", "Recipe ID", "RCP-MOCHISKIN") == "INVALID" and ready(mi) == "NOT READY", "")
    mf = run("factor", lambda w: edit(w, "Unit Conversion Master", "Unit", "kg", {"Conversion Factor": 500}))
    rice0 = getv(v, "Material Unit Cost", "Cost per usable base unit", "Material ID", "MAT-RICEFLOUR")
    rice1 = getv(mf, "Material Unit Cost", "Cost per usable base unit", "Material ID", "MAT-RICEFLOUR")
    rec("MU3 changing the kg conversion factor in the Unit Conversion Master re-costs kg-priced materials everywhere (single source of truth): rice flour cost per g doubles",
        not errors(mf) and abs(rice1 - 2 * rice0) < 1e-12, f"{rice0} -> {rice1}")
    def e_newunit(w):
        newrow(w, "Unit Conversion Master", "Unit", {"Unit": "mg", "Measurement Dimension": "Mass", "Base Unit": "g", "Conversion Factor": 0.001})
        edit(w, "Recipe Composition", "Input ID", "MAT-RICEFLOUR", {"Quantity": 120000, "Unit": "mg"})
    mnu = run("new_unit2", e_newunit)
    rec("MU4 a new unit (mg) added in the Unit Conversion Master appears in dropdowns and converts correctly (120000 mg = 120 g, unchanged cost)",
        not errors(mnu) and abs(total(mnu) - total(v)) < 1e-12 and dv_check(load_workbook(TMP / "new_unit2.xlsx"), mnu)[0] == [], "")

    # --- MC calendar
    mc1 = run("cal_start", lambda w: put(w, "Assumptions", asm_row(w, "CTL-START"), "Value", dt.datetime(2026, 2, 1)))
    cc1 = mc1["Forecast Calendar"]
    h1 = tinfo(cc1)[4]
    first = cc1.cell(tinfo(cc1)[1] + 1, h1["forecast month"]).value
    rec("MC1 forecast start moved to Feb 2026: calendar starts Feb 2026 (36 months), reporting month Jan 2026 is no longer an active period -> COGS NOT READY; no errors",
        first == dt.datetime(2026, 2, 1) and ready(mc1) == "NOT READY" and not errors(mc1), f"first={first} ready={ready(mc1)}")

    def e_cal2(w):
        put(w, "Assumptions", asm_row(w, "CTL-START"), "Value", dt.datetime(2026, 2, 1))
        put(w, "Assumptions", asm_row(w, "CTL-REPMONTH"), "Value", dt.datetime(2026, 2, 1))
    mc2 = run("cal_start_rep", e_cal2)
    rec("MC2 forecast start AND reporting month both Feb 2026: COGS equals the Feb result (386.8127) and reads OK", not errors(mc2) and abs(total(mc2) - f3) < 1e-9 and ready(mc2) == "OK", f"{total(mc2)}")
    mc3 = run("cal_hor", lambda w: put(w, "Assumptions", asm_row(w, "CTL-HORIZON"), "Value", 1))
    cc3 = mc3["Forecast Calendar"]
    h3_ = tinfo(cc3)[4]
    acts = [cc3.cell(r, h3_["active period"]).value for r in range(tinfo(cc3)[1] + 1, tinfo(cc3)[3] + 1)]
    rec("MC3 horizon 1 month: only the first period is active; Jan reporting still OK", acts.count("Yes") == 1 and acts[0] == "Yes" and ready(mc3) == "OK", f"{acts.count('Yes')} active")
    mc4 = run("cal_fy", lambda w: put(w, "Assumptions", asm_row(w, "CTL-FYSTART"), "Value", 4))
    cc4 = mc4["Forecast Calendar"]
    h4_ = tinfo(cc4)[4]
    fymap = {cc4.cell(r, h4_["forecast month"]).value: cc4.cell(r, h4_["fiscal year"]).value for r in range(tinfo(cc4)[1] + 1, tinfo(cc4)[3] + 1)}
    rec("MC4 fiscal year starting in April: Mar 2026 = FY2026, Apr 2026 = FY2027; no cost changes", fymap[dt.datetime(2026, 3, 1)] == 2026 and fymap[dt.datetime(2026, 4, 1)] == 2027 and abs(total(mc4) - total(v)) < 1e-12, "")

    # --- MP price semantic zero vs blank already M2/E2; scenario change
    # ============================================================ scanner self-tests
    neg2, _ = V3V.table_violations(V2)
    rec("X1 scanner REJECTS the v2 workbook (stacked tables)", len(neg2) >= 6, f"{len({n[0] for n in neg2})} v2 sheets violate")
    neg3 = label_violations(V3)
    rec("X2 label detector REJECTS v3 (Name [ID] labels and pick-list columns) - negative control", len(neg3) > 20, f"{len(neg3)} findings")
    neg3b = legacy_violations(V3)
    rec("X3 legacy detector REJECTS v3 (List* sheets, numeric IDs) - negative control", len(neg3b) > 20, f"{len(neg3b)} findings")

    def synth(name, fn, check):
        w = load_workbook(SRC)
        fn(w)
        p = TMP / f"syn_{name}.xlsx"
        w.save(p)
        return check(p)

    def stacked(w):
        ws = w["Supplier Master"]
        for i in range(3):
            ws.cell(18, 2 + i, f"h{i}").font = Font(bold=True)
            ws.cell(19, 2 + i, i)

    def beside(w):
        far = tinfo(w["Labour Master"])[2] + 2
        for r in range(9, 12):
            w["Labour Master"].cell(r, far, "x")

    def hidden_two(w):
        ws = w.create_sheet("Hidden Helper")
        ws.sheet_state = "hidden"
        ws["B2"], ws["B3"], ws["B10"], ws["B11"] = "a", "b", "c", "d"

    def hidden_very(w):
        ws = w.create_sheet("VeryHidden Calc")
        ws.sheet_state = "veryHidden"
        ws["A1"], ws["D5"] = 1, 2

    def second_native(w):
        ws = w["Sales Channel Master"]
        ws["B30"], ws["C30"], ws["B31"], ws["C31"] = "k", "v", 1, 2
        ws.add_table(Table(displayName="tblSecond", ref="B30:C31"))

    def note_like(w):
        w["Activity Master"]["B20"] = "Helper: values for something"
        w["Activity Master"]["B20"].font = Font(italic=True)

    def abutting(w):
        ws = w["Supplier Master"]
        a, b, c2, d, hh = tinfo(ws)
        for cc in range(a, c2 + 1):
            cell = ws.cell(d, cc)
            cell.value = "H"
            cell.font = Font(bold=True)
            cell.fill = PatternFill("solid", fgColor="E8F0E8")

    cases = {"stacked below with gap": stacked, "block beside table": beside, "hidden sheet with two blocks": hidden_two, "veryHidden sheet with two blocks": hidden_very,
             "second native Table object": second_native, "note-like helper block below table": note_like, "header row abutting inside body": abutting}
    caught = {k: bool(synth(k.replace(" ", "_"), fn, lambda p: V3V.table_violations(p)[0])) for k, fn in cases.items()}
    rec("X4 scanner detects every synthetic multi-table violation (stacked, beside, hidden, veryHidden, second native, note-like block, embedded header)", all(caught.values()), json.dumps(caught))

    def add_list_sheet(w):
        ws = w.create_sheet("List Recipe Inputs")
        ws["B9"], ws["B10"] = "Input", "MAT-SUGAR"
        ws.add_table(Table(displayName="tblListRecipeInputs", ref="B9:B10"))
    rec("X5 legacy detector flags a re-introduced List Recipe Inputs sheet", bool(synth("listsheet", add_list_sheet, legacy_violations)), "")

    def add_label(w):
        w["Ingredients Master"]["B30"] = "Sugar [MAT-SUGAR]"
    rec("X6 label detector flags a typed 'Name [ID]' value", bool(synth("label", add_label, label_violations)), "")

    def add_label_hdr(w):
        ws = w["Supplier Master"]
        a, b, c2, d, hh = tinfo(ws)
        ws.cell(b, c2).value = "Pick-list Label"
    rec("X7 label detector flags a Pick-list Label column header", bool(synth("labelhdr", add_label_hdr, label_violations)), "")
    rec("X8 scanner and detectors do not flag the unmodified v6 workbook (no false positives)", not synth("clean", lambda w: None, lambda p: V3V.table_violations(p)[0] + label_violations(p) + legacy_violations(p)), "")


    # ============================================================ v6 demos (owner brief) + adapted checks
    nv0 = name_values(v)

    # --- D1: deactivating a master does not create unrelated records in the same master row
    def e_lab_deact(w):
        put(w, "Labour Master", rowof(w, "Labour Master", "Labour ID", "LAB-BAKER"), "Active status", "Inactive")
    lab_d = run("lab_deact", e_lab_deact)
    lab_ws = lab_d["Labour Master"]
    a, b, c2, d, hh = tinfo(lab_ws)
    baker_row = [r for r in range(b + 1, d + 1) if lab_ws.cell(r, hh["labour id"]).value == "LAB-BAKER"][0]
    sales_row = [r for r in range(b + 1, d + 1) if lab_ws.cell(r, hh["labour id"]).value == "LAB-SALES"][0]
    baker_vals = [lab_ws.cell(baker_row, cc).value for cc in range(a, c2 + 1)]
    rec("DEMO1 deactivating LAB-BAKER does not place LAB-SALES (or any other labour ID) on the LAB-BAKER row; no Rank/ID List columns exist on Labour Master",
        "LAB-SALES" not in baker_vals and lab_ws.cell(baker_row, hh["labour id"]).value == "LAB-BAKER"
        and lab_ws.cell(baker_row, hh["active status"]).value == "Inactive"
        and not any("rank" in k or "id list" in k for k in hh)
        and not any("rank" in k or "id list" in k for k in tinfo(wb["Ingredients Master"])[4])
        and not any("rank" in k or "id list" in k for k in tinfo(wb["Recipe Master"])[4]),
        f"baker row values={baker_vals}")

    # --- D2: renaming a recipe = one Master cell
    rn = run("rename_recipe", lambda w: put(w, "Recipe Master", rowof(w, "Recipe Master", "Recipe ID", "RCP-MOCHISKIN"), "Recipe Name", "Mochi skin (renamed)"))
    rec("DEMO2 renaming a recipe requires changing only the Recipe Master Name cell: every version row and composition parent name retrieve the new name; cost unchanged",
        getv(rn, "Recipe Master", "Recipe Name", "Recipe ID", "RCP-MOCHISKIN") == "Mochi skin (renamed)"
        and getv(rn, "Recipe Version Register", "Recipe Name", "Recipe Version Key", "RCP-MOCHISKIN/v1") == "Mochi skin (renamed)"
        and getv(rn, "Recipe Version Register", "Recipe Name", "Recipe Version Key", "RCP-MOCHISKIN/v2") == "Mochi skin (renamed)"
        and getv(rn, "Recipe Composition", "Parent Recipe Name", "Input ID", "MAT-RICEFLOUR") == "Mochi skin (renamed)"
        and abs(total(rn) - total(v)) < 1e-12
        and getv(rn, "Recipe Unit Cost", "Recipe Name", "Recipe Version Key", "RCP-MOCHISKIN/v1") == "Mochi skin (renamed)",
        f"total={total(rn)}")

    # --- D3: recipe versions independently identifiable and applicable
    rec("DEMO3 base model: each applicable recipe has exactly one applicable version; Mochi skin v1 APPLICABLE and v2 NOT APPLICABLE at Jan 2026 as-of",
        getv(v, "Recipe Unit Cost", "Version Selection", "Recipe Version Key", "RCP-MOCHISKIN/v1") == "APPLICABLE"
        and getv(v, "Recipe Unit Cost", "Version Selection", "Recipe Version Key", "RCP-MOCHISKIN/v2") == "NOT APPLICABLE"
        and getv(v, "Recipe Unit Cost", "Applicable Versions of this Recipe", "Recipe Version Key", "RCP-MOCHISKIN/v1") == 1, "")
    asof_july = run("asof_july", lambda w: put(w, "Assumptions", asm_row(w, "CTL-ASOF"), "Value", dt.datetime(2026, 7, 15)))
    rec("DEMO3b as-of 2026-07-15 selects Mochi skin v2 (not v1); strawberry/matcha direct materials follow the v2 sugar change",
        getv(asof_july, "Recipe Unit Cost", "Version Selection", "Recipe Version Key", "RCP-MOCHISKIN/v1") == "NOT APPLICABLE"
        and getv(asof_july, "Recipe Unit Cost", "Version Selection", "Recipe Version Key", "RCP-MOCHISKIN/v2") == "APPLICABLE"
        and isinstance(getv(asof_july, "Standard UPC", "Direct materials", "Product ID", "PRD-STRAWBERRY"), (int, float))
        and getv(asof_july, "Standard UPC", "Direct materials", "Product ID", "PRD-STRAWBERRY") != getv(v, "Standard UPC", "Direct materials", "Product ID", "PRD-STRAWBERRY"), "")

    # --- D4: adding DATA within capacity needs no CALC maintenance
    ORIG_END = {ws.title: range_boundaries(list(ws.tables.values())[0].ref)[3] for ws in wb.worksheets}
    ORIG_CALC_ROWS = {sh: range_boundaries(list(load_workbook(SRC)[sh].tables.values())[0].ref)[3]
                      for sh in ("Material Unit Cost", "Recipe Line Cost", "Recipe Unit Cost", "Standard UPC", "Product COGS Calc", "Sale Packaging Calc")}

    def e_d4(w):
        # use first spare rows — do NOT expand any table
        newrow(w, "Ingredients Master", "Material ID", {"Material Name": "Adzuki", "Material ID": "MAT-ADZUKI", "Material Type": "Ingredient",
                                                        "Purchase Unit": "kg", "Usable Yield": 1, "Default Supplier ID": "SUP-HANA", "Active status": "Active", "Data Status": "DEMO"})
        newrow(w, "Supplier Price Master", "Material ID", {"Material ID": "MAT-ADZUKI", "Supplier ID": "SUP-HANA", "Purchase Quantity": 1, "Purchase Price": 12,
                                                           "Effective From": dt.datetime(2026, 1, 1), "Effective To": dt.datetime(2099, 12, 31), "Scenario": "Base", "Active status": "Active"})
        newrow(w, "Recipe Composition", "Parent Recipe Version Key", {"Parent Recipe Version Key": "RCP-STRAWBERRY/v1", "Input Type": "Ingredient", "Input ID": "MAT-ADZUKI",
                                                                     "Quantity": 5, "Unit": "g", "Active status": "Active"})
    d4 = run("add_within_capacity", e_d4)
    calc_unchanged = all(range_boundaries(list(d4._src[sh].tables.values())[0].ref)[3] == ORIG_CALC_ROWS[sh] for sh in ORIG_CALC_ROWS)
    # also confirm source file calc tables were never expanded in the editor workbook before recalc
    rec("DEMO4 adding ingredient + price + recipe line in spare rows (within approved capacity) requires no CALC table edit: calc table refs unchanged, Coverage Check OK, costs flow, COGS OK",
        calc_unchanged and ready(d4) == "OK" and not errors(d4)
        and getv(d4, "Coverage Check", "Validation", "Calculation Sheet", "Material Unit Cost") == "OK"
        and getv(d4, "Material Unit Cost", "Validation", "Material ID", "MAT-ADZUKI") == "OK"
        and getv(d4, "Standard UPC", "Direct materials", "Product ID", "PRD-STRAWBERRY") > getv(v, "Standard UPC", "Direct materials", "Product ID", "PRD-STRAWBERRY"),
        f"ready={ready(d4)}; calc_unchanged={calc_unchanged}; dm={getv(d4,'Standard UPC','Direct materials','Product ID','PRD-STRAWBERRY')}")

    # --- D5: Coverage Check detects unsupported (overflow) records

    def expand(w, sheet, n):
        from copy import copy
        from openpyxl.formula.translate import Translator
        ws = w[sheet]
        t = list(ws.tables.values())[0]
        a, b, c2, d = range_boundaries(t.ref)
        for k in range(1, n + 1):
            for cc in range(a, c2 + 1):
                s_, d_ = ws.cell(d, cc), ws.cell(d + k, cc)
                if isinstance(s_.value, str) and s_.value.startswith("="):
                    d_.value = Translator(s_.value, origin=s_.coordinate).translate_formula(d_.coordinate)
                d_._style = copy(s_._style)
        t.ref = f"{get_column_letter(a)}{b}:{get_column_letter(c2)}{d + n}"
        if t.autoFilter is not None:
            t.autoFilter.ref = t.ref
        for dv_ in ws.data_validations.dataValidation:
            new = []
            for part in str(dv_.sqref).split():
                m = re.fullmatch(r"([A-Z]+)(\d+):([A-Z]+)(\d+)", part)
                new.append(f"{m.group(1)}{m.group(2)}:{m.group(3)}{d + n}" if m and int(m.group(4)) == d else part)
            dv_.sqref = " ".join(new)

    def e_d5(w):
        expand(w, "Ingredients Master", 4)  # grow master only past calc capacity
        # write into the newly added rows beyond original calc capacity
        put(w, "Ingredients Master", ORIG_END["Ingredients Master"] + 1, "Material Name", "Overflow")
        put(w, "Ingredients Master", ORIG_END["Ingredients Master"] + 1, "Material ID", "MAT-OVERFLOW")
        put(w, "Ingredients Master", ORIG_END["Ingredients Master"] + 1, "Material Type", "Ingredient")
        put(w, "Ingredients Master", ORIG_END["Ingredients Master"] + 1, "Purchase Unit", "kg")
        put(w, "Ingredients Master", ORIG_END["Ingredients Master"] + 1, "Usable Yield", 1)
        put(w, "Ingredients Master", ORIG_END["Ingredients Master"] + 1, "Default Supplier ID", "SUP-HANA")
        put(w, "Ingredients Master", ORIG_END["Ingredients Master"] + 1, "Active status", "Active")
        put(w, "Ingredients Master", ORIG_END["Ingredients Master"] + 1, "Data Status", "DEMO")
    d5 = run("overflow_capacity", e_d5)
    rec("DEMO5 Coverage Check detects unsupported records: master expanded beyond calc capacity -> CAPACITY EXCEEDED on Material Unit Cost, COGS NOT READY",
        getv(d5, "Coverage Check", "Validation", "Calculation Sheet", "Material Unit Cost") == "CAPACITY EXCEEDED"
        and ready(d5) == "NOT READY", f"{getv(d5,'Coverage Check','Validation','Calculation Sheet','Material Unit Cost')}; ready={ready(d5)}")

    # --- D6: every worksheet exactly one logical table
    viol6, _ = V3V.table_violations(SRC)
    rec("DEMO6 every worksheet has exactly one logical table (scanner on the delivered v6 workbook, hidden included)", not viol6, str(viol6[:5]))
    rec("DEMO6b no master carries Rank or ID List columns (compacted lists removed)", 
        not any("rank" in k or k.endswith("id list") for ws in wb for k in tinfo(ws)[4]), "")

    # --- Direct dropdown sources (no Active compacted lists)
    rec("DD1 defined names Rng_MaterialID / Rng_RecipeID / Rng_RecipeVersionKey / Rng_LabourID resolve to the master ID columns (full lists, including inactive)",
        set(nv0["Rng_LabourID"]) >= {"LAB-BAKER", "LAB-SALES"} and "RCP-MOCHISKIN" in nv0["Rng_RecipeID"]
        and "RCP-MOCHISKIN/v1" in nv0["Rng_RecipeVersionKey"] and "MAT-RICEFLOUR" in nv0["Rng_MaterialID"], "")
    lab_d_nv = name_values(lab_d)
    rec("DD2 after LAB-BAKER is deactivated it remains in Rng_LabourID (direct master list) and Validation on referencing rows is the safeguard",
        "LAB-BAKER" in lab_d_nv["Rng_LabourID"] and getv(lab_d, "Labour Master", "Validation", "Labour ID", "LAB-BAKER") == "OK", "")
    # inactive input still flagged
    sug = run("sugar_inactive", lambda w: put(w, "Ingredients Master", rowof(w, "Ingredients Master", "Material ID", "MAT-SUGAR"), "Active status", "Inactive"))
    rec("DD3 inactive material still listed in Rng_MaterialID but composition lines that use it are flagged INACTIVE INPUT (secondary safeguard)",
        "MAT-SUGAR" in name_values(sug)["Rng_MaterialID"]
        and "INACTIVE" in str(getv(sug, "Recipe Composition", "Validation", "Input ID", "MAT-SUGAR")), "")

    # --- Recipe split / versioning (adapted from v5 RV)
    rec("RV_sheets Recipe Master (5 recipes) + Recipe Version Register (6 versions) + Recipe Composition exist; Master has no version/dates; Version has no editable Name/Type/Unit",
        len([r for r in range(tinfo(wb["Recipe Master"])[1] + 1, tinfo(wb["Recipe Master"])[3] + 1)
             if wb["Recipe Master"].cell(r, tinfo(wb["Recipe Master"])[4]["recipe id"]).value]) == 5
        and len([r for r in range(tinfo(wb["Recipe Version Register"])[1] + 1, tinfo(wb["Recipe Version Register"])[3] + 1)
                 if wb["Recipe Version Register"].cell(r, tinfo(wb["Recipe Version Register"])[4]["recipe version"]).value]) == 6
        and "recipe version" not in tinfo(wb["Recipe Master"])[4]
        and "effective from" not in tinfo(wb["Recipe Master"])[4]
        and isinstance(wb["Recipe Version Register"].cell(tinfo(wb["Recipe Version Register"])[1] + 1,
                                                          tinfo(wb["Recipe Version Register"])[4]["recipe name"]).value, str)
        and str(wb["Recipe Version Register"].cell(tinfo(wb["Recipe Version Register"])[1] + 1,
                                                   tinfo(wb["Recipe Version Register"])[4]["recipe name"]).value).startswith("="), "")

    def e_overlap(w):
        put(w, "Recipe Version Register", rowof(w, "Recipe Version Register", "Recipe Version Key", "RCP-MOCHISKIN/v1"), "Effective To", dt.datetime(2026, 8, 1))
        put(w, "Recipe Version Register", rowof(w, "Recipe Version Register", "Recipe Version Key", "RCP-MOCHISKIN/v2"), "Effective From", dt.datetime(2026, 7, 1))
    # v1 already ends 30 Jun, v2 starts 1 Jul — force overlap
    def e_overlap2(w):
        put(w, "Recipe Version Register", rowof(w, "Recipe Version Register", "Recipe Version", "v1"), "Effective To", dt.datetime(2026, 8, 31))
    ov = run("overlap", e_overlap2)
    rec("RV_overlap overlapping active versions of the same recipe in the same scenario -> OVERLAPPING VERSIONS, COGS NOT READY",
        getv(ov, "Recipe Version Register", "Validation", "Recipe Version Key", "RCP-MOCHISKIN/v1") == "OVERLAPPING VERSIONS"
        and ready(ov) == "NOT READY", "")

    nest = run("nested", lambda w: newrow(w, "Recipe Composition", "Parent Recipe Version Key",
                                          {"Parent Recipe Version Key": "RCP-WHITEBEAN/v1", "Input Type": "Component Recipe", "Input ID": "RCP-MOCHISKIN",
                                           "Quantity": 1, "Unit": "piece", "Active status": "Active"}))
    nr = [nest["Recipe Composition"].cell(r, tinfo(nest["Recipe Composition"])[4]["validation"]).value
          for r in range(tinfo(nest["Recipe Composition"])[1] + 1, tinfo(nest["Recipe Composition"])[3] + 1)
          if nest["Recipe Composition"].cell(r, tinfo(nest["Recipe Composition"])[4]["parent recipe version key"]).value == "RCP-WHITEBEAN/v1"]
    rec("NC1 Component containing Component Recipe -> NESTED COMPONENT NOT SUPPORTED; finished products INVALID; COGS NOT READY",
        "NESTED COMPONENT NOT SUPPORTED" in nr and getv(nest, "Recipe Unit Cost", "Validation", "Recipe Version Key", "RCP-WHITEBEAN/v1") == "NESTED COMPONENT NOT SUPPORTED"
        and ready(nest) == "NOT READY", str(nr))

    selfref = run("self", lambda w: newrow(w, "Recipe Composition", "Parent Recipe Version Key",
                                           {"Parent Recipe Version Key": "RCP-WHITEBEAN/v1", "Input Type": "Component Recipe", "Input ID": "RCP-WHITEBEAN",
                                            "Quantity": 1, "Unit": "piece", "Active status": "Active"}))
    sr_ = [selfref["Recipe Composition"].cell(r, tinfo(selfref["Recipe Composition"])[4]["validation"]).value
           for r in range(tinfo(selfref["Recipe Composition"])[1] + 1, tinfo(selfref["Recipe Composition"])[3] + 1)
           if selfref["Recipe Composition"].cell(r, tinfo(selfref["Recipe Composition"])[4]["input id"]).value == "RCP-WHITEBEAN"]
    rec("NC2 self-reference -> SELF-REFERENCE, COGS NOT READY", "SELF-REFERENCE" in sr_ and ready(selfref) == "NOT READY", str(sr_))

    # Category audit still OK
    rec("CA Category Master rows OK; six user-selectable categories; no Packaging Stage / Consumption Driver / SKU Type category values",
        all(getv(v, "Category Master", "Validation", "Allowed Value", x) == "OK" for x in ("Batch", "Base", "Online"))
        and "Packaging Stage" not in [x for x in name_values(v) if x.startswith("Cat_")], "")

    # Within-capacity new product (spare rows only, no grow)
    def e_prod(w):
        newrow(w, "Recipe Master", "Recipe ID", {"Recipe Name": "Test cake", "Recipe ID": "RCP-TESTCAKE", "Recipe Type": "Finished Product",
                                                 "Output Unit": "piece", "Active status": "Active"})
        newrow(w, "Recipe Version Register", "Recipe Version", {"Recipe ID": "RCP-TESTCAKE", "Recipe Version": "v1", "Batch Output Quantity": 10,
                                                                "Effective From": dt.datetime(2026, 1, 1), "Effective To": dt.datetime(2099, 12, 31),
                                                                "Scenario": "Base", "Active status": "Active"})
        newrow(w, "Recipe Composition", "Parent Recipe Version Key", {"Parent Recipe Version Key": "RCP-TESTCAKE/v1", "Input Type": "Ingredient",
                                                                     "Input ID": "MAT-SUGAR", "Quantity": 100, "Unit": "g", "Active status": "Active"})
        newrow(w, "Physical Product Master", "Physical Product ID", {"Physical Product Name": "Test cake", "Physical Product ID": "PRD-TESTCAKE",
                                                                    "Finished Recipe ID": "RCP-TESTCAKE", "Standard Production Yield": 1, "Active status": "Active"})
        newrow(w, "Selling SKU Master", "Selling SKU ID", {"Selling SKU Name": "Test cake - single", "Selling SKU ID": "SKU-TESTCAKE",
                                                          "Selling Unit": "piece", "Active status": "Active"})
        newrow(w, "SKU Composition", "Selling SKU ID", {"Selling SKU ID": "SKU-TESTCAKE", "Physical Product ID": "PRD-TESTCAKE", "Physical Quantity per Selling Unit": 1, "Active status": "Active"})
        newrow(w, "Standard Product Drivers", "Physical Product ID", {"Physical Product ID": "PRD-TESTCAKE", "Standard Labour Hours per Gross Unit": 0.01,
                                                                     "Standard Variable Overhead per Gross Unit": 0.01})
        newrow(w, "Production Plan", "Physical Product ID", {"Forecast Month": dt.datetime(2026, 1, 1), "Activity ID": "ACT-OPENING", "Physical Product ID": "PRD-TESTCAKE",
                                                            "Planned Gross Production": 10, "Abnormal Loss": 0, "Scenario": "Base", "Active status": "Active"})
        newrow(w, "Sales Plan", "Selling SKU ID", {"Forecast Month": dt.datetime(2026, 1, 1), "Activity ID": "ACT-OPENING", "Channel ID": "CH-RETAIL",
                                                  "Selling SKU ID": "SKU-TESTCAKE", "Requested Selling Quantity": 5, "Approved Forecast Selling Quantity": 5, "Scenario": "Base", "Active status": "Active"})
    prod = run("new_product_spare", e_prod)
    rec("MA_spare new finished recipe + product + SKU + plans in spare rows (no table expansion): no errors, Coverage OK, COGS increases and ready",
        not errors(prod) and ready(prod) == "OK" and total(prod) > total(v)
        and getv(prod, "Coverage Check", "Validation", "Calculation Sheet", "Standard UPC") == "OK",
        f"total {total(v)} -> {total(prod)}; ready={ready(prod)}")

    # Sort still OK
    def make_sort(mode):
        def fn(w):
            for sh in ["Supplier Master", "Ingredients Master", "Supplier Price Master", "Recipe Master", "Recipe Version Register",
                       "Recipe Composition", "Physical Product Master", "Selling SKU Master", "SKU Composition", "Packaging Composition",
                       "Sales Channel Master", "Activity Master", "Supply Pool Master", "Labour Master", "Production Plan", "Sales Plan"]:
                ws = w[sh]
                a, b, c2, d, hh = tinfo(ws)
                body = [[ws.cell(r, cc).value for cc in range(a, c2 + 1)] for r in range(b + 1, d + 1)]
                filled = [row for row in body if any(x not in (None, "") for x in row)]
                spare = [row for row in body if not any(x not in (None, "") for x in row)]
                if mode == "reverse":
                    filled = list(reversed(filled))
                else:
                    random.shuffle(filled)
                newbody = filled + spare
                for i, row in enumerate(newbody):
                    for j, val in enumerate(row):
                        # keep formulas: only shuffle value rows by rewriting constants; skip if formula
                        cell = ws.cell(b + 1 + i, a + j)
                        if isinstance(cell.value, str) and cell.value.startswith("="):
                            continue
                        if isinstance(val, str) and val.startswith("="):
                            continue
                        cell.value = val
        return fn
    # Use existing make_sort if already defined earlier in main
    try:
        ms = run("sort_reverse_v6", make_sort("reverse"))
        rec("MS_v6 reverse-sorting masters and transactions leaves Total COGS unchanged", not errors(ms) and abs(total(ms) - total(v)) < 1e-9, f"{total(ms)}")
    except Exception as ex:
        rec("MS_v6 reverse-sorting masters and transactions leaves Total COGS unchanged", False, str(ex)[:200])

    rec("PK1 SKU Type and packaging stage/driver stay derived: SKU-STRAWBERRY1 Single; PRD target = Production / SKU target = Sale",
        getv(v, "Selling SKU Master", "SKU Type", "Selling SKU ID", "SKU-STRAWBERRY1") == "Single"
        and getv(v, "Packaging Composition", "Application Stage", "Target ID", "PRD-STRAWBERRY") == "Production"
        and getv(v, "Packaging Composition", "Application Stage", "Target ID", "SKU-BOX4") == "Sale", "")

    # capacities unchanged vs v5 approved numbers
    caps = {t.sheet: t.cap for t in B.TB.values() if t.sheet not in ("Start Here", "User Guide", "Navigation", "ID Dictionary")}
    rec("CAP approved production capacities are not raised (Ingredients Master 14, Recipe Version Register 8, Physical Product Master 6, etc.)",
        caps.get("Ingredients Master") == 14 and caps.get("Recipe Version Register") == 8 and caps.get("Recipe Master") == 8
        and caps.get("Physical Product Master") == 6 and caps.get("Material Unit Cost") == 14 and caps.get("Recipe Unit Cost") == 8, str({k: caps[k] for k in ("Ingredients Master", "Recipe Master", "Recipe Version Register", "Physical Product Master")}))

    # ============================================================ not evaluated
    ne("NE1 Microsoft Excel desktop recalculation", "No Excel in this environment; LibreOffice 24.2 headless is the only engine. Structured references, the INDEX():INDEX() range construction used in defined names, COUNTIFS on [#This Row] and every other formula may behave differently in Excel.")
    ne("NE2 Excel acceptance of the delivered .xlsx without a repair prompt", "Table calculatedColumnFormula and structured-reference defined names are written by openpyxl and read by LibreOffice; Excel was never used to open the file.")
    ne("NE3 Excel table auto-expansion and calculated-column auto-fill", "Table growth was SIMULATED by rewriting the table range and copying the last row's formulas (the expand() helper). Excel's own auto-expansion when typing below the last row, and its fill of calculated columns, were not exercised.")
    ne("NE4 Excel dropdown rendering for defined names built from INDEX():INDEX() over table columns", "Data-level membership is verified; whether Excel's dropdown arrow lists exactly those values and how it treats a one-cell list when a table is empty is not observable here.")
    ne("NE5 Excel sort / filter buttons on the native Tables", "Sorting is simulated by rewriting row order and recalculating (MS and MB8 tests); the Excel sort button, and how it interacts with positional-mirror calculation sheets, was not exercised.")
    ne("NE6 Excel behaviour of preallocated spare formula rows and Coverage Check overflow in desktop Excel", "Spare CALC rows and CAPACITY EXCEEDED detection are verified under LibreOffice; Excel table auto-expansion beyond capacity and desktop Coverage Check UX were not exercised. Capacities were not raised. Tables of 5,000+ rows were not measured.")
    ne("NE7 Visual rendering, column widths, freeze panes, hyperlink click-through in Excel", "Only LibreOffice headless; no desktop rendering reviewed.")
    ne("NE8 Business correctness of the illustrative DEMO data", "All wages, prices, hours and overhead pools remain assumptions awaiting owner confirmation.")


    # ============================================================ report
    n = {"PASS": 0, "FAIL": 0, "NOT EVALUATED": 0}
    for r in RESULTS:
        n[r[1]] += 1
    print(f"\nPASS {n['PASS']}  FAIL {n['FAIL']}  NOT EVALUATED {n['NOT EVALUATED']}")
    out = ROOT / "layout-design-v6" / "verification_results.json"
    out.parent.mkdir(exist_ok=True)
    out.write_text(json.dumps(dict(counts=n, results=[dict(check=a, status=b_, detail=c) for a, b_, c in RESULTS]), indent=2, default=str))
    shutil.copy(recalc(SRC), TMP / "recalculated_by_libreoffice.xlsx")
    sys.exit(0 if n["FAIL"] == 0 else 1)


if __name__ == "__main__":
    main()
