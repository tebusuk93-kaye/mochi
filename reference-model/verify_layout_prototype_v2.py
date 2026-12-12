#!/usr/bin/env python3
"""Verification for Atelier_Mochi_Layout_Prototype_v2.xlsx.

Executes LibreOffice headless recalculation (no Excel available -> Excel itself is NE).
Checks: structure, Data Validation, colour audit, recalculated error scan, independent
expected values, dropdown membership of every example value, and scenario mutations.
"""
from __future__ import annotations

import datetime as dt
import json
import re
import shutil
import subprocess
import sys
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter, range_boundaries

ROOT = Path(__file__).resolve().parent
SRC = ROOT / "Atelier_Mochi_Layout_Prototype_v2.xlsx"
TMP = Path("/tmp/lo_verify_v2")
RESULTS: list[tuple[str, str, str]] = []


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


def mutate(name, edits):
    wb = load_workbook(SRC)
    for sheet, addr, val in edits:
        wb[sheet][addr] = val
    p = TMP / f"{name}.xlsx"
    wb.save(p)
    return recalc(p)


def find_cell(wb, sheet, header, key_header, key_value, header_row_guess=None):
    """Return coordinate of `header` column in the row where `key_header` == key_value (table lookup by headers)."""
    ws = wb[sheet]
    for row in ws.iter_rows():
        for c in row:
            if c.value == header:
                hr = c.row
                hc = c.column
                for cc in range(1, ws.max_column + 1):
                    if ws.cell(hr, cc).value == key_header:
                        for r in range(hr + 1, ws.max_row + 1):
                            if ws.cell(r, cc).value == key_value:
                                return ws.cell(r, hc)
    return None


def main():
    TMP.mkdir(exist_ok=True)
    wb = load_workbook(SRC)
    # ---------------------------------------------------------------- structure
    sheets = wb.sheetnames
    expected = ["Start Here", "ID Dictionary", "Lists", "Ingredients Master", "Material Unit Cost", "Recipe Register",
                "Recipe Composition", "Recipe Cost", "Product and SKU Master", "Trading and Events Master",
                "Cost Drivers", "Production Plan", "Sales Plan", "Unit Production Cost", "COGS"]
    rec("S1 required sheets present in order", sheets == expected, str(sheets))
    ntab = 0
    dup_hdr = []
    merged_in_table = []
    for ws in wb:
        for t in ws.tables.values():
            ntab += 1
            a, b, c, d = range_boundaries(t.ref)
            hdrs = [ws.cell(b, cc).value for cc in range(a, c + 1)]
            if len(set(hdrs)) != len(hdrs) or any(not isinstance(h, str) or not h for h in hdrs):
                dup_hdr.append((ws.title, t.name))
            for m in ws.merged_cells.ranges:
                if not (m.max_row < b or m.min_row > d or m.max_col < a or m.min_col > c):
                    merged_in_table.append((ws.title, t.name, str(m)))
            for cc in range(a, c + 1):
                v = ws.cell(b + 1, cc).value
    rec("S2 Excel Tables have unique non-empty headers", not dup_hdr, f"{ntab} tables; problems={dup_hdr}")
    rec("S3 no merged cells inside any table", not merged_in_table, str(merged_in_table))
    ndv = sum(len(ws.data_validations.dataValidation) for ws in wb)
    nlist = sum(1 for ws in wb for dv in ws.data_validations.dataValidation if dv.type == "list")
    rec("S4 Data Validation rules present", ndv > 60 and nlist > 40, f"{ndv} rules ({nlist} dropdown lists)")
    forbidden = []
    formulas = 0
    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    formulas += 1
                    if re.search(r"\b(INDIRECT|OFFSET|XLOOKUP|LET|LAMBDA|FILTER)\(", c.value, re.I):
                        forbidden.append((ws.title, c.coordinate))
    rec("S5 no INDIRECT/OFFSET/XLOOKUP/dynamic-array functions", not forbidden, f"{formulas} formulas; {forbidden[:5]}")

    # ---------------------------------------------------------------- colour audit
    BLUE, GREEN, BLACK = "000000FF", "00008000", "00000000"
    viol = []
    nblue = ngreen = nblack = 0
    for ws in wb:
        if ws.title in ("ID Dictionary",):
            continue
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if v is None or c.font is None:
                    continue
                col = (c.font.color.rgb if c.font.color is not None and c.font.color.type == "rgb" else None)
                if isinstance(v, str) and v.startswith("="):
                    if col == BLUE:
                        viol.append((ws.title, c.coordinate, "formula in blue"))
                    if col == GREEN and re.search(r"[*+]|SUM|COUNT|MAX|MIN|ROUND", v.replace('"+"', "")):
                        viol.append((ws.title, c.coordinate, "green cell has arithmetic/aggregation"))
                    if col == GREEN:
                        ngreen += 1
                    elif col == BLACK:
                        nblack += 1
                elif isinstance(v, (int, float, dt.date, dt.datetime)) and not isinstance(v, bool):
                    if ws.title == "Start Here" and c.row >= 18:
                        continue
                    if ws.title == "Lists" and c.column <= 3:
                        if col != BLUE:
                            viol.append((ws.title, c.coordinate, "list constant not blue"))
                        continue
                    if col == BLUE:
                        nblue += 1
                    else:
                        viol.append((ws.title, c.coordinate, f"numeric/date constant not blue ({col})"))
    rec("C1 colour audit: constants blue, formulas green/black, green = retrieval only", not viol,
        f"blue constants={nblue}, green formulas={ngreen}, black formulas={nblack}; violations={viol[:8]}")

    # ---------------------------------------------------------------- recalc
    rc = recalc(SRC)
    v = load_workbook(rc, data_only=True)
    errs = []
    for ws in v:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:")):
                    errs.append((ws.title, c.coordinate, c.value))
    rec("R1 LibreOffice recalculation: no #-errors or Err: values anywhere", not errs, str(errs[:5]))
    flagged = []
    for ws in v:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value in ("NOT FOUND",):
                    flagged.append((ws.title, c.coordinate))
    rec("R2 no unresolved lookups (NOT FOUND)", not flagged, str(flagged[:5]))

    # ---------------------------------------------------------------- dropdown membership
    bad_members = []
    checked = 0
    for ws in wb:
        wv = v[ws.title]
        for dv in ws.data_validations.dataValidation:
            if dv.type != "list":
                continue
            f1 = dv.formula1
            if f1.startswith('"'):
                allowed = {x.strip() for x in f1.strip('"').split(",")}
            else:
                m = re.match(r"^(?:'([^']+)'|([A-Za-z0-9_]+))!(\$?[A-Z]+\$?\d+:\$?[A-Z]+\$?\d+)$", f1.lstrip("="))
                if not m:
                    bad_members.append((ws.title, str(dv.sqref), f"unparsed {f1}"))
                    continue
                sh = m.group(1) or m.group(2)
                a, b, c2, d = range_boundaries(m.group(3).replace("$", ""))
                allowed = set()
                for r in range(b, d + 1):
                    for cc in range(a, c2 + 1):
                        val = v[sh].cell(r, cc).value
                        if val not in (None, ""):
                            allowed.add(val)
            for rng in str(dv.sqref).split():
                a, b, c2, d = range_boundaries(rng)
                for r in range(b, d + 1):
                    for cc in range(a, c2 + 1):
                        val = wv.cell(r, cc).value
                        if val in (None, ""):
                            continue
                        checked += 1
                        if isinstance(val, dt.datetime):
                            ok = any(isinstance(x, dt.datetime) and x == val for x in allowed)
                        else:
                            ok = val in allowed
                        if not ok:
                            bad_members.append((ws.title, wv.cell(r, cc).coordinate, val))
    rec("D1 every example dropdown value is a member of its dropdown source", not bad_members,
        f"{checked} values checked; failures={bad_members[:6]}")

    # ---------------------------------------------------------------- expected numbers (independent Python)
    price = {"MAT-001": 22.5 / 5, "MAT-002": 18 / 10, "MAT-003": 28 / 2, "MAT-004": 9.6, "MAT-005": 18, "MAT-006": 25,
             "MAT-007": 0, "MAT-009": 8, "MAT-010": 40, "MAT-011": 9}
    cp = {k: p for k, p in price.items()}
    bu = {"MAT-001": 1000, "MAT-002": 1000, "MAT-003": 1000, "MAT-004": 12, "MAT-005": 100, "MAT-006": 500, "MAT-007": 1000,
          "MAT-009": 100, "MAT-010": 50, "MAT-011": 50}
    yl = {"MAT-004": 0.9}
    cu = {k: cp[k] / bu[k] / yl.get(k, 1) for k in cp}
    skin = (120 * cu["MAT-001"] + 40 * cu["MAT-002"] + 100 * cu["MAT-007"]) / 10
    fill = (150 * cu["MAT-003"] + 50 * cu["MAT-002"]) / 10
    dm = {
        "PRD-001": (10 * skin + 10 * fill + 10 * cu["MAT-004"]) / 10,
        "PRD-002": (10 * skin + 10 * fill + 8 * cu["MAT-005"]) / 10,
        "PRD-003": (20 * cu["MAT-006"] + 2000 * cu["MAT-007"]) / 10,
    }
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
    cg = v["COGS"]

    def val(sheet, header, keyh, keyv):
        c = find_cell(v, sheet, header, keyh, keyv)
        return None if c is None else c.value

    checks = []
    for p in gross:
        checks.append((f"DM {p}", val("Unit Production Cost", "Direct materials", "Product ID", p), dm[p]))
        checks.append((f"forecast gross UPC {p}", val("Unit Production Cost", "Gross manufacturing unit cost (forecast)", "Product ID", p), fupc[p]))
        checks.append((f"sellable qty {p}", val("Unit Production Cost", "Planned sellable quantity", "Product ID", p), sellq[p]))
        checks.append((f"sold qty {p}", val("COGS", "Approved sold quantity (from SKU composition)", "Product ID", p), sold[p]))
        checks.append((f"disposed {p}", val("COGS", "Unsold sellable units disposed", "Product ID", p), disp[p]))
    tot_row = None
    for row in cg.iter_rows(min_col=2, max_col=4):
        if row[0].value and str(row[0].value).startswith("L. Total COGS"):
            tot_row = row[2].value
        if row[0].value and str(row[0].value).startswith("A. Manufacturing cost absorbed"):
            checks.append(("T4 A absorbed", row[2].value, absorbed))
        if row[0].value and str(row[0].value).startswith("D. Sold manufacturing"):
            checks.append(("T4 D sold mfg", row[2].value, soldm))
        if row[0].value and str(row[0].value).startswith("K. Unabsorbed"):
            checks.append(("T4 K unabsorbed FOH", row[2].value, unabs))
    checks.append(("T4 L total COGS", tot_row, cogs))
    bad = [(n, a, e) for n, a, e in checks if a is None or abs(a - e) > 1e-6]
    rec("E1 recalculated values match independent Python computation", not bad, f"{len(checks)} figures; mismatches={bad}")

    def flag(sheet, header, keyh, keyv):
        return val(sheet, header, keyh, keyv)

    rec("E2 missing price != confirmed zero",
        flag("Material Unit Cost", "Price status", "Material ID", "MAT-008") == "MISSING PRICE"
        and flag("Material Unit Cost", "Price status", "Material ID", "MAT-007") == "CONFIRMED ZERO"
        and flag("Material Unit Cost", "Cost per usable base unit", "Material ID", "MAT-007") == 0,
        f"MAT-008={flag('Material Unit Cost','Price status','Material ID','MAT-008')}; MAT-007={flag('Material Unit Cost','Price status','Material ID','MAT-007')}")
    rec("E3 effective-dated selection: old price record not used",
        flag("Material Unit Cost", "Purchase price", "Material ID", "MAT-001") == 22.5, "MAT-001 uses PRC-001 not PRC-001-OLD")
    recon = val("COGS", "Validation", "Line", "L. Total COGS for the month (H + I + J + K)")
    rec("E4 company COGS reconciliation reads OK", recon == "OK", str(recon))

    # ---------------------------------------------------------------- scenario mutations
    def get(v2, sheet, header, keyh, keyv):
        c = find_cell(v2, sheet, header, keyh, keyv)
        return None if c is None else c.value

    # reporting month -> Feb 2026
    m1 = load_workbook(mutate("feb", [("Start Here", "C8", dt.datetime(2026, 2, 1))]), data_only=True)
    errs = [(ws.title, c.coordinate, c.value) for ws in m1 for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]
    feb_cogs = get(m1, "COGS", "Amount (CAD)", "Line", "L. Total COGS for the month (H + I + J + K)")
    feb_gross = get(m1, "Unit Production Cost", "Planned gross production", "Product ID", "PRD-001")
    rec("M1 reporting month switched to Feb 2026 recalculates without errors",
        not errs and isinstance(feb_cogs, (int, float)) and feb_gross == 30,
        f"errors={errs[:3]} total COGS={feb_cogs} strawberry gross={feb_gross}")

    # missing price on a used material -> must propagate and be flagged
    ws = load_workbook(SRC)["Ingredients Master"]
    hdr = None
    for row in ws.iter_rows():
        for c in row:
            if c.value == "Purchase price":
                hdr = c
    price_cell = f"{get_column_letter(hdr.column)}{hdr.row + 1}"
    m2 = load_workbook(mutate("miss", [("Ingredients Master", price_cell, None)]), data_only=True)
    st = get(m2, "Material Unit Cost", "Price status", "Material ID", "MAT-001")
    rv = get(m2, "Recipe Cost", "Validation", "Recipe ID", "RCP-003")
    uv = get(m2, "Unit Production Cost", "Validation", "Product ID", "PRD-001")
    cv = get(m2, "COGS", "Validation", "Line", "L. Total COGS for the month (H + I + J + K)")
    rec("M2 missing price on used material propagates: MISSING PRICE > recipe INVALID > UPC INVALID > COGS NOT READY",
        st == "MISSING PRICE" and rv == "INVALID" and uv == "INVALID" and cv == "NOT READY",
        f"status={st} recipe={rv} upc={uv} cogs={cv}")

    # approved > requested
    ws = load_workbook(SRC)["Sales Plan"]
    appr = req = None
    for row in ws.iter_rows():
        for c in row:
            if c.value == "Approved forecast selling quantity":
                appr = c
            if c.value == "Requested selling quantity":
                req = c
    cell = f"{get_column_letter(appr.column)}{appr.row + 2}"
    m3 = load_workbook(mutate("appr", [("Sales Plan", cell, 99)]), data_only=True)
    val3 = get(m3, "Sales Plan", "Validation", "Sales plan ID", "SP-002")
    rec("M3 approved > requested flagged", val3 == "APPROVED > REQUESTED", str(val3))

    # four-piece box composition drives quantity (change 2 -> 3 strawberry per box)
    ws = load_workbook(SRC)["Product and SKU Master"]
    q = None
    for row in ws.iter_rows():
        for c in row:
            if c.value == "Physical quantity per selling unit":
                q = c
    cell = f"{get_column_letter(q.column)}{q.row + 3}"
    m4 = load_workbook(mutate("box3", [("Product and SKU Master", cell, 3)]), data_only=True)
    sold_straw = get(m4, "COGS", "Approved sold quantity (from SKU composition)", "Product ID", "PRD-001")
    rec("M4 SKU composition (not a hardcoded x4) drives sold quantity", sold_straw == 30 + 3 * 8, f"strawberry sold = {sold_straw} (expect 54)")

    # shortage: sell more than sellable
    ws = load_workbook(SRC)["Sales Plan"]
    cell_r = f"{get_column_letter(req.column)}{req.row + 1}"
    cell_a = f"{get_column_letter(appr.column)}{appr.row + 1}"
    m5 = load_workbook(mutate("short", [("Sales Plan", cell_r, 100), ("Sales Plan", cell_a, 100)]), data_only=True)
    sv = get(m5, "COGS", "Validation", "Product ID", "PRD-001")
    cv = get(m5, "COGS", "Validation", "Line", "L. Total COGS for the month (H + I + J + K)")
    rec("M5 sold above sellable is flagged as shortage and blocks COGS readiness",
        isinstance(sv, str) and sv.startswith("SHORTAGE") and cv == "NOT READY", f"t1 validation={sv}; cogs={cv}")

    # pool ambiguity: ACT-002 has two pools -> blank pool must flag
    ws = load_workbook(SRC)["Sales Plan"]
    pcol = None
    for row in ws.iter_rows():
        for c in row:
            if c.value == "Supply pool (only if the event has several)":
                pcol = c
    cell = f"{get_column_letter(pcol.column)}{pcol.row + 5}"
    m6 = load_workbook(mutate("pool", [("Sales Plan", cell, None)]), data_only=True)
    pv = get(m6, "Sales Plan", "Validation", "Sales plan ID", "SP-005")
    pv0 = get(v, "Sales Plan", "Validation", "Sales plan ID", "SP-005")
    p_auto = get(v, "Sales Plan", "Supply pool ID used", "Sales plan ID", "SP-001")
    rec("M6 supply pool auto-retrieved when unique, requires selection when ambiguous",
        p_auto == "POOL-001" and pv0 == "OK" and pv == "SELECT POOL", f"auto={p_auto}; with pick={pv0}; pick removed={pv}")

    n_pass = sum(1 for r in RESULTS if r[1] == "PASS")
    print(f"\n{n_pass}/{len(RESULTS)} PASS")
    out = ROOT / "layout-design-v2" / "verification_results.json"
    out.parent.mkdir(exist_ok=True)
    out.write_text(json.dumps([dict(check=a, status=b, detail=c) for a, b, c in RESULTS], indent=2))
    shutil.copy(rc, TMP / "recalculated_by_libreoffice.xlsx")
    sys.exit(0 if n_pass == len(RESULTS) else 1)


if __name__ == "__main__":
    main()
