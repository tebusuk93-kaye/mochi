#!/usr/bin/env python3
"""Stage 2 v1.2 smoke acceptance (formulas 1.3.4)."""

from __future__ import annotations

import json
import shutil
from datetime import datetime, timezone
from pathlib import Path

import formulas
from openpyxl import load_workbook
from openpyxl.styles import Font

SRC = Path(
    "/cursor/stores/bc-3c8878e9-fc31-40e3-a0a6-f0e1b3d92244/reference-model/"
    "Atelier_Mochi_Reference_Model_V2_Stage2_v1.2.xlsx"
)
OUT_JSON = Path("/tmp/stage2_v12_smoke.json")
WORKDIR = Path("/tmp/stage2-v12-smoke")
FONT_IN = Font(color="0000FF", name="Calibri", size=11)
TOL = 0.02


def set_in(cell, value):
    cell.value = value
    cell.font = FONT_IN


def smap(wb):
    return {s.upper(): s for s in wb.sheetnames}


def ws(wb, name):
    return wb[smap(wb)[name.upper()]]


def near(a, b, tol=TOL):
    try:
        if a in (None, "") and b in (None, ""):
            return True
        if a in (None, "") or b in (None, ""):
            return False
        return abs(float(a) - float(b)) <= tol
    except Exception:
        return str(a) == str(b)


def is_blank(v):
    return v in (None, "")


def recalc(path: Path) -> Path:
    xl = formulas.ExcelModel().loads(str(path)).finish()
    xl.calculate()
    xl.write(dirpath=str(path.parent))
    cands = [
        p
        for p in path.parent.iterdir()
        if p.suffix.upper() == ".XLSX" and p.name != path.name
    ]
    for p in cands:
        if p.stem.upper() == path.stem.upper():
            return p
    if not cands:
        raise RuntimeError(f"no calc output for {path}")
    return cands[0]


def cogs_by_label(w23):
    out = {}
    for r in range(1, 80):
        lab = w23.cell(r, 1).value
        if lab:
            out[str(lab)] = w23.cell(r, 2).value
    return out


def pick(cogs, *names):
    for n in names:
        if n in cogs and cogs[n] is not None:
            return cogs[n]
        for k, v in cogs.items():
            if n.lower() in k.lower():
                return v
    return None


def find_payroll(w20):
    for r in range(1, w20.max_row + 1):
        v = w20.cell(r, 1).value
        if isinstance(v, str) and "Total Active Planned Payroll" in v:
            return w20.cell(r, 2).value
    return None


def find_feasibility(w17):
    for r in range(1, w17.max_row + 1):
        v = w17.cell(r, 1).value
        if isinstance(v, str) and "feasibility fail" in v.lower():
            return w17.cell(r, 2).value
    return None


def find_shortage(w27):
    for r in range(1, w27.max_row + 1):
        v = w27.cell(r, 1).value
        if isinstance(v, str) and "inventory shortage" in v.lower():
            return w27.cell(r, 2).value
    return None


def find_draft_validated(w18):
    draft = validated = None
    for r in range(1, w18.max_row + 1):
        v = w18.cell(r, 1).value
        if not isinstance(v, str):
            continue
        if v.startswith("Draft Revenue"):
            draft = w18.cell(r, 2).value
        if v.startswith("Validated Forecast Revenue"):
            validated = w18.cell(r, 2).value
    return draft, validated


def find_wa_fruit(w27):
    """Return M1 MAT-FRUIT issue rate if present."""
    for r in range(1, w27.max_row + 1):
        if w27.cell(r, 3).value == "MAT-FRUIT" and w27.cell(r, 2).value == "2026-01":
            return {
                "opening_qty": w27.cell(r, 4).value,
                "opening_value": w27.cell(r, 5).value,
                "receipt_qty": w27.cell(r, 6).value,
                "available_qty": w27.cell(r, 12).value,
                "available_value": w27.cell(r, 13).value,
                "issue_rate": w27.cell(r, 14).value,
            }
    return None


def read_core(wb):
    w18 = ws(wb, "18_Revenue Calc")
    w23 = ws(wb, "23_COGS Calc")
    w20 = ws(wb, "20_DL Calc")
    w27 = ws(wb, "27_WC Calc")
    w17 = ws(wb, "17_Quantity Calc")
    cogs = cogs_by_label(w23)
    draft, validated = find_draft_validated(w18)
    return {
        "draft_revenue": draft,
        "validated_revenue": validated,
        "sold_mfg": pick(cogs, "Sold-product manufacturing cost"),
        "disposal": pick(cogs, "Unsold FG disposal"),
        "unalloc_foh": pick(cogs, "Unallocated fixed manufacturing OH"),
        "unabsorbed": pick(cogs, "Unabsorbed manufacturing cost (zero sellable)"),
        "sale_pack": pick(cogs, "Sale-stage packaging"),
        "incurred": pick(cogs, "Total manufacturing cost incurred"),
        "total_cogs": pick(cogs, "Total COGS"),
        "gp": pick(cogs, "Gross Profit (validated)", "Gross Profit"),
        "m2_unalloc_foh": pick(cogs, "M2 Unallocated FOH"),
        "payroll": find_payroll(w20),
        "feasibility_any": find_feasibility(w17),
        "inv_shortage": find_shortage(w27),
        "wa_fruit": find_wa_fruit(w27),
    }


def clone(tag: str) -> Path:
    WORKDIR.mkdir(parents=True, exist_ok=True)
    dest = WORKDIR / f"{tag}.xlsx"
    shutil.copy2(SRC, dest)
    return dest


def run_case(tag: str, mutator) -> dict:
    path = clone(tag)
    wb = load_workbook(path)
    mutator(wb)
    wb.save(path)
    out = recalc(path)
    wb2 = load_workbook(out, data_only=True)
    core = read_core(wb2)
    return {"tag": tag, "core": core}


def main():
    results = []

    # 1. Baseline
    def mut_base(wb):
        return

    r = run_case("baseline", mut_base)
    c = r["core"]
    r["checks"] = {
        "rev_374": near(c["draft_revenue"], 374) and near(c["validated_revenue"], 374),
        "incurred_281": near(c["incurred"], 281),
        "cogs_288": near(c["total_cogs"], 288),
        "gp_86": near(c["gp"], 86),
        "payroll_110": near(c["payroll"], 110),
        "sale_pack_7": near(c["sale_pack"], 7),
        "unalloc_10": near(c["unalloc_foh"], 10),
        "disposal": near(c["disposal"], 41.177778),
        "sold_mfg": near(c["sold_mfg"], 229.822222),
        "feas_pass": c["feasibility_any"] == "PASS",
    }
    r["pass"] = all(r["checks"].values())
    results.append(r)

    # 2. Split STR PP 60 → 30+30
    def mut_split(wb):
        w = ws(wb, "10_Production Plan")
        set_in(w["F4"], 30)  # PP-001
        # second row blank → fill PP-004 style on first empty
        set_in(w["A7"], "PP-004")
        set_in(w["B7"], "2026-01")
        set_in(w["C7"], "POOL-M1")
        set_in(w["D7"], "ACT-M1")
        set_in(w["E7"], "PRD-STR")
        set_in(w["F7"], 30)
        set_in(w["G7"], 0.90)
        set_in(w["H7"], "Active")
        set_in(w["I7"], "split half")

    r = run_case("split_str_30_30", mut_split)
    c = r["core"]
    r["checks"] = {
        "cogs_still_288": near(c["total_cogs"], 288),
        "incurred_281": near(c["incurred"], 281),
        "sold_mfg": near(c["sold_mfg"], 229.822222),
    }
    r["pass"] = all(r["checks"].values())
    results.append(r)

    # 3. Zero all M1 prod + sales qty
    def mut_zero(wb):
        w10 = ws(wb, "10_Production Plan")
        for rrow in range(4, 7):
            set_in(w10.cell(rrow, 6), 0)
        w9 = ws(wb, "09_Sales Plan")
        for rrow in range(4, 9):
            set_in(w9.cell(rrow, 8), 0)
            set_in(w9.cell(rrow, 9), 0)

    r = run_case("zero_m1_prod_sales", mut_zero)
    c = r["core"]
    r["checks"] = {
        "payroll_110": near(c["payroll"], 110),
        "cogs_170": near(c["total_cogs"], 170),
        "incurred_170": near(c["incurred"], 170),
    }
    r["pass"] = all(r["checks"].values())
    results.append(r)

    # 4. M2 STR sale qty1 no production
    def mut_m2_sale(wb):
        w9 = ws(wb, "09_Sales Plan")
        # use row 9 (first blank after 5 sales)
        set_in(w9["A9"], "SP-006")
        set_in(w9["B9"], "2026-02")
        set_in(w9["C9"], "POOL-M2")
        set_in(w9["D9"], "ACT-M2")
        set_in(w9["E9"], "CH-RETAIL")
        set_in(w9["F9"], "CUST-WALKIN")
        set_in(w9["G9"], "SKU-STR")
        set_in(w9["H9"], 1)
        set_in(w9["I9"], 1)
        set_in(w9["L9"], "Base")
        set_in(w9["M9"], "Active")

    r = run_case("m2_sale_no_prod", mut_m2_sale)
    c = r["core"]
    r["checks"] = {
        "feas_fail": c["feasibility_any"] == "FAIL",
        "validated_blank": is_blank(c["validated_revenue"]),
    }
    r["pass"] = all(r["checks"].values())
    results.append(r)

    # 5. Opening MAT-FRUIT 60 qty + 60 value (purchases remain 60) → WA 0.8
    def mut_open(wb):
        w16 = ws(wb, "16_Opening Balances")
        # MAT-FRUIT is materials row 7 → opening row 7 (4+(7-4)=7)
        set_in(w16["B7"], 60)
        set_in(w16["C7"], 60)

    r = run_case("wa_opening_fruit", mut_open)
    c = r["core"]
    wa = c.get("wa_fruit") or {}
    r["checks"] = {
        "issue_rate_0_8": near(wa.get("issue_rate"), 0.8),
        "available_qty_120": near(wa.get("available_qty"), 120),
        "available_value_96": near(wa.get("available_value"), 96),
    }
    r["pass"] = all(r["checks"].values())
    results.append(r)

    # 6. Burden 10%
    def mut_burden(wb):
        w5 = ws(wb, "05_Labour")
        set_in(w5["D27"], 0.10)

    r = run_case("burden_10pct", mut_burden)
    c = r["core"]
    r["checks"] = {
        "payroll_121": near(c["payroll"], 121),
        "cogs_299": near(c["total_cogs"], 299),
    }
    r["pass"] = all(r["checks"].values())
    results.append(r)

    summary = {
        "engine": "formulas 1.3.4",
        "workbook": str(SRC),
        "generated_utc": datetime.now(timezone.utc).isoformat(),
        "results": results,
        "all_pass": all(x["pass"] for x in results),
    }
    OUT_JSON.write_text(json.dumps(summary, indent=2, default=str))
    print(json.dumps({k: summary[k] for k in ("all_pass", "generated_utc")}, indent=2))
    for x in results:
        print(x["tag"], "PASS" if x["pass"] else "FAIL", x["checks"])
        if not x["pass"]:
            print("  core:", {k: x["core"].get(k) for k in (
                "draft_revenue", "validated_revenue", "incurred", "total_cogs",
                "gp", "payroll", "sold_mfg", "disposal", "unalloc_foh",
                "unabsorbed", "sale_pack", "feasibility_any", "wa_fruit",
            )})


if __name__ == "__main__":
    main()
