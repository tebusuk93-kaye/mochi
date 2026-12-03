#!/usr/bin/env python3
"""Stage 2 v1.3 smoke acceptance (formulas 1.3.4) — §9 release-blocking tests.

Recalculates the actual XLSX via formulas ExcelModel (not a parallel Python model).
"""

from __future__ import annotations

import json
import shutil
from datetime import datetime, timezone
from pathlib import Path

import formulas
from openpyxl import load_workbook
from openpyxl.styles import Font

SRC = Path("/agent/repos/mochi/reference-model/Atelier_Mochi_Reference_Model_V2_Stage2_v1.3.xlsx")
OUT_JSON = Path("/tmp/stage2_v13_smoke.json")
WORKDIR = Path("/tmp/stage2-v13-smoke")
FONT_IN = Font(color="0000FF", name="Calibri", size=11)
TOL = 0.02
ENGINE = "formulas 1.3.4"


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
    for r in range(1, 100):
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


def find_payroll_id(w20):
    for r in range(1, w20.max_row + 1):
        v = w20.cell(r, 1).value
        if isinstance(v, str) and "Payroll identity" in v:
            return w20.cell(r, 2).value
    return None


def find_unalloc_payroll(w20):
    for r in range(1, w20.max_row + 1):
        v = w20.cell(r, 1).value
        if isinstance(v, str) and "Unallocated payroll total" in v:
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
    draft = validated = ready = None
    for r in range(1, w18.max_row + 1):
        v = w18.cell(r, 1).value
        if not isinstance(v, str):
            continue
        if v.startswith("Draft Revenue ("):
            draft = w18.cell(r, 2).value
        if v.startswith("Validated Forecast Revenue"):
            validated = w18.cell(r, 2).value
        if v.startswith("Plan Ready"):
            ready = w18.cell(r, 2).value
    return draft, validated, ready


def find_wa_fruit(w27, month="2026-01"):
    for r in range(1, w27.max_row + 1):
        if w27.cell(r, 3).value == "MAT-FRUIT" and w27.cell(r, 2).value == month:
            return {
                "opening_qty": w27.cell(r, 4).value,
                "opening_value": w27.cell(r, 5).value,
                "receipt_qty": w27.cell(r, 6).value,
                "consume": w27.cell(r, 11).value,
                "consume_value": w27.cell(r, 15).value,
                "closing_qty": w27.cell(r, 16).value,
                "closing_value": w27.cell(r, 17).value,
                "available_qty": w27.cell(r, 12).value,
                "available_value": w27.cell(r, 13).value,
                "issue_rate": w27.cell(r, 14).value,
            }
    return None


def find_month_cogs(w23, month):
    for r in range(1, w23.max_row + 1):
        if w23.cell(r, 1).value == month:
            return {
                "draft": w23.cell(r, 2).value,
                "validated": w23.cell(r, 3).value,
                "incurred": w23.cell(r, 4).value,
                "sold": w23.cell(r, 5).value,
                "disposal": w23.cell(r, 6).value,
                "unalloc_foh": w23.cell(r, 7).value,
                "unabsorbed": w23.cell(r, 8).value,
                "sale_pack": w23.cell(r, 9).value,
                "total_cogs": w23.cell(r, 10).value,
            }
    return None


def find_upc_dl_pack(w22, product="PRD-STR", month="2026-01"):
    total_dl = 0.0
    total_pack = 0.0
    n = 0
    for r in range(1, w22.max_row + 1):
        if w22.cell(r, 2).value == product and w22.cell(r, 4).value == month:
            dl = w22.cell(r, 9).value
            pk = w22.cell(r, 12).value
            if isinstance(dl, (int, float)):
                total_dl += float(dl)
            if isinstance(pk, (int, float)):
                total_pack += float(pk)
            n += 1
    return {"n": n, "dl": total_dl, "pack": total_pack}


def find_dup_opkey(w17):
    for r in range(1, w17.max_row + 1):
        v = w17.cell(r, 1).value
        if isinstance(v, str) and "Duplicate operational" in v:
            return w17.cell(r, 2).value
    return None


def find_demand_cov(w17):
    for r in range(1, w17.max_row + 1):
        v = w17.cell(r, 1).value
        if isinstance(v, str) and "Demand keys missing" in v:
            return w17.cell(r, 2).value
    return None


def read_core(wb):
    w18 = ws(wb, "18_Revenue Calc")
    w23 = ws(wb, "23_COGS Calc")
    w20 = ws(wb, "20_DL Calc")
    w27 = ws(wb, "27_WC Calc")
    w17 = ws(wb, "17_Quantity Calc")
    w22 = ws(wb, "22_UPC Calc")
    cogs = cogs_by_label(w23)
    draft, validated, ready = find_draft_validated(w18)
    return {
        "draft_revenue": draft,
        "validated_revenue": validated,
        "ready": ready,
        "sold_mfg": pick(cogs, "Sold-product manufacturing cost"),
        "disposal": pick(cogs, "Unsold FG disposal"),
        "unalloc_foh": pick(cogs, "Unallocated fixed manufacturing OH"),
        "unabsorbed": pick(cogs, "Unabsorbed manufacturing cost (zero sellable)"),
        "sale_pack": pick(cogs, "Sale-stage packaging"),
        "incurred": pick(cogs, "Total manufacturing cost incurred"),
        "total_cogs": pick(cogs, "Total COGS"),
        "gp": pick(cogs, "Gross Profit (validated)", "Gross Profit"),
        "payroll": find_payroll(w20),
        "payroll_id": find_payroll_id(w20),
        "unalloc_payroll": find_unalloc_payroll(w20),
        "feasibility_any": find_feasibility(w17),
        "inv_shortage": find_shortage(w27),
        "wa_fruit_m1": find_wa_fruit(w27, "2026-01"),
        "wa_fruit_m2": find_wa_fruit(w27, "2026-02"),
        "m1": find_month_cogs(w23, "2026-01"),
        "m2": find_month_cogs(w23, "2026-02"),
        "m3": find_month_cogs(w23, "2026-03"),
        "str_upc": find_upc_dl_pack(w22, "PRD-STR", "2026-01"),
        "dup_opkey": find_dup_opkey(w17),
        "demand_cov": find_demand_cov(w17),
    }


def clone(tag: str) -> Path:
    WORKDIR.mkdir(parents=True, exist_ok=True)
    dest = WORKDIR / f"{tag}.xlsx"
    shutil.copy2(SRC, dest)
    return dest


def run_case(tag: str, mutator, expected: dict) -> dict:
    path = clone(tag)
    wb = load_workbook(path)
    mutated = mutator(wb) or []
    wb.save(path)
    out = recalc(path)
    wb2 = load_workbook(out, data_only=True)
    core = read_core(wb2)
    checks = {}
    for k, exp in expected.items():
        if callable(exp):
            checks[k] = bool(exp(core))
        else:
            # dotted path support
            parts = k.split(".")
            actual = core
            for p in parts:
                if isinstance(actual, dict):
                    actual = actual.get(p)
                else:
                    actual = None
                    break
            checks[k] = near(actual, exp) if not isinstance(exp, str) else (actual == exp)
    passed = all(checks.values())
    return {
        "tag": tag,
        "mutated_cells": mutated,
        "expected": {k: (v if not callable(v) else "<predicate>") for k, v in expected.items()},
        "actual": {k: core.get(k.split(".")[0]) for k in expected},
        "core": core,
        "checks": checks,
        "result": "PASS" if passed else "FAIL",
        "engine": ENGINE,
        "recon": "formulas ExcelModel recalculation of mutated XLSX",
    }


def main():
    results = []

    # 1. M1 baseline
    results.append(
        run_case(
            "01_m1_baseline",
            lambda wb: [],
            {
                "draft_revenue": 374,
                "validated_revenue": 374,
                "incurred": 281,
                "total_cogs": 288,
                "gp": 86,
                "payroll": 110,
                "feasibility_any": "PASS",
                "ready": "READY",
            },
        )
    )

    # 2. M2 baseline COGS 60
    results.append(
        run_case(
            "02_m2_baseline_cogs_60",
            lambda wb: [],
            {"m2.total_cogs": 60, "m2.unalloc_foh": 60},
        )
    )

    # 3. Same-pool split 60→30+30
    def mut_same_pool(wb):
        w = ws(wb, "10_Production Plan")
        set_in(w["F4"], 30)
        set_in(w["A7"], "PP-004")
        set_in(w["B7"], "2026-01")
        set_in(w["C7"], "POOL-M1")
        set_in(w["D7"], "ACT-M1")
        set_in(w["E7"], "PRD-STR")
        set_in(w["F7"], 30)
        set_in(w["G7"], 0.90)
        set_in(w["H7"], "Active")
        return ["10_Production Plan!F4=30", "10_Production Plan!A7:H7=PP-004 30 STR POOL-M1"]

    results.append(
        run_case(
            "03_same_pool_split",
            mut_same_pool,
            {"total_cogs": 288, "incurred": 281, "draft_revenue": 374},
        )
    )

    # 4. Cross-pool split
    def mut_cross_pool(wb):
        w10 = ws(wb, "10_Production Plan")
        set_in(w10["F4"], 30)  # original STR → 30
        set_in(w10["A7"], "PP-004")
        set_in(w10["B7"], "2026-01")
        set_in(w10["C7"], "POOL-M2")
        set_in(w10["D7"], "ACT-M1")
        set_in(w10["E7"], "PRD-STR")
        set_in(w10["F7"], 30)
        set_in(w10["G7"], 0.90)
        set_in(w10["H7"], "Active")
        # OpKey for STR in POOL-M2 M1
        w15 = ws(wb, "15_Operational Keys")
        # first empty after OK-007 is row 11 (4+7)
        set_in(w15["A11"], "OK-008")
        set_in(w15["B11"], "Base")
        set_in(w15["C11"], "2026-01")
        set_in(w15["D11"], "POOL-M2")
        set_in(w15["E11"], "PRD-STR")
        set_in(w15["G11"], "Active")
        # Move 20 STR singles (SP-001) to pool 2
        w9 = ws(wb, "09_Sales Plan")
        set_in(w9["C4"], "POOL-M2")
        return [
            "10!F4=30",
            "10!A7:H7=PP-004 STR 30 POOL-M2",
            "15!A11:G11=OK-008 Base|2026-01|POOL-M2|PRD-STR",
            "09!C4=POOL-M2",
        ]

    results.append(
        run_case(
            "04_cross_pool_split",
            mut_cross_pool,
            {
                "total_cogs": 288,
                "incurred": 281,
                "draft_revenue": 374,
                "feasibility_any": "PASS",
                "str_upc.dl": 60,
                "str_upc.pack": 5.4,
            },
        )
    )

    # 5. WA opening fruit
    def mut_wa(wb):
        w16 = ws(wb, "16_Opening Balances")
        set_in(w16["B7"], 60)
        set_in(w16["C7"], 60)
        return ["16_Opening Balances!B7=60", "16_Opening Balances!C7=60"]

    results.append(
        run_case(
            "05_wa_opening_fruit",
            mut_wa,
            {
                "wa_fruit_m1.issue_rate": 0.8,
                "wa_fruit_m1.closing_value": 48,
                "wa_fruit_m1.consume_value": 48,
                "total_cogs": 300,
            },
        )
    )

    # 6. M2 production changes M2 consume not M1
    def mut_m2_prod(wb):
        w10 = ws(wb, "10_Production Plan")
        set_in(w10["A7"], "PP-M2-STR")
        set_in(w10["B7"], "2026-02")
        set_in(w10["C7"], "POOL-M2")
        set_in(w10["D7"], "ACT-M2")
        set_in(w10["E7"], "PRD-STR")
        set_in(w10["F7"], 10)
        set_in(w10["G7"], 0.90)
        set_in(w10["H7"], "Active")
        # purchases for M2 materials (minimal)
        w12 = ws(wb, "12_Purchase Plan")
        row = 15
        for mat, qty in [
            ("MAT-GF", 1),
            ("MAT-ST", 1),
            ("MAT-FILL", 10),
            ("MAT-FRUIT", 10),
            ("MAT-WRAP", 9),
        ]:
            set_in(w12.cell(row, 1), f"PU-M2-{mat}")
            set_in(w12.cell(row, 2), "2026-02")
            set_in(w12.cell(row, 3), mat)
            set_in(w12.cell(row, 4), qty)
            set_in(w12.cell(row, 5), "Active")
            set_in(w12.cell(row, 6), "SUP-DEMO")
            row += 1
        return ["10!PP-M2-STR gross=10", "12!M2 purchases for STR materials"]

    def pred_m2_consume(core):
        m1 = core.get("wa_fruit_m1") or {}
        m2 = core.get("wa_fruit_m2") or {}
        # M1 consume stays 60; M2 consume becomes 10
        return near(m1.get("consume"), 60) and near(m2.get("consume"), 10)

    results.append(
        run_case(
            "06_m2_prod_month_consume",
            mut_m2_prod,
            {"wa_month_split": pred_m2_consume},
        )
    )

    # 7. Nonzero M2 operating fixture
    def mut_m2_ops(wb):
        mut_m2_prod(wb)
        w9 = ws(wb, "09_Sales Plan")
        set_in(w9["A9"], "SP-M2-001")
        set_in(w9["B9"], "2026-02")
        set_in(w9["C9"], "POOL-M2")
        set_in(w9["D9"], "ACT-M2")
        set_in(w9["E9"], "CH-RETAIL")
        set_in(w9["F9"], "CUST-WALKIN")
        set_in(w9["G9"], "SKU-STR")
        set_in(w9["H9"], 5)
        set_in(w9["I9"], 5)
        set_in(w9["L9"], "Base")
        set_in(w9["M9"], "Active")
        w11 = ws(wb, "11_Shift Plan")
        set_in(w11["A7"], "SH-M2-001")
        set_in(w11["B7"], "2026-02")
        set_in(w11["C7"], "POOL-M2")
        set_in(w11["D7"], "LAB-PROD")
        set_in(w11["E7"], 1)
        set_in(w11["F7"], 1.0)
        set_in(w11["G7"], 1)
        set_in(w11["H7"], "PRD-STR")
        set_in(w11["I7"], "SES-M2")
        set_in(w11["L7"], "Direct Production")
        set_in(w11["M7"], "Active")
        return ["M2 sales SP-M2-001 qty5", "M2 shift SH-M2-001", "M2 prod+purchases"]

    def pred_m2_ops(core):
        m2 = core.get("m2") or {}
        return (
            isinstance(m2.get("total_cogs"), (int, float))
            and float(m2["total_cogs"]) > 60
            and isinstance(m2.get("draft"), (int, float))
            and float(m2["draft"]) > 0
        )

    results.append(
        run_case(
            "07_nonzero_m2_ops",
            mut_m2_ops,
            {"m2_ops_nonzero": pred_m2_ops},
        )
    )

    # 8. Third month coverage
    results.append(
        run_case(
            "08_third_month_coverage",
            lambda wb: [],
            {
                "m3.total_cogs": 60,
                "m3.unalloc_foh": 60,
            },
        )
    )

    # 9. Shared-session blank product
    def mut_session(wb):
        w11 = ws(wb, "11_Shift Plan")
        set_in(w11["H4"], "")  # blank product on SH-001
        set_in(w11["I4"], "SES-SHARED")
        return ["11_Shift Plan!H4=blank", "11_Shift Plan!I4=SES-SHARED"]

    def pred_session(core):
        # cost not omitted: payroll still 110; identity holds; unalloc may be 0 if allocated by month gross
        return (
            near(core.get("payroll"), 110)
            and core.get("payroll_id") == "PASS"
            and near(core.get("incurred"), 281)  # still in UPC via session share
        )

    results.append(
        run_case(
            "09_shared_session",
            mut_session,
            {"session_identity": pred_session},
        )
    )

    # 10. Zero-output COGS 170
    def mut_zero(wb):
        w10 = ws(wb, "10_Production Plan")
        for rrow in range(4, 7):
            set_in(w10.cell(rrow, 6), 0)
        w9 = ws(wb, "09_Sales Plan")
        for rrow in range(4, 9):
            set_in(w9.cell(rrow, 8), 0)
            set_in(w9.cell(rrow, 9), 0)
        return ["zero M1 prod F4:F6", "zero M1 sales H/I"]

    results.append(
        run_case(
            "10_zero_output_170",
            mut_zero,
            {"payroll": 110, "total_cogs": 170, "incurred": 170},
        )
    )

    # 11. Invalid active sales channel → not READY
    def mut_bad_channel(wb):
        w9 = ws(wb, "09_Sales Plan")
        set_in(w9["E4"], "CH-DOES-NOT-EXIST")
        return ["09_Sales Plan!E4=CH-DOES-NOT-EXIST"]

    results.append(
        run_case(
            "11_invalid_sales_channel",
            mut_bad_channel,
            {
                "ready": "NOT READY",
                "validated_revenue": "",  # blank — near handles None/"" 
            },
        )
    )
    # fix blank check for validated
    r = results[-1]
    r["checks"]["validated_revenue"] = is_blank(r["core"].get("validated_revenue"))
    r["result"] = "PASS" if all(r["checks"].values()) else "FAIL"

    # 12. Demand without OpKey
    def mut_demand_no_key(wb):
        w9 = ws(wb, "09_Sales Plan")
        set_in(w9["A9"], "SP-NOKEY")
        set_in(w9["B9"], "2026-01")
        set_in(w9["C9"], "POOL-NEW")
        set_in(w9["D9"], "ACT-M1")
        set_in(w9["E9"], "CH-RETAIL")
        set_in(w9["F9"], "CUST-WALKIN")
        set_in(w9["G9"], "SKU-STR")
        set_in(w9["H9"], 1)
        set_in(w9["I9"], 1)
        set_in(w9["L9"], "Base")
        set_in(w9["M9"], "Active")
        return ["09!SP-NOKEY POOL-NEW without OpKey"]

    results.append(
        run_case(
            "12_demand_without_opkey",
            mut_demand_no_key,
            {"demand_cov": "FAIL", "ready": "NOT READY"},
        )
    )
    r = results[-1]
    r["checks"]["validated_blank"] = is_blank(r["core"].get("validated_revenue"))
    r["result"] = "PASS" if all(r["checks"].values()) else "FAIL"

    # 13. Duplicate OpKey
    def mut_dup(wb):
        w15 = ws(wb, "15_Operational Keys")
        set_in(w15["A11"], "OK-DUP")
        set_in(w15["B11"], "Base")
        set_in(w15["C11"], "2026-01")
        set_in(w15["D11"], "POOL-M1")
        set_in(w15["E11"], "PRD-STR")  # duplicates OK-001 composite
        set_in(w15["G11"], "Active")
        return ["15!OK-DUP duplicates Base|2026-01|POOL-M1|PRD-STR"]

    results.append(
        run_case(
            "13_duplicate_opkey",
            mut_dup,
            {"dup_opkey": "FAIL", "ready": "NOT READY"},
        )
    )

    # 14. Effective-dated wage helper (override on shift)
    def mut_wage(wb):
        w11 = ws(wb, "11_Shift Plan")
        set_in(w11["J4"], 22)  # wage override
        return ["11_Shift Plan!J4=22 wage override"]

    def pred_wage(core):
        # 3 hrs * 22 = 66 instead of 60 → payroll 116
        return near(core.get("payroll"), 116)

    results.append(
        run_case(
            "14_effective_wage_override",
            mut_wage,
            {"wage_override": pred_wage},
        )
    )

    # 15. Purchase unit cost override
    def mut_price(wb):
        w12 = ws(wb, "12_Purchase Plan")
        set_in(w12["G7"], 0.99)  # MAT-FRUIT override (PU-004 row 7)
        return ["12_Purchase Plan!G7=0.99 fruit override"]

    def pred_price(core):
        wa = core.get("wa_fruit_m1") or {}
        # issue rate should reflect 0.99 receipt price (not 0.60)
        return isinstance(wa.get("issue_rate"), (int, float)) and float(wa["issue_rate"]) > 0.9

    results.append(
        run_case(
            "15_purchase_price_override",
            mut_price,
            {"purchase_override": pred_price},
        )
    )

    # 16. Tax basis — TAX-DEMO-0 exclusive; net = entered (already in baseline revenue)
    results.append(
        run_case(
            "16_tax_basis_exclusive_zero",
            lambda wb: [],
            {"draft_revenue": 374},  # net revenue path with Tax Exclusive rate 0
        )
    )

    # 17. Sale without production when OpKey exists
    def mut_m2_sale(wb):
        w9 = ws(wb, "09_Sales Plan")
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
        return ["09!SP-006 M2 sale no production"]

    results.append(
        run_case(
            "17_sale_without_production",
            mut_m2_sale,
            {"feasibility_any": "FAIL"},
        )
    )
    r = results[-1]
    r["checks"]["validated_blank"] = is_blank(r["core"].get("validated_revenue"))
    r["checks"]["not_ready"] = r["core"].get("ready") == "NOT READY"
    r["result"] = "PASS" if all(r["checks"].values()) else "FAIL"

    pass_n = sum(1 for x in results if x["result"] == "PASS")
    fail_n = sum(1 for x in results if x["result"] == "FAIL")
    ne_n = sum(1 for x in results if x["result"] == "NOT EVALUATED")
    summary = {
        "engine": ENGINE,
        "workbook": str(SRC),
        "generated_utc": datetime.now(timezone.utc).isoformat(),
        "pass": pass_n,
        "fail": fail_n,
        "not_evaluated": ne_n,
        "all_pass": fail_n == 0 and ne_n == 0,
        "results": results,
    }
    OUT_JSON.write_text(json.dumps(summary, indent=2, default=str))
    # also store copy
    store = Path(
        "/cursor/stores/bc-3c8878e9-fc31-40e3-a0a6-f0e1b3d92244/docs/stage2-v13-smoke.json"
    )
    store.write_text(json.dumps(summary, indent=2, default=str))
    print(json.dumps({"pass": pass_n, "fail": fail_n, "not_evaluated": ne_n, "all_pass": summary["all_pass"]}, indent=2))
    for x in results:
        print(x["tag"], x["result"], {k: v for k, v in x["checks"].items() if not v} or "all checks ok")
        if x["result"] != "PASS":
            print("  core snippet:", {k: x["core"].get(k) for k in (
                "draft_revenue", "validated_revenue", "ready", "incurred", "total_cogs",
                "gp", "payroll", "feasibility_any", "str_upc", "m2", "m3",
                "wa_fruit_m1", "wa_fruit_m2", "demand_cov", "dup_opkey", "payroll_id",
            )})


if __name__ == "__main__":
    main()
