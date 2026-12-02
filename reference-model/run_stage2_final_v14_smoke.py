#!/usr/bin/env python3
"""Stage 2 Final v1.4 smoke acceptance (formulas 1.3.4).

Recalculates the actual XLSX via formulas ExcelModel (not a parallel Python model).
Covers freeze paths + P0-1..P0-4 + separate nonzero M1+M2 operating fixture.
"""

from __future__ import annotations

import json
import shutil
from datetime import datetime, timezone
from pathlib import Path

import formulas
from openpyxl import load_workbook
from openpyxl.styles import Font

SRC = Path(
    "/agent/repos/mochi/reference-model/"
    "Atelier_Mochi_Reference_Model_V2_Stage2_Final_v1.4.xlsx"
)
OUT_JSON = Path("/tmp/stage2_final_v14_smoke.json")
WORKDIR = Path("/tmp/stage2-final-v14-smoke")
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
    for r in range(1, 120):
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


def find_label(w, substr):
    for r in range(1, w.max_row + 1):
        v = w.cell(r, 1).value
        if isinstance(v, str) and substr.lower() in v.lower():
            return w.cell(r, 2).value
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
                "receipt_value": w27.cell(r, 8).value,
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


def find_ok_dl(w20):
    """Allocated Forecast DL by OpKey from Table G (col L)."""
    out = {}
    for r in range(1, w20.max_row + 1):
        oid = w20.cell(r, 1).value
        if isinstance(oid, str) and oid.startswith("OK-"):
            out[oid] = {
                "product": w20.cell(r, 4).value,
                "session": w20.cell(r, 7).value,
                "product_dl": w20.cell(r, 10).value,
                "session_dl": w20.cell(r, 11).value,
                "allocated_dl": w20.cell(r, 12).value,
            }
    return out


def find_purch_txn_fruit(w27):
    rows = []
    for r in range(1, w27.max_row + 1):
        if w27.cell(r, 4).value == "MAT-FRUIT" and isinstance(w27.cell(r, 1).value, str):
            if str(w27.cell(r, 1).value).startswith("PU-"):
                rows.append(
                    {
                        "id": w27.cell(r, 1).value,
                        "qty": w27.cell(r, 6).value,
                        "eff_price": w27.cell(r, 12).value,
                        "receipt_qty": w27.cell(r, 13).value,
                        "receipt_value": w27.cell(r, 14).value,
                        "validation": w27.cell(r, 15).value,
                    }
                )
    return rows


def read_core(wb):
    w18 = ws(wb, "18_Revenue Calc")
    w23 = ws(wb, "23_COGS Calc")
    w20 = ws(wb, "20_DL Calc")
    w27 = ws(wb, "27_WC Calc")
    w17 = ws(wb, "17_Quantity Calc")
    w22 = ws(wb, "22_UPC Calc")
    w36 = ws(wb, "36_Model Checks")
    cogs = cogs_by_label(w23)
    draft, validated, ready = find_draft_validated(w18)
    return {
        "draft_revenue": draft,
        "validated_revenue": validated,
        "ready": ready,
        "overall_readiness": find_label(w36, "Overall Readiness"),
        "sold_mfg": pick(cogs, "Sold-product manufacturing cost"),
        "disposal": pick(cogs, "Unsold FG disposal"),
        "unalloc_foh": pick(cogs, "Unallocated fixed manufacturing OH"),
        "unabsorbed": pick(cogs, "Unabsorbed manufacturing cost (zero sellable)"),
        "sale_pack": pick(cogs, "Sale-stage packaging"),
        "incurred": pick(cogs, "Total manufacturing cost incurred"),
        "total_cogs": pick(cogs, "Total COGS"),
        "gp": pick(cogs, "Gross Profit (validated)", "Gross Profit"),
        "payroll": find_label(w20, "Total Active Planned Payroll"),
        "payroll_id": find_label(w20, "Payroll identity"),
        "unalloc_payroll": find_label(w20, "Unallocated payroll total"),
        "feasibility_any": find_label(w17, "feasibility fail"),
        "inv_shortage": find_label(w27, "inventory shortage"),
        "src_recon": pick(cogs, "Independent source vs disposition recon"),
        "src_vs_alloc": pick(cogs, "Source vs allocated-path"),
        "wa_fruit_m1": find_wa_fruit(w27, "2026-01"),
        "wa_fruit_m2": find_wa_fruit(w27, "2026-02"),
        "m1": find_month_cogs(w23, "2026-01"),
        "m2": find_month_cogs(w23, "2026-02"),
        "m3": find_month_cogs(w23, "2026-03"),
        "str_upc": find_upc_dl_pack(w22, "PRD-STR", "2026-01"),
        "dup_opkey": find_label(w17, "Duplicate operational"),
        "demand_cov": find_label(w17, "Demand keys missing"),
        "ok_dl": find_ok_dl(w20),
        "fruit_txns": find_purch_txn_fruit(w27),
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

    # 1. Baseline readiness OK + validated 374 + COGS 288 + GP 86
    results.append(
        run_case(
            "01_baseline_readiness",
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
                "overall_readiness": "OK",
                "src_recon": "PASS",
                "src_vs_alloc": "PASS",
            },
        )
    )

    # 2. M2/M3 COGS 60
    results.append(
        run_case(
            "02_m2_m3_cogs_60",
            lambda wb: [],
            {
                "m2.total_cogs": 60,
                "m2.unalloc_foh": 60,
                "m3.total_cogs": 60,
                "m3.unalloc_foh": 60,
            },
        )
    )

    # 3. Same-pool split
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
        set_in(w["I7"], "SES-001")
        return ["10!F4=30", "10!PP-004 30 STR same pool SES-001"]

    results.append(
        run_case(
            "03_same_pool_split",
            mut_same_pool,
            {"total_cogs": 288, "incurred": 281, "draft_revenue": 374},
        )
    )

    # 4. Cross-pool split freeze COGS 288
    def mut_cross_pool(wb):
        w10 = ws(wb, "10_Production Plan")
        set_in(w10["F4"], 30)
        set_in(w10["A7"], "PP-004")
        set_in(w10["B7"], "2026-01")
        set_in(w10["C7"], "POOL-M2")
        set_in(w10["D7"], "ACT-M1")
        set_in(w10["E7"], "PRD-STR")
        set_in(w10["F7"], 30)
        set_in(w10["G7"], 0.90)
        set_in(w10["H7"], "Active")
        set_in(w10["I7"], "SES-001")
        w15 = ws(wb, "15_Operational Keys")
        set_in(w15["A11"], "OK-008")
        set_in(w15["B11"], "Base")
        set_in(w15["C11"], "2026-01")
        set_in(w15["D11"], "POOL-M2")
        set_in(w15["E11"], "PRD-STR")
        set_in(w15["G11"], "Active")
        w9 = ws(wb, "09_Sales Plan")
        set_in(w9["C4"], "POOL-M2")
        return ["cross-pool STR split SES-001"]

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
        return ["16!B7/C7=60"]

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

    # 6. M2 +10 STR production → M2 material consume only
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
        set_in(w10["I7"], "SES-M2")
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
        return ["M2 prod+purchases"]

    def pred_m2_consume(core):
        m1 = core.get("wa_fruit_m1") or {}
        m2 = core.get("wa_fruit_m2") or {}
        return near(m1.get("consume"), 60) and near(m2.get("consume"), 10)

    results.append(
        run_case(
            "06_m2_prod_month_consume",
            mut_m2_prod,
            {"wa_month_split": pred_m2_consume},
        )
    )

    # 7. M2 +9 STR sales → M2 draft 45, M1 unchanged (unit price SKU-STR retail = 5)
    def mut_m2_sales(wb):
        w9 = ws(wb, "09_Sales Plan")
        set_in(w9["A9"], "SP-M2-STR")
        set_in(w9["B9"], "2026-02")
        set_in(w9["C9"], "POOL-M2")
        set_in(w9["D9"], "ACT-M2")
        set_in(w9["E9"], "CH-RETAIL")
        set_in(w9["F9"], "CUST-WALKIN")
        set_in(w9["G9"], "SKU-STR")
        set_in(w9["H9"], 9)
        set_in(w9["I9"], 9)
        set_in(w9["L9"], "Base")
        set_in(w9["M9"], "Active")
        # need production to pass feasibility
        mut_m2_prod(wb)
        return ["M2 sales 9 STR + prod"]

    def pred_m2_sales(core):
        m1 = core.get("m1") or {}
        m2 = core.get("m2") or {}
        # SKU-STR retail $5 → 9*5=45; M1 draft stays 374
        return near(m1.get("draft"), 374) and near(m2.get("draft"), 45)

    results.append(
        run_case(
            "07_m2_sales_draft_45",
            mut_m2_sales,
            {"m2_sales": pred_m2_sales},
        )
    )

    # 8. Missing M2 purchases → shortage
    def mut_m2_shortage(wb):
        w10 = ws(wb, "10_Production Plan")
        set_in(w10["A7"], "PP-M2-STR")
        set_in(w10["B7"], "2026-02")
        set_in(w10["C7"], "POOL-M2")
        set_in(w10["D7"], "ACT-M2")
        set_in(w10["E7"], "PRD-STR")
        set_in(w10["F7"], 10)
        set_in(w10["G7"], 0.90)
        set_in(w10["H7"], "Active")
        set_in(w10["I7"], "SES-M2")
        # no purchases
        return ["M2 prod without purchases"]

    results.append(
        run_case(
            "08_missing_m2_purchases_shortage",
            mut_m2_shortage,
            {"inv_shortage": "SHORTAGE", "ready": "NOT READY"},
        )
    )
    r = results[-1]
    r["checks"]["validated_blank"] = is_blank(r["core"].get("validated_revenue"))
    r["result"] = "PASS" if all(r["checks"].values()) else "FAIL"

    # 9. Blank product on paid shift keeps payroll in company COGS (identity)
    def mut_blank_product(wb):
        w11 = ws(wb, "11_Shift Plan")
        set_in(w11["H4"], "")
        set_in(w11["I4"], "SES-001")  # session-only → allocates to SES-001 participants
        return ["SH-001 blank product SES-001"]

    def pred_blank(core):
        return (
            near(core.get("payroll"), 110)
            and core.get("payroll_id") == "PASS"
            and near(core.get("incurred"), 281)
            and near(core.get("total_cogs"), 288)
        )

    results.append(
        run_case(
            "09_blank_product_payroll_identity",
            mut_blank_product,
            {"blank_product": pred_blank},
        )
    )

    # 10. Unequal purchase mutation → receipt 42, issue 0.70, consume 42, COGS 294
    def mut_unequal(wb):
        w12 = ws(wb, "12_Purchase Plan")
        # Split PU-004 MAT-FRUIT 60 into 20@$0.30 + 40@$0.90
        set_in(w12["D7"], 20)  # PU-004
        set_in(w12["G7"], 0.30)
        set_in(w12["A15"], "PU-004B")
        set_in(w12["B15"], "2026-01")
        set_in(w12["C15"], "MAT-FRUIT")
        set_in(w12["D15"], 40)
        set_in(w12["E15"], "Active")
        set_in(w12["F15"], "SUP-DEMO")
        set_in(w12["G15"], 0.90)
        return ["MAT-FRUIT 20@0.30 + 40@0.90"]

    def pred_unequal(core):
        wa = core.get("wa_fruit_m1") or {}
        txns = core.get("fruit_txns") or []
        rv = sum(float(t["receipt_value"]) for t in txns if isinstance(t.get("receipt_value"), (int, float)))
        return (
            near(rv, 42)
            and near(wa.get("receipt_value"), 42)
            and near(wa.get("issue_rate"), 0.70)
            and near(wa.get("consume_value"), 42)
            and near(core.get("total_cogs"), 294)
        )

    results.append(
        run_case(
            "10_unequal_purchase_valuation",
            mut_unequal,
            {"unequal_purch": pred_unequal},
        )
    )

    # 11. Two distinct sessions — allocation does NOT follow month-wide mix
    def mut_two_sessions(wb):
        w11 = ws(wb, "11_Shift Plan")
        # Make SH-001 and SH-002 session-only with distinct sessions
        set_in(w11["H4"], "")  # blank product
        set_in(w11["I4"], "SES-001")
        set_in(w11["H5"], "")
        set_in(w11["I5"], "SES-002")
        # SH-003 stays product-tagged TEA / SES-003
        return ["session-only SES-001 and SES-002"]

    def pred_sessions(core):
        ok = core.get("ok_dl") or {}
        o1 = ok.get("OK-001") or {}
        o2 = ok.get("OK-002") or {}
        o3 = ok.get("OK-003") or {}
        # SES-001 only has STR (gross 60) → SH-001 $60 all to STR
        # SES-002 only has MAT (gross 40) → SH-002 $40 all to MAT
        # TEA keeps product-tagged $10
        # Month-wide mix would have been STR 60/110, MAT 40/110 of shared — NOT that
        return (
            near(o1.get("allocated_dl"), 60)
            and near(o2.get("allocated_dl"), 40)
            and near(o3.get("allocated_dl"), 10)
            and near(o1.get("session_dl"), 60)
            and near(o2.get("session_dl"), 40)
            and core.get("payroll_id") == "PASS"
            and near(core.get("payroll"), 110)
        )

    results.append(
        run_case(
            "11_two_sessions_allocation",
            mut_two_sessions,
            {"session_alloc": pred_sessions},
        )
    )

    # 12. Missing OpKey → FAIL readiness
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
        return ["SP-NOKEY without OpKey"]

    results.append(
        run_case(
            "12_missing_opkey_fail",
            mut_demand_no_key,
            {"demand_cov": "FAIL", "ready": "NOT READY", "overall_readiness": "INVALID"},
        )
    )
    r = results[-1]
    r["checks"]["validated_blank"] = is_blank(r["core"].get("validated_revenue"))
    r["result"] = "PASS" if all(r["checks"].values()) else "FAIL"

    # 13. Composition overflow (>4 slots) still FAIL readiness
    def mut_overflow(wb):
        w4 = ws(wb, "04_Products")
        # SKU-STR already has slot 1 at row 113; add slots 2–5 → count 5 > COMP_SLOTS
        row = 120
        for seq, prd in enumerate(["PRD-MAT", "PRD-TEA", "PRD-STR", "PRD-MAT"], start=2):
            set_in(w4.cell(row, 1), f"SC-OF-{seq}")
            set_in(w4.cell(row, 2), "SKU-STR")
            set_in(w4.cell(row, 3), prd)
            set_in(w4.cell(row, 4), 1)
            set_in(w4.cell(row, 5), "Active")
            set_in(w4.cell(row, 6), f"SKU-STR|{seq}")
            row += 1
        return ["SKU-STR composition slots 2-5 (overflow >4)"]

    results.append(
        run_case(
            "13_composition_overflow",
            mut_overflow,
            {"ready": "NOT READY", "overall_readiness": "INVALID"},
        )
    )

    # 14. Zero-output COGS 170
    def mut_zero(wb):
        w10 = ws(wb, "10_Production Plan")
        for rrow in range(4, 7):
            set_in(w10.cell(rrow, 6), 0)
        w9 = ws(wb, "09_Sales Plan")
        for rrow in range(4, 9):
            set_in(w9.cell(rrow, 8), 0)
            set_in(w9.cell(rrow, 9), 0)
        return ["zero M1 prod+sales"]

    results.append(
        run_case(
            "14_zero_output_170",
            mut_zero,
            {"payroll": 110, "total_cogs": 170, "incurred": 170},
        )
    )

    # 15. Separate nonzero M1+M2 operating fixture with documented expecteds
    # Independent expecteds (comments):
    #   M1 unchanged baseline path when we KEEP M1 plans and ADD M2 operations.
    #   M2: produce 20 STR @90% → 18 sellable; sell 10 SKU-STR @ $5 = draft 50;
    #       buy materials at elevated fruit price override 0.80;
    #       shift 2 paid hrs → payroll 40; FOH 60 continues.
    #   Assert M1 draft 374 / M2 draft 50; M1 fruit consume 60; M2 fruit consume 20;
    #   M2 receipt fruit value = 20*0.80=16; payroll total 150; identity PASS.
    def mut_m1_m2_ops(wb):
        mut_m2_prod(wb)  # starts with gross 10 — overwrite to 20
        w10 = ws(wb, "10_Production Plan")
        set_in(w10["F7"], 20)
        w12 = ws(wb, "12_Purchase Plan")
        # bump M2 fruit purchase qty/price (PU-M2-MAT-FRUIT at row 18 from mut_m2_prod loop)
        # mut_m2_prod writes rows 15..19: GF,ST,FILL,FRUIT,WRAP
        set_in(w12.cell(18, 4), 20)  # MAT-FRUIT qty
        set_in(w12.cell(18, 7), 0.80)  # override ≠ M1 0.60
        # extra materials for gross 20
        set_in(w12.cell(15, 4), 2)  # GF
        set_in(w12.cell(16, 4), 2)  # ST
        set_in(w12.cell(17, 4), 20)  # FILL
        set_in(w12.cell(19, 4), 18)  # WRAP
        w9 = ws(wb, "09_Sales Plan")
        set_in(w9["A9"], "SP-M2-001")
        set_in(w9["B9"], "2026-02")
        set_in(w9["C9"], "POOL-M2")
        set_in(w9["D9"], "ACT-M2")
        set_in(w9["E9"], "CH-RETAIL")
        set_in(w9["F9"], "CUST-WALKIN")
        set_in(w9["G9"], "SKU-STR")
        set_in(w9["H9"], 10)
        set_in(w9["I9"], 10)
        set_in(w9["L9"], "Base")
        set_in(w9["M9"], "Active")
        w11 = ws(wb, "11_Shift Plan")
        set_in(w11["A7"], "SH-M2-001")
        set_in(w11["B7"], "2026-02")
        set_in(w11["C7"], "POOL-M2")
        set_in(w11["D7"], "LAB-PROD")
        set_in(w11["E7"], 1)
        set_in(w11["F7"], 2.0)
        set_in(w11["G7"], 1)
        set_in(w11["H7"], "PRD-STR")
        set_in(w11["I7"], "SES-M2")
        set_in(w11["L7"], "Direct Production")
        set_in(w11["M7"], "Active")
        return ["nonzero M1+M2 ops fixture"]

    def pred_m1_m2(core):
        m1 = core.get("m1") or {}
        m2 = core.get("m2") or {}
        wa1 = core.get("wa_fruit_m1") or {}
        wa2 = core.get("wa_fruit_m2") or {}
        return (
            near(m1.get("draft"), 374)
            and near(m2.get("draft"), 50)
            and near(wa1.get("consume"), 60)
            and near(wa2.get("consume"), 20)
            and near(wa2.get("receipt_value"), 16)  # 20 * 0.80
            and near(core.get("payroll"), 150)  # 110 + 40
            and core.get("payroll_id") == "PASS"
            and isinstance(m2.get("total_cogs"), (int, float))
            and float(m2["total_cogs"]) > 60
            and near(m1.get("total_cogs"), 288)
        )

    results.append(
        run_case(
            "15_nonzero_m1_m2_operating_fixture",
            mut_m1_m2_ops,
            {"m1_m2_ops": pred_m1_m2},
        )
    )

    # 16. Native Excel — NOT EVALUATED
    results.append(
        {
            "tag": "16_native_excel",
            "mutated_cells": [],
            "expected": {"native_excel": "manual Excel desktop verification"},
            "actual": {},
            "core": {},
            "checks": {"native_excel": False},
            "result": "NOT EVALUATED",
            "engine": "Microsoft Excel (desktop) — not available in this environment",
            "recon": "NOT EVALUATED",
        }
    )

    # 17. Invalid sales channel → not READY
    def mut_bad_channel(wb):
        w9 = ws(wb, "09_Sales Plan")
        set_in(w9["E4"], "CH-DOES-NOT-EXIST")
        return ["bad channel"]

    results.append(
        run_case(
            "17_invalid_sales_channel",
            mut_bad_channel,
            {"ready": "NOT READY"},
        )
    )
    r = results[-1]
    r["checks"]["validated_blank"] = is_blank(r["core"].get("validated_revenue"))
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
        "all_blocking_pass": fail_n == 0,
        "results": results,
    }
    OUT_JSON.write_text(json.dumps(summary, indent=2, default=str))
    store = Path(
        "/cursor/stores/bc-3c8878e9-fc31-40e3-a0a6-f0e1b3d92244/docs/stage2-final-v14-smoke.json"
    )
    store.parent.mkdir(parents=True, exist_ok=True)
    store.write_text(json.dumps(summary, indent=2, default=str))
    print(
        json.dumps(
            {
                "pass": pass_n,
                "fail": fail_n,
                "not_evaluated": ne_n,
                "all_blocking_pass": summary["all_blocking_pass"],
            },
            indent=2,
        )
    )
    for x in results:
        bad = {k: v for k, v in x["checks"].items() if not v}
        print(x["tag"], x["result"], bad or "all checks ok")
        if x["result"] == "FAIL":
            print(
                "  snippet:",
                {
                    k: x["core"].get(k)
                    for k in (
                        "draft_revenue",
                        "validated_revenue",
                        "ready",
                        "overall_readiness",
                        "incurred",
                        "total_cogs",
                        "gp",
                        "payroll",
                        "feasibility_any",
                        "inv_shortage",
                        "src_recon",
                        "m1",
                        "m2",
                        "wa_fruit_m1",
                        "wa_fruit_m2",
                        "ok_dl",
                        "fruit_txns",
                        "demand_cov",
                        "str_upc",
                        "payroll_id",
                    )
                },
            )


if __name__ == "__main__":
    main()
