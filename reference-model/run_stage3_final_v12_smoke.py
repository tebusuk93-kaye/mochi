#!/usr/bin/env python3
"""Stage 3 Final v1.2 smoke (§7) on actual XLSX via formulas 1.3.4.

Freeze v1.1 mutations + P0-1..P0-5 remediation battery. Native Excel NOT EVALUATED.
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
    "Atelier_Mochi_Reference_Model_V2_Stage3_Final_v1.2.xlsx"
)
OUT_JSON = Path("/tmp/stage3_final_v12_smoke.json")
WORKDIR = Path("/tmp/stage3-final-v12-smoke")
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


def find_month_cogs(w23, month):
    for r in range(1, w23.max_row + 1):
        if w23.cell(r, 1).value == month:
            return {
                "draft": w23.cell(r, 2).value,
                "validated": w23.cell(r, 3).value,
                "total_cogs": w23.cell(r, 10).value,
                "unalloc_foh": w23.cell(r, 7).value,
            }
    return None


def pl_col(w, month_idx, row):
    return w.cell(row, 2 + month_idx).value


def read_core(wb):
    w18 = ws(wb, "18_Revenue Calc")
    w23 = ws(wb, "23_COGS Calc")
    w20 = ws(wb, "20_DL Calc")
    w36 = ws(wb, "36_Model Checks")
    w29 = ws(wb, "29_P&L")
    w30 = ws(wb, "30_Cash Flow")
    w31 = ws(wb, "31_Balance Sheet")
    w24 = ws(wb, "24_OPEX Calc")
    w25 = ws(wb, "25_CAPEX Calc")
    w26 = ws(wb, "26_Debt Calc")
    w27 = ws(wb, "27_WC Calc")
    w28 = ws(wb, "28_Tax Calc")
    draft, validated, ready = find_draft_validated(w18)
    cogs_lab = {}
    for r in range(1, 120):
        lab = w23.cell(r, 1).value
        if lab:
            cogs_lab[str(lab)] = w23.cell(r, 2).value

    def pick(*names):
        for n in names:
            if n in cogs_lab:
                return cogs_lab[n]
            for k, v in cogs_lab.items():
                if n.lower() in k.lower():
                    return v
        return None

    ox_m1 = None
    for r in range(1, w24.max_row + 1):
        if w24.cell(r, 1).value == "2026-01" and w24.cell(r, 6).value is not None:
            ox_m1 = r
    ox_m2 = ox_m1 + 1 if ox_m1 else None
    ox_m3 = ox_m1 + 2 if ox_m1 else None

    cap_m2 = cap_m3 = None
    for r in range(1, w25.max_row + 1):
        if w25.cell(r, 1).value == "Month" and w25.cell(r, 2).value == "Mfg Depreciation":
            cap_m2 = r + 2
            cap_m3 = r + 3
            break

    debt_sum = None
    for r in range(1, w26.max_row + 1):
        if w26.cell(r, 1).value == "Month" and w26.cell(r, 2).value == "Interest Expense":
            debt_sum = r
            break

    wc_sum = None
    for r in range(1, w27.max_row + 1):
        if isinstance(w27.cell(r, 1).value, str) and "Table H" in w27.cell(r, 1).value:
            wc_sum = r + 2
            break

    # Tax data rows start at first month label in col A after header
    tax_m1 = None
    for r in range(1, w28.max_row + 1):
        if w28.cell(r, 1).value == "2026-01":
            tax_m1 = r
            break

    return {
        "draft_revenue": draft,
        "validated_revenue": validated,
        "ready": ready,
        "overall_readiness": find_label(w36, "Overall Readiness"),
        "schedule_integrity": find_label(w36, "Schedule Integrity"),
        "fs_readiness": find_label(w36, "Overall Financial Readiness"),
        "fs_m1": find_label(w36, "Monthly FS Readiness 2026-01"),
        "fs_m2": find_label(w36, "Monthly FS Readiness 2026-02"),
        "fs_m3": find_label(w36, "Monthly FS Readiness 2026-03"),
        "total_cogs": pick("Total COGS"),
        "gp": pick("Gross Profit (validated)", "Gross Profit"),
        "payroll": find_label(w20, "Total Active Planned Payroll"),
        "m1": find_month_cogs(w23, "2026-01"),
        "m2": find_month_cogs(w23, "2026-02"),
        "m3": find_month_cogs(w23, "2026-03"),
        "pl_m1_rev": pl_col(w29, 0, 4),
        "pl_m1_cogs": pl_col(w29, 0, 5),
        "pl_m1_gp": pl_col(w29, 0, 6),
        "pl_m1_opex": pl_col(w29, 0, 9),
        "pl_m1_opex_ex": pl_col(w29, 0, 7),
        "pl_m1_ni": pl_col(w29, 0, 16),
        "pl_m1_ebt": pl_col(w29, 0, 14),
        "pl_m1_tax": pl_col(w29, 0, 15),
        "pl_m2_cogs": pl_col(w29, 1, 5),
        "pl_m2_opex_ex": pl_col(w29, 1, 7),
        "pl_m2_dep": pl_col(w29, 1, 8),
        "pl_m2_ni": pl_col(w29, 1, 16),
        "pl_m2_int": pl_col(w29, 1, 12),
        "pl_m2_fee": pl_col(w29, 1, 13),
        "pl_m3_dep": pl_col(w29, 2, 8),
        "cf_m1_close": pl_col(w30, 0, 20),
        "cf_m2_close": pl_col(w30, 1, 20),
        "cf_m3_close": pl_col(w30, 2, 20),
        "cf_m1_dinv": pl_col(w30, 0, 10),
        "cf_m2_cfi": pl_col(w30, 1, 14),
        "cf_m2_cff": pl_col(w30, 1, 18),
        "cf_m2_dep_add": pl_col(w30, 1, 6),
        "bs_m1_ar": pl_col(w31, 0, 5),
        "bs_m1_cash": pl_col(w31, 0, 4),
        "bs_m1_diff": pl_col(w31, 0, 17),
        "bs_m1_nfa": pl_col(w31, 0, 7),
        "bs_m2_ar": pl_col(w31, 1, 5),
        "bs_m2_cash": pl_col(w31, 1, 4),
        "bs_m2_diff": pl_col(w31, 1, 17),
        "bs_m2_nfa": pl_col(w31, 1, 7),
        "bs_m2_debt": pl_col(w31, 1, 10),
        "bs_m3_ar": pl_col(w31, 2, 5),
        "bs_m3_cash": pl_col(w31, 2, 4),
        "bs_m3_diff": pl_col(w31, 2, 17),
        "bs_m3_nfa": pl_col(w31, 2, 7),
        "opening_bs": find_label(w31, "Opening BS Status"),
        "cap_m2_dep": w25.cell(cap_m2, 4).value if cap_m2 else None,
        "cap_m3_dep": w25.cell(cap_m3, 4).value if cap_m3 else None,
        "debt_m3_valid": w26.cell(debt_sum + 3, 8).value if debt_sum else None,
        "wc_m1_ar": w27.cell(wc_sum, 4).value if wc_sum else None,
        "wc_m2_ar": w27.cell(wc_sum + 1, 4).value if wc_sum else None,
        "wc_m2_coll": w27.cell(wc_sum + 1, 3).value if wc_sum else None,
        "wc_m3_ar": w27.cell(wc_sum + 2, 4).value if wc_sum else None,
        "wc_m3_coll": w27.cell(wc_sum + 2, 3).value if wc_sum else None,
        "wc_m3_ap": w27.cell(wc_sum + 2, 7).value if wc_sum else None,
        "wc_m1_ap": w27.cell(wc_sum, 7).value if wc_sum else None,
        "tax_m1_out": w28.cell(tax_m1, 3).value if tax_m1 else None,
        "tax_m1_gross": w28.cell(tax_m1, 4).value if tax_m1 else None,
        "tax_m1_inc": w28.cell(tax_m1, 10).value if tax_m1 else None,
        "tax_m1_valid": w28.cell(tax_m1, 14).value if tax_m1 else None,
        "m2_cogs_total": (find_month_cogs(w23, "2026-02") or {}).get("total_cogs"),
        "ox_m1_total": w24.cell(ox_m1, 8).value if ox_m1 else None,
        "ox_m1_valid": w24.cell(ox_m1, 9).value if ox_m1 else None,
    }


def main():
    WORKDIR.mkdir(parents=True, exist_ok=True)
    results = []

    def run_case(tag, mutator, expected, pred=None):
        case_dir = WORKDIR / tag
        if case_dir.exists():
            shutil.rmtree(case_dir)
        case_dir.mkdir(parents=True)
        path = case_dir / SRC.name
        shutil.copy(SRC, path)
        wb = load_workbook(path)
        mutated = mutator(wb) if mutator else []
        wb.save(path)
        out = recalc(path)
        core = read_core(load_workbook(out, data_only=True))
        checks = {}
        actual = {}
        for k, exp in expected.items():
            if callable(exp):
                ok = exp(core)
                checks[k] = ok
                actual[k] = core.get(k)
            else:
                actual_v = core.get(k)
                actual[k] = actual_v
                checks[k] = near(actual_v, exp) if not isinstance(exp, str) else (actual_v == exp)
        if pred is not None:
            checks["pred"] = bool(pred(core))
        ok = all(checks.values())
        results.append(
            {
                "tag": tag,
                "mutated_cells": mutated,
                "expected": {k: (v if not callable(v) else "predicate") for k, v in expected.items()},
                "actual": actual,
                "core": {
                    k: core.get(k)
                    for k in list(expected)
                    + [
                        "overall_readiness",
                        "schedule_integrity",
                        "fs_readiness",
                        "fs_m1",
                        "fs_m2",
                        "fs_m3",
                        "ready",
                        "bs_m2_diff",
                    ]
                },
                "checks": checks,
                "result": "PASS" if ok else "FAIL",
                "engine": ENGINE,
            }
        )

    # --- §7.1 Baseline exact AR/cash ---
    run_case(
        "01_baseline_ar_cash",
        lambda wb: [],
        {
            "validated_revenue": 374,
            "pl_m1_cogs": 288,
            "pl_m1_gp": 86,
            "pl_m1_ni": 56,
            "bs_m1_ar": 180,
            "bs_m1_cash": 876,
            "bs_m2_ar": 0,
            "bs_m2_cash": 1024.80,
            "bs_m3_ar": 0,
            "bs_m3_cash": 923.60,
            "bs_m1_diff": 0,
            "bs_m2_diff": 0,
            "bs_m3_diff": 0,
            "overall_readiness": "OK",
            "ready": "READY",
            "fs_readiness": "READY",
        },
    )

    # --- Freeze regressions (v1.1) ---
    def mut_opex_h4(wb):
        set_in(ws(wb, "13_OPEX Plan")["H4"], 50)
        return ["H4=50"]

    run_case("freeze_opex_h4_50", mut_opex_h4, {"pl_m1_opex": 50})

    def mut_reclass(wb):
        set_in(ws(wb, "11_Shift Plan")["L4"], "Selling")
        return ["Selling"]

    run_case(
        "freeze_selling_reclass",
        mut_reclass,
        {
            "total_cogs": 228,
            "pl_m1_opex": 90,
            "pl_m1_ni": 56,
        },
    )

    def mut_life1(wb):
        set_in(ws(wb, "14_CAPEX Plan")["H4"], 1)
        return ["life1"]

    run_case("freeze_capex_life1", mut_life1, {"cap_m2_dep": 60, "cap_m3_dep": 0, "pl_m2_dep": 60})

    def mut_inactive_asset(wb):
        set_in(ws(wb, "14_CAPEX Plan")["N4"], "Inactive")
        return ["inactive asset"]

    run_case("freeze_inactive_asset", mut_inactive_asset, {"pl_m2_dep": 0, "bs_m2_nfa": 0})

    def mut_acq(wb):
        set_in(ws(wb, "14_CAPEX Plan")["D4"], "2026-01-15")
        set_in(ws(wb, "14_CAPEX Plan")["E4"], "2026-02")
        return ["acq M1 inservice M2"]

    run_case(
        "freeze_acquis_inservice",
        mut_acq,
        {"pl_m2_dep": 10, "cf_m1_close": 816},
    )

    def mut_mfg(wb):
        set_in(ws(wb, "14_CAPEX Plan")["J4"], 1)
        set_in(ws(wb, "14_CAPEX Plan")["K4"], 0)
        return ["100% mfg"]

    run_case(
        "freeze_mfg_dep_100",
        mut_mfg,
        {"m2_cogs_total": 70, "pl_m2_ni": -101.20, "cf_m2_close": 1024.80},
    )

    def mut_inactive_loan(wb):
        set_in(ws(wb, "15F_Financing Plan")["M4"], "Inactive")
        return ["inactive loan"]

    run_case("freeze_inactive_loan", mut_inactive_loan, {"bs_m2_debt": 0, "cf_m2_cff": 0})

    def mut_fee(wb):
        set_in(ws(wb, "15F_Financing Plan")["J4"], 12)
        return ["fee12"]

    run_case("freeze_fee_12", mut_fee, {"pl_m2_fee": 12, "pl_m2_ni": -113.20})

    def mut_excess(wb):
        w15 = ws(wb, "15F_Financing Plan")
        for r in range(1, w15.max_row + 1):
            if w15.cell(r, 1).value == "LN-001" and w15.cell(r, 2).value == "2026-03":
                set_in(w15.cell(r, 3), 150)
                return [f"excess@{r}"]
        return []

    run_case(
        "freeze_excess_principal",
        mut_excess,
        {
            "debt_m3_valid": "INVALID",
            "schedule_integrity": "INVALID",
            "fs_m3": "NOT READY",
            "fs_readiness": "NOT READY",
        },
    )

    def mut_open_ar(wb):
        w16 = ws(wb, "16_Opening Balances")
        for r in range(1, w16.max_row + 1):
            if w16.cell(r, 1).value == "OA-AR":
                set_in(w16.cell(r, 3), 100)
            if w16.cell(r, 1).value == "OA-EQUITY":
                set_in(w16.cell(r, 3), 1100)
        return ["AR+100"]

    run_case("freeze_opening_ar_equity", mut_open_ar, {"bs_m1_ar": 280, "bs_m1_diff": 0})

    def mut_sparse(wb):
        w9 = ws(wb, "09_Sales Plan")
        r = 24
        set_in(w9.cell(r, 1), "SP-OVERFLOW")
        set_in(w9.cell(r, 2), "2026-01")
        set_in(w9.cell(r, 3), "POOL-M1")
        set_in(w9.cell(r, 4), "ACT-M1")
        set_in(w9.cell(r, 5), "CH-RETAIL")
        set_in(w9.cell(r, 6), "CUST-WALKIN")
        set_in(w9.cell(r, 7), "SKU-STR")
        set_in(w9.cell(r, 8), 1)
        set_in(w9.cell(r, 9), 1)
        set_in(w9.cell(r, 12), "Base")
        set_in(w9.cell(r, 13), "Active")
        return ["sparse24"]

    run_case(
        "freeze_sparse_overflow",
        mut_sparse,
        {"overall_readiness": "INVALID", "ready": "NOT READY", "fs_m1": "NOT READY"},
    )

    # --- §7.2–4 AR/AP lags ---
    def mut_lag0(wb):
        set_in(ws(wb, "07_Trading Terms")["B13"], 0)
        return ["wholesale lag 0"]

    run_case(
        "02_ar_lag_0",
        mut_lag0,
        {"bs_m1_ar": 0, "bs_m2_ar": 0, "bs_m1_cash": 1056, "bs_m1_diff": 0},
    )

    def mut_lag1(wb):
        return []  # baseline lag 1

    run_case("03_ar_lag_1_baseline", mut_lag1, {"bs_m1_ar": 180, "bs_m2_ar": 0, "bs_m2_cash": 1024.80})

    def mut_lag2(wb):
        set_in(ws(wb, "07_Trading Terms")["B13"], 2)
        return ["lag2"]

    run_case(
        "04_ar_lag_2",
        mut_lag2,
        {
            "bs_m1_ar": 180,
            "bs_m2_ar": 180,
            "wc_m2_coll": 0,
            "cf_m2_close": 844.80,
            "bs_m3_ar": 0,
            "wc_m3_coll": 180,
        },
    )

    def mut_lag3(wb):
        set_in(ws(wb, "07_Trading Terms")["B13"], 3)
        return ["lag3 beyond"]

    run_case("04b_ar_beyond_horizon", mut_lag3, {"bs_m3_ar": 180, "bs_m3_diff": 0})

    def mut_ap_lag(wb):
        set_in(ws(wb, "07_Trading Terms")["B17"], 1)
        return ["ap lag1"]

    run_case(
        "04c_ap_lag_1",
        mut_ap_lag,
        {"bs_m3_diff": 0},
        pred=lambda c: c.get("wc_m1_ap") is not None and float(c.get("wc_m1_ap") or 0) > 0,
    )

    # --- §7.5 Opening inventory ---
    def mut_open_inv(wb):
        w16 = ws(wb, "16_Opening Balances")
        w02 = ws(wb, "02_Materials")
        # Col A on 16 is a formula link — locate MAT-FRUIT via materials master row index
        fruit_src = None
        for r in range(4, 40):
            if w02.cell(r, 1).value == "MAT-FRUIT":
                fruit_src = r
                break
        if fruit_src is not None:
            # Opening materials rows align 1:1 with materials master starting at row 4
            orow = 4 + (fruit_src - 4)
            set_in(w16.cell(orow, 2), 60)
            set_in(w16.cell(orow, 3), 60)
        for r in range(1, w16.max_row + 1):
            if w16.cell(r, 1).value == "OA-EQUITY":
                set_in(w16.cell(r, 3), 1060)
            if w16.cell(r, 1).value == "OA-CASH":
                set_in(w16.cell(r, 3), 1000)
        return [f"fruit 60@$60 capital 1060 src={fruit_src}"]

    run_case(
        "05_opening_inventory",
        mut_open_inv,
        {"pl_m1_cogs": 300, "bs_m1_cash": 876, "bs_m1_diff": 0, "pl_m1_ni": 44},
    )

    # --- §7.6–7 Multi loan/asset openings ---
    def mut_multi_loan(wb):
        w15 = ws(wb, "15F_Financing Plan")
        # LN-002 with opening principal 50; keep OA-DEBT control at 50
        set_in(w15["A5"], "LN-002")
        set_in(w15["B5"], "DEMO2")
        set_in(w15["C5"], 0)
        set_in(w15["D5"], "2026-01")
        set_in(w15["E5"], 0)
        set_in(w15["F5"], 12)
        set_in(w15["G5"], "Interest-only then principal")
        set_in(w15["M5"], "Active")
        set_in(w15["N5"], 50)  # loan-specific opening
        w16 = ws(wb, "16_Opening Balances")
        for r in range(1, w16.max_row + 1):
            if w16.cell(r, 1).value == "OA-DEBT":
                set_in(w16.cell(r, 3), 50)
            if w16.cell(r, 1).value == "OA-CASH":
                set_in(w16.cell(r, 3), 1050)
            if w16.cell(r, 1).value == "OA-EQUITY":
                set_in(w16.cell(r, 3), 1000)
        return ["LN-002 open 50"]

    run_case(
        "06_multi_loan_opening",
        mut_multi_loan,
        {"bs_m1_diff": 0, "opening_bs": "PASS"},
        pred=lambda c: near(c.get("bs_m1_cash"), 1050 + 56 - 180) or near(c.get("bs_m1_diff"), 0),
    )

    def mut_multi_asset(wb):
        w14 = ws(wb, "14_CAPEX Plan")
        set_in(w14["A5"], "AST-002")
        set_in(w14["B5"], "Pre-owned")
        set_in(w14["C5"], "Equipment")
        set_in(w14["D5"], "2025-06-01")
        set_in(w14["E5"], "2025-06")
        set_in(w14["F5"], 100)
        set_in(w14["G5"], 0)
        set_in(w14["H5"], 10)
        set_in(w14["I5"], "Straight-line monthly")
        set_in(w14["J5"], 0)
        set_in(w14["K5"], 1)
        set_in(w14["L5"], "POOL-DAIFUKU")
        set_in(w14["M5"], "Base")
        set_in(w14["N5"], "Active")
        set_in(w14["O5"], 100)  # asset-specific opening gross
        set_in(w14["P5"], 40)  # opening AD
        w16 = ws(wb, "16_Opening Balances")
        for r in range(1, w16.max_row + 1):
            if w16.cell(r, 1).value == "OA-FA":
                set_in(w16.cell(r, 3), 100)
            if w16.cell(r, 1).value == "OA-AD":
                set_in(w16.cell(r, 3), 40)
            if w16.cell(r, 1).value == "OA-EQUITY":
                set_in(w16.cell(r, 3), 1060)
        return ["AST-002 opening"]

    run_case(
        "07_multi_asset_opening",
        mut_multi_asset,
        {"bs_m1_diff": 0, "opening_bs": "PASS"},
        pred=lambda c: float(c.get("bs_m1_nfa") or 0) >= 50,
    )

    # --- §7.8–11 validations ---
    def mut_zero_opex(wb):
        set_in(ws(wb, "13_OPEX Plan")["H4"], 0)
        return ["H4=0"]

    run_case("08_zero_opex_override", mut_zero_opex, {"pl_m1_opex_ex": 0, "pl_m1_opex": 0})

    def mut_unknown_opex(wb):
        w13 = ws(wb, "13_OPEX Plan")
        set_in(w13["C4"], "COST-UNKNOWN")
        set_in(w13["H4"], 50)
        return ["unknown+50"]

    run_case(
        "09_unknown_opex_id",
        mut_unknown_opex,
        {"ox_m1_valid": "INVALID", "schedule_integrity": "INVALID"},
        pred=lambda c: not near(c.get("pl_m1_opex"), 80),
    )

    def mut_residual_pre(wb):
        w14 = ws(wb, "14_CAPEX Plan")
        set_in(w14["G4"], 10)  # residual 10
        set_in(w14["D4"], "2026-03-01")  # purchase M3 — M1/M2 before acquis
        set_in(w14["E4"], "2026-03")
        return ["residual before acquis"]

    run_case(
        "10_residual_before_acquis",
        mut_residual_pre,
        {"bs_m1_nfa": 0, "bs_m2_nfa": 0},
    )

    def mut_neg_prin(wb):
        w15 = ws(wb, "15F_Financing Plan")
        for r in range(1, w15.max_row + 1):
            if w15.cell(r, 1).value == "LN-001" and w15.cell(r, 2).value == "2026-03":
                set_in(w15.cell(r, 3), -10)
                return [f"neg prin @{r}"]
        return []

    run_case(
        "11_neg_principal",
        mut_neg_prin,
        {
            "debt_m3_valid": "INVALID",
            "schedule_integrity": "INVALID",
            "fs_m3": "NOT READY",
        },
        # Schedule replaced 10 with −10; rejected → apply 0 (not −10). Cash 933.60, debt stays 120.
        pred=lambda c: near(c.get("bs_m3_cash"), 933.60) and near(c.get("bs_m2_debt"), 120),
    )

    # --- §7.12–14 Tax ---
    def mut_sales_tax(wb):
        set_in(ws(wb, "01_Assumptions")["D20"], 0.13)
        return ["sales tax 13%"]

    run_case(
        "12_sales_tax_13pct",
        mut_sales_tax,
        {},
        pred=lambda c: near(c.get("tax_m1_out"), 374 * 0.13)
        and near(c.get("tax_m1_gross"), 374 * 1.13)
        and near(c.get("bs_m1_diff"), 0)
        and near(c.get("bs_m1_ar"), 180 * 1.13),
    )

    def mut_purch_tax(wb):
        set_in(ws(wb, "01_Assumptions")["D23"], 0.05)
        set_in(ws(wb, "01_Assumptions")["D24"], 1)
        set_in(ws(wb, "01_Assumptions")["D22"], 0)
        return ["purch tax 5% recoverable"]

    run_case(
        "13_purch_tax_recoverable",
        mut_purch_tax,
        {"bs_m1_diff": 0, "tax_m1_valid": "OK"},
    )

    def mut_income_tax(wb):
        set_in(ws(wb, "01_Assumptions")["D21"], 0.20)
        return ["income tax 20%"]

    run_case(
        "14_income_tax_ebt",
        mut_income_tax,
        {"pl_m1_ebt": 56, "pl_m1_tax": 11.20, "pl_m1_ni": 44.80, "bs_m1_diff": 0},
    )

    # Zero-tax fixture unchanged already covered by baseline

    # --- §7.15–16 Readiness + recon ---
    run_case(
        "15_readiness_under_invalid_repay",
        mut_excess,
        {
            "debt_m3_valid": "INVALID",
            "fs_m3": "NOT READY",
            "fs_readiness": "NOT READY",
            "schedule_integrity": "INVALID",
        },
    )

    run_case(
        "16_three_statement_recon",
        lambda wb: [],
        {
            "bs_m1_diff": 0,
            "bs_m2_diff": 0,
            "bs_m3_diff": 0,
            "cf_m1_close": 876,
            "cf_m2_close": 1024.80,
            "cf_m3_close": 923.60,
            "fs_readiness": "READY",
        },
    )

    results.append(
        {
            "tag": "17_native_excel",
            "mutated_cells": [],
            "expected": {"native_excel": "manual Excel desktop verification"},
            "actual": {},
            "core": {},
            "checks": {"native_excel": False},
            "result": "NOT EVALUATED",
            "engine": "Microsoft Excel (desktop) — not available in this environment",
        }
    )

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
        "baseline_cash_ar": {
            "m1_cash": 876,
            "m2_cash": 1024.80,
            "m3_cash": 923.60,
            "m1_ar": 180,
            "m2_ar": 0,
            "m3_ar": 0,
        },
        "results": results,
    }
    OUT_JSON.write_text(json.dumps(summary, indent=2, default=str))
    store = Path(
        "/cursor/stores/bc-3c8878e9-fc31-40e3-a0a6-f0e1b3d92244/docs/stage3-final-v12-smoke.json"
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
            print("  actual:", {k: x["actual"].get(k) for k in x["expected"]})
            print("  core extras:", {k: x["core"].get(k) for k in ("fs_m1", "fs_m3", "schedule_integrity", "pl_m1_opex", "bs_m1_ar", "bs_m1_cash")})


if __name__ == "__main__":
    main()
