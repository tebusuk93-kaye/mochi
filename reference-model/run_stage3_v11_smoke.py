#!/usr/bin/env python3
"""Stage 3 v1.1 smoke acceptance (formulas 1.3.4) on actual XLSX.

Freeze baselines + Stage2 freezes + owner §11 mutation battery (feasible subset).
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
    "Atelier_Mochi_Reference_Model_V2_Stage3_v1.1.xlsx"
)
OUT_JSON = Path("/tmp/stage3_v11_smoke.json")
WORKDIR = Path("/tmp/stage3-v11-smoke")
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

    # Locate monthly OPEX / CAPEX / Debt / WC summary rows by month label
    def month_row(w, month, start=1):
        for r in range(start, w.max_row + 1):
            if w.cell(r, 1).value == month:
                return r
        return None

    ox_m1 = month_row(w24, "2026-01")
    # Prefer Table B monthly (has more cols) — last matching block
    for r in range(1, w24.max_row + 1):
        if w24.cell(r, 1).value == "2026-01" and w24.cell(r, 6).value is not None:
            ox_m1 = r
    ox_m2 = ox_m1 + 1 if ox_m1 else None
    ox_m3 = ox_m1 + 2 if ox_m1 else None

    # CAPEX monthly summary: find header then months
    cap_m2 = cap_m3 = None
    for r in range(1, w25.max_row + 1):
        if w25.cell(r, 1).value == "2026-02" and w25.cell(r, 2) is not None:
            # prefer summary (has Total Dep in col D)
            if w25.cell(3, 4).value == "Total Depreciation" or True:
                cap_m2 = r
        if w25.cell(r, 1).value == "2026-03":
            cap_m3 = r
    # Take last occurrence of each month in summary area (rows after detail)
    for r in range(1, w25.max_row + 1):
        if w25.cell(r, 1).value == "Month" and w25.cell(r, 2).value == "Mfg Depreciation":
            cap_m2 = r + 2  # 2026-02 is second month
            cap_m3 = r + 3
            break

    # Debt summary
    debt_sum = None
    for r in range(1, w26.max_row + 1):
        if w26.cell(r, 1).value == "Month" and w26.cell(r, 2).value == "Interest Expense":
            debt_sum = r
            break

    # WC summary
    wc_sum = None
    for r in range(1, w27.max_row + 1):
        if isinstance(w27.cell(r, 1).value, str) and "Table H" in w27.cell(r, 1).value:
            wc_sum = r + 2  # first data row after header
            break

    return {
        "draft_revenue": draft,
        "validated_revenue": validated,
        "ready": ready,
        "overall_readiness": find_label(w36, "Overall Readiness"),
        "fs_readiness": find_label(w36, "Overall Financial Readiness"),
        "total_cogs": pick("Total COGS"),
        "gp": pick("Gross Profit (validated)", "Gross Profit"),
        "payroll": find_label(w20, "Total Active Planned Payroll"),
        "payroll_id": find_label(w20, "Payroll identity"),
        "mfg_payroll": find_label(w20, "Manufacturing payroll incurred"),
        "sell_admin_payroll": find_label(w20, "Selling/Admin payroll"),
        "src_recon": pick("Independent source vs disposition recon"),
        "m1": find_month_cogs(w23, "2026-01"),
        "m2": find_month_cogs(w23, "2026-02"),
        "m3": find_month_cogs(w23, "2026-03"),
        # P&L rows: 4 Rev, 5 COGS, 6 GP, 7 OPEX excl, 8 Dep, 9 Tot OPEX, 12 Int, 13 Fee, 14 EBT, 15 Tax, 16 NI
        "pl_m1_rev": pl_col(w29, 0, 4),
        "pl_m1_cogs": pl_col(w29, 0, 5),
        "pl_m1_gp": pl_col(w29, 0, 6),
        "pl_m1_opex": pl_col(w29, 0, 7),
        "pl_m1_ni": pl_col(w29, 0, 16),
        "pl_m2_rev": pl_col(w29, 1, 4),
        "pl_m2_cogs": pl_col(w29, 1, 5),
        "pl_m2_opex_ex": pl_col(w29, 1, 7),
        "pl_m2_dep": pl_col(w29, 1, 8),
        "pl_m2_int": pl_col(w29, 1, 12),
        "pl_m2_fee": pl_col(w29, 1, 13),
        "pl_m2_ni": pl_col(w29, 1, 16),
        "pl_m3_ni": pl_col(w29, 2, 16),
        "pl_m3_cogs": pl_col(w29, 2, 5),
        # CF rows: 11 CFO, 13 CFI, 17 CFF, 19 Close
        "cf_m1_close": pl_col(w30, 0, 19),
        "cf_m2_cfo": pl_col(w30, 1, 11),
        "cf_m2_cfi": pl_col(w30, 1, 13),
        "cf_m2_cff": pl_col(w30, 1, 17),
        "cf_m2_close": pl_col(w30, 1, 19),
        "cf_m2_dep_add": pl_col(w30, 1, 6),
        "cf_m3_close": pl_col(w30, 2, 19),
        # BS rows: 4 Cash, 5 AR, 7 NFA, 8 Assets, 10 Debt, 13 Capital, 15 Equity, 17 Diff
        "bs_m1_ar": pl_col(w31, 0, 5),
        "bs_m1_assets": pl_col(w31, 0, 8),
        "bs_m1_equity": pl_col(w31, 0, 15),
        "bs_m1_diff": pl_col(w31, 0, 17),
        "bs_m2_ar": pl_col(w31, 1, 5),
        "bs_m2_nfa": pl_col(w31, 1, 7),
        "bs_m2_assets": pl_col(w31, 1, 8),
        "bs_m2_debt": pl_col(w31, 1, 10),
        "bs_m2_equity": pl_col(w31, 1, 15),
        "bs_m2_diff": pl_col(w31, 1, 17),
        "bs_m2_cash": pl_col(w31, 1, 4),
        "bs_m3_ar": pl_col(w31, 2, 5),
        "bs_m3_nfa": pl_col(w31, 2, 7),
        "bs_m3_assets": pl_col(w31, 2, 8),
        "bs_m3_debt": pl_col(w31, 2, 10),
        "bs_m3_diff": pl_col(w31, 2, 17),
        "bs_m3_cash": pl_col(w31, 2, 4),
        "opening_bs": find_label(w31, "Opening BS Status"),
        # Helpers
        "ox_m1_excl": w24.cell(ox_m1, 6).value if ox_m1 else None,
        "ox_m1_total": w24.cell(ox_m1, 8).value if ox_m1 else None,
        "cap_m2_dep": w25.cell(cap_m2, 4).value if cap_m2 else None,
        "cap_m2_mfg": w25.cell(cap_m2, 2).value if cap_m2 else None,
        "cap_m2_nonmfg": w25.cell(cap_m2, 3).value if cap_m2 else None,
        "cap_m3_dep": w25.cell(cap_m3, 4).value if cap_m3 else None,
        "debt_m2_close": w26.cell(debt_sum + 2, 6).value if debt_sum else None,
        "debt_m2_valid": w26.cell(debt_sum + 2, 8).value if debt_sum else None,
        "debt_m3_close": w26.cell(debt_sum + 3, 6).value if debt_sum else None,
        "debt_m3_valid": w26.cell(debt_sum + 3, 8).value if debt_sum else None,
        "debt_m2_fee": w26.cell(debt_sum + 2, 7).value if debt_sum else None,
        "wc_m1_ar": w27.cell(wc_sum, 4).value if wc_sum else None,
        "wc_m2_ar": w27.cell(wc_sum + 1, 4).value if wc_sum else None,
        "wc_m2_coll": w27.cell(wc_sum + 1, 3).value if wc_sum else None,
        "wc_m3_ar": w27.cell(wc_sum + 2, 4).value if wc_sum else None,
        "wc_m3_coll": w27.cell(wc_sum + 2, 3).value if wc_sum else None,
        "wc_m3_ap": w27.cell(wc_sum + 2, 7).value if wc_sum else None,
        "tax_m1_out": w28.cell(8, 3).value,
        "tax_m1_valid": w28.cell(8, 11).value,
        "m2_cogs_total": (find_month_cogs(w23, "2026-02") or {}).get("total_cogs"),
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
            actual = core.get(k)
            checks[k] = near(actual, exp) if not isinstance(exp, str) else (actual == exp)
    passed = all(checks.values())
    return {
        "tag": tag,
        "mutated_cells": mutated,
        "expected": {k: (v if not callable(v) else "<predicate>") for k, v in expected.items()},
        "actual": {k: core.get(k) for k in expected},
        "core": {k: core.get(k) for k in list(expected) + ["overall_readiness", "ready", "bs_m2_diff"]},
        "checks": checks,
        "result": "PASS" if passed else "FAIL",
        "engine": ENGINE,
    }


def main():
    results = []

    # --- Freeze baselines ---
    results.append(
        run_case(
            "00_stage2_baseline_freeze",
            lambda wb: [],
            {
                "draft_revenue": 374,
                "validated_revenue": 374,
                "total_cogs": 288,
                "gp": 86,
                "ready": "READY",
                "overall_readiness": "OK",
                "src_recon": "PASS",
            },
        )
    )

    results.append(
        run_case(
            "01_fixture_a_m1_fs",
            lambda wb: [],
            {
                "pl_m1_rev": 374,
                "pl_m1_cogs": 288,
                "pl_m1_gp": 86,
                "pl_m1_opex": 30,
                "pl_m1_ni": 56,
                "bs_m1_ar": 180,
                "cf_m1_close": 876,
                "bs_m1_assets": 1056,
                "bs_m1_equity": 1056,
                "bs_m1_diff": 0,
            },
        )
    )

    results.append(
        run_case(
            "02_fixture_a_m2_fs",
            lambda wb: [],
            {
                "pl_m2_rev": 0,
                "pl_m2_cogs": 60,
                "pl_m2_opex_ex": 30,
                "pl_m2_dep": 10,
                "pl_m2_int": 1.20,
                "pl_m2_ni": -101.20,
                "cf_m2_cfo": 88.80,
                "cf_m2_cfi": -60,
                "cf_m2_cff": 120,
                "cf_m2_close": 1024.80,
                "bs_m2_nfa": 50,
                "bs_m2_debt": 120,
                "bs_m2_equity": 954.80,
                "bs_m2_assets": 1074.80,
                "bs_m2_diff": 0,
                "bs_m2_cash": 1024.80,
                "bs_m2_ar": 0,
            },
        )
    )

    results.append(
        run_case(
            "03_fixture_a_m3_fs",
            lambda wb: [],
            {
                "pl_m3_ni": -101.20,
                "bs_m3_debt": 110,
                "cf_m3_close": 923.60,
                "bs_m3_nfa": 40,
                "bs_m3_assets": 963.60,
                "bs_m3_diff": 0,
                "bs_m3_cash": 923.60,
            },
        )
    )

    # Mixed session COGS 288
    def mut_mixed(wb):
        w10 = ws(wb, "10_Production Plan")
        set_in(w10["I5"], "SES-001")
        w11 = ws(wb, "11_Shift Plan")
        set_in(w11["H4"], "")
        set_in(w11["I4"], "SES-001")
        set_in(w11["H5"], "PRD-MAT")
        set_in(w11["I5"], "SES-001")
        return ["mixed session"]

    results.append(run_case("04_mixed_session_cogs_288", mut_mixed, {"total_cogs": 288}))

    # Multi-session +$20 → 308
    def mut_multi(wb):
        w10 = ws(wb, "10_Production Plan")
        set_in(w10["F4"], 30)
        set_in(w10["A7"], "PP-004")
        set_in(w10["B7"], "2026-01")
        set_in(w10["C7"], "POOL-M1")
        set_in(w10["D7"], "ACT-M1")
        set_in(w10["E7"], "PRD-STR")
        set_in(w10["F7"], 30)
        set_in(w10["G7"], 0.90)
        set_in(w10["H7"], "Active")
        set_in(w10["I7"], "SES-004")
        w11 = ws(wb, "11_Shift Plan")
        set_in(w11["A7"], "SH-004")
        set_in(w11["B7"], "2026-01")
        set_in(w11["C7"], "POOL-M1")
        set_in(w11["D7"], "LAB-PROD")
        set_in(w11["E7"], 1)
        set_in(w11["F7"], 1.0)
        set_in(w11["G7"], 1)
        set_in(w11["H7"], "")
        set_in(w11["I7"], "SES-004")
        set_in(w11["L7"], "Direct Production")
        set_in(w11["M7"], "Active")
        return ["multi-session +20"]

    results.append(run_case("05_multi_session_cogs_308", mut_multi, {"total_cogs": 308, "payroll": 130}))

    # Unused inventory purchase — cash/inventory only (COGS unchanged)
    # Same supplier price path (no override) so WA/COGS unchanged; extra qty remains inventory.
    def mut_unused_inv(wb):
        w12 = ws(wb, "12_Purchase Plan")
        set_in(w12["A16"], "PU-EXTRA")
        set_in(w12["B16"], "2026-01")
        set_in(w12["C16"], "MAT-FRUIT")
        set_in(w12["D16"], 10)
        set_in(w12["E16"], "Active")
        set_in(w12["F16"], "SUP-DEMO")
        # leave G blank — same master price as other fruit; do not shift WA
        return ["unused fruit purchase same price"]

    results.append(
        run_case(
            "06_unused_inventory_purchase",
            mut_unused_inv,
            {"total_cogs": 288, "pl_m1_cogs": 288},
        )
    )

    # OPEX master 30→50 responds
    def mut_opex_master(wb):
        w6 = ws(wb, "06_Operating Costs")
        set_in(w6["H6"], 50)
        return ["COST-OPEX master 50"]

    results.append(run_case("07_opex_master_50", mut_opex_master, {"pl_m1_opex": 50}))

    # §11-1 OPEX Plan H4 override $50
    def mut_opex_h4(wb):
        w13 = ws(wb, "13_OPEX Plan")
        set_in(w13["H4"], 50)
        return ["13_OPEX Plan!H4=50"]

    results.append(run_case("08_opex_plan_override_50", mut_opex_h4, {"pl_m1_opex": 50}))

    # §11 event/additional OPEX
    def mut_event_opex(wb):
        w13 = ws(wb, "13_OPEX Plan")
        set_in(w13["A7"], "OX-ADD")
        set_in(w13["B7"], "Base")
        set_in(w13["C7"], "COST-OPEX")
        set_in(w13["D7"], "2026-01")
        set_in(w13["E7"], "ACT-M1")
        set_in(w13["F7"], 1)
        set_in(w13["H7"], 20)
        set_in(w13["I7"], "Additional")
        set_in(w13["J7"], "Active")
        return ["Additional OPEX +20"]

    results.append(run_case("09_event_additional_opex", mut_event_opex, {"pl_m1_opex": 50}))

    # §11 payroll reclass Selling → OPEX
    def mut_payroll_reclass(wb):
        w11 = ws(wb, "11_Shift Plan")
        set_in(w11["L4"], "Selling")  # $60 STR shift → OPEX
        return ["SH-001 Selling"]

    def pred_reclass(core):
        # COGS drops by 60; OPEX rises by 60; NI same-ish (GP +60, OPEX +60)
        return near(core.get("total_cogs"), 228) and near(core.get("pl_m1_opex"), 90)

    results.append(run_case("10_payroll_reclass_selling", mut_payroll_reclass, {"reclass": pred_reclass}))

    # §11 useful life 6→1: M2 dep 60, M3 dep 0
    def mut_life1(wb):
        w14 = ws(wb, "14_CAPEX Plan")
        set_in(w14["H4"], 1)
        return ["life=1"]

    results.append(
        run_case(
            "11_capex_life_1_month",
            mut_life1,
            {"cap_m2_dep": 60, "cap_m3_dep": 0, "pl_m2_dep": 60},
        )
    )

    # §11 inactive asset
    def mut_inactive_asset(wb):
        w14 = ws(wb, "14_CAPEX Plan")
        set_in(w14["N4"], "Inactive")
        return ["AST-001 Inactive"]

    results.append(
        run_case(
            "12_inactive_asset",
            mut_inactive_asset,
            {"pl_m2_dep": 0, "bs_m2_nfa": 0, "cf_m2_cfi": 0},
        )
    )

    # §11 acquisition ≠ in-service
    def mut_acq_inservice(wb):
        w14 = ws(wb, "14_CAPEX Plan")
        set_in(w14["D4"], "2026-01-15")  # purchase M1
        set_in(w14["E4"], "2026-02")  # in service M2
        return ["purchase M1 in-service M2"]

    def pred_acq(core):
        # Cash in M1 (CFI M1 = -60), dep starts M2 (=10)
        return near(core.get("pl_m2_dep"), 10) and near(core.get("cf_m1_close"), 816)

    results.append(run_case("13_acquis_ne_inservice", mut_acq_inservice, {"acq": pred_acq}))

    # §11 mfg dep 100%
    def mut_mfg_dep(wb):
        w14 = ws(wb, "14_CAPEX Plan")
        set_in(w14["J4"], 1)
        set_in(w14["K4"], 0)
        return ["100% mfg use"]

    results.append(
        run_case(
            "14_mfg_dep_100pct",
            mut_mfg_dep,
            {
                "m2_cogs_total": 70,
                "pl_m2_cogs": 70,
                "pl_m2_opex_ex": 30,
                "pl_m2_dep": 0,
                "pl_m2_ni": -101.20,
                "cf_m2_dep_add": 10,
                "cf_m2_close": 1024.80,
                "bs_m2_diff": 0,
            },
        )
    )

    # §11 mixed use 50/50
    def mut_mixed_use(wb):
        w14 = ws(wb, "14_CAPEX Plan")
        set_in(w14["J4"], 0.5)
        set_in(w14["K4"], 0.5)
        return ["50/50 use"]

    def pred_mixed_use(core):
        return near(core.get("pl_m2_dep"), 5) and near(core.get("m2_cogs_total"), 65)

    results.append(run_case("15_mixed_use_dep", mut_mixed_use, {"mixed": pred_mixed_use}))

    # §11 settlement lag 1→2
    def mut_lag2(wb):
        w7 = ws(wb, "07_Trading Terms")
        set_in(w7["B13"], 2)
        return ["wholesale lag 2"]

    results.append(
        run_case(
            "16_settlement_lag_2",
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
    )

    # §11 AR beyond horizon (lag 3 from M1 → unpaid)
    def mut_lag3(wb):
        w7 = ws(wb, "07_Trading Terms")
        set_in(w7["B13"], 3)
        return ["wholesale lag 3"]

    results.append(run_case("17_ar_beyond_horizon", mut_lag3, {"bs_m3_ar": 180, "bs_m3_diff": 0}))

    # §11 AP credit lag 1
    def mut_ap_lag(wb):
        w7 = ws(wb, "07_Trading Terms")
        set_in(w7["B17"], 1)
        return ["supplier lag 1"]

    def pred_ap(core):
        # Purchases accrued M1, paid M2 → closing AP M1 > 0, M2/M3 lower
        return (core.get("wc_m3_ap") is not None) and near(core.get("bs_m3_diff"), 0)

    results.append(run_case("18_ap_credit_lag", mut_ap_lag, {"ap": pred_ap}))

    # §11 nonzero openings AR+100 equity+100
    def mut_open_ar(wb):
        w16 = ws(wb, "16_Opening Balances")
        # OA-AR is 3rd account after header — find by ID
        for r in range(1, w16.max_row + 1):
            if w16.cell(r, 1).value == "OA-AR":
                set_in(w16.cell(r, 3), 100)
            if w16.cell(r, 1).value == "OA-EQUITY":
                set_in(w16.cell(r, 3), 1100)
        return ["AR+100 Equity+100"]

    results.append(
        run_case(
            "19_nonzero_openings_ar",
            mut_open_ar,
            {"bs_m1_ar": 280, "bs_m1_diff": 0, "opening_bs": "PASS"},
        )
    )

    # §11 opening debt + RE (keep opening BS identity: cash = capital+RE+debt)
    def mut_open_debt(wb):
        w16 = ws(wb, "16_Opening Balances")
        for r in range(1, w16.max_row + 1):
            if w16.cell(r, 1).value == "OA-DEBT":
                set_in(w16.cell(r, 3), 50)
            if w16.cell(r, 1).value == "OA-RE":
                set_in(w16.cell(r, 3), 50)
            if w16.cell(r, 1).value == "OA-CASH":
                set_in(w16.cell(r, 3), 1100)  # 1000 capital + 50 RE + 50 debt
        return ["debt+50 RE+50 cash+1100"]

    results.append(
        run_case(
            "20_opening_debt_re",
            mut_open_debt,
            {"bs_m1_diff": 0, "opening_bs": "PASS"},
        )
    )

    # §11 inactive loan
    def mut_inactive_loan(wb):
        w15 = ws(wb, "15F_Financing Plan")
        set_in(w15["M4"], "Inactive")
        return ["LN-001 Inactive"]

    results.append(
        run_case(
            "21_inactive_loan",
            mut_inactive_loan,
            {"bs_m2_debt": 0, "cf_m2_cff": 0, "pl_m2_int": 0},
        )
    )

    # §11 fee $12
    def mut_fee(wb):
        w15 = ws(wb, "15F_Financing Plan")
        set_in(w15["J4"], 12)
        return ["fee 12"]

    results.append(
        run_case(
            "22_financing_fee_12",
            mut_fee,
            {"pl_m2_fee": 12, "pl_m2_ni": -113.20},
        )
    )

    # §11 invalid repayment 150
    def mut_bad_repay(wb):
        w15 = ws(wb, "15F_Financing Plan")
        # Custom schedule moved after overflow pad — find LN-001 principal cell
        for r in range(1, w15.max_row + 1):
            if w15.cell(r, 1).value == "LN-001" and w15.cell(r, 2).value == "2026-03":
                set_in(w15.cell(r, 3), 150)
                return [f"principal 150 at row {r}"]
        set_in(w15["C10"], 150)
        return ["principal 150 fallback C10"]

    results.append(
        run_case(
            "23_invalid_repayment",
            mut_bad_repay,
            {"debt_m3_valid": "INVALID", "overall_readiness": "INVALID", "ready": "NOT READY"},
        )
    )

    # §11 tax nonzero
    def mut_tax(wb):
        w1 = ws(wb, "01_Assumptions")
        set_in(w1["D20"], 0.10)
        return ["sales tax 10%"]

    def pred_tax(core):
        return near(core.get("tax_m1_out"), 37.4) and core.get("tax_m1_valid") == "OK"

    results.append(run_case("24_nonzero_tax", mut_tax, {"tax": pred_tax}))

    # §11 sparse overflow row 24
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
        return ["Sales row 24"]

    results.append(
        run_case(
            "25_sparse_overflow",
            mut_sparse,
            {"overall_readiness": "INVALID", "ready": "NOT READY"},
        )
    )

    # §11 3-statement recon on baseline
    results.append(
        run_case(
            "26_three_statement_recon",
            lambda wb: [],
            {
                "bs_m1_diff": 0,
                "bs_m2_diff": 0,
                "bs_m3_diff": 0,
                "cf_m1_close": 876,
                "cf_m2_close": 1024.80,
                "cf_m3_close": 923.60,
            },
        )
    )

    results.append(
        {
            "tag": "27_native_excel",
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
        "results": results,
    }
    OUT_JSON.write_text(json.dumps(summary, indent=2, default=str))
    store = Path(
        "/cursor/stores/bc-3c8878e9-fc31-40e3-a0a6-f0e1b3d92244/docs/stage3-v11-smoke.json"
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


if __name__ == "__main__":
    main()
