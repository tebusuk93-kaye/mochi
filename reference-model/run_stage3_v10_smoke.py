#!/usr/bin/env python3
"""Stage 3 v1.0 smoke acceptance (formulas 1.3.4) on actual XLSX."""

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
    "Atelier_Mochi_Reference_Model_V2_Stage3_v1.0.xlsx"
)
OUT_JSON = Path("/tmp/stage3_v10_smoke.json")
WORKDIR = Path("/tmp/stage3-v10-smoke")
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


def find_ok_dl(w20):
    out = {}
    for r in range(1, w20.max_row + 1):
        oid = w20.cell(r, 1).value
        if isinstance(oid, str) and oid.startswith("OK-"):
            out[oid] = {
                "product": w20.cell(r, 4).value,
                "product_dl": w20.cell(r, 10).value,
                "session_dl": w20.cell(r, 11).value,
                "allocated_dl": w20.cell(r, 12).value,
            }
    return out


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

    return {
        "draft_revenue": draft,
        "validated_revenue": validated,
        "ready": ready,
        "overall_readiness": find_label(w36, "Overall Readiness"),
        "total_cogs": pick("Total COGS"),
        "gp": pick("Gross Profit (validated)", "Gross Profit"),
        "incurred": pick("Total manufacturing cost incurred"),
        "payroll": find_label(w20, "Total Active Planned Payroll"),
        "payroll_id": find_label(w20, "Payroll identity"),
        "src_recon": pick("Independent source vs disposition recon"),
        "ok_dl": find_ok_dl(w20),
        "m1": find_month_cogs(w23, "2026-01"),
        "m2": find_month_cogs(w23, "2026-02"),
        # P&L M1 / M2
        "pl_m1_rev": pl_col(w29, 0, 4),
        "pl_m1_cogs": pl_col(w29, 0, 5),
        "pl_m1_gp": pl_col(w29, 0, 6),
        "pl_m1_opex": pl_col(w29, 0, 7),
        "pl_m1_ni": pl_col(w29, 0, 15),
        "pl_m2_rev": pl_col(w29, 1, 4),
        "pl_m2_cogs": pl_col(w29, 1, 5),
        "pl_m2_opex_ex": pl_col(w29, 1, 7),
        "pl_m2_dep": pl_col(w29, 1, 8),
        "pl_m2_int": pl_col(w29, 1, 12),
        "pl_m2_ni": pl_col(w29, 1, 15),
        # CF
        "cf_m1_close": pl_col(w30, 0, 17),
        "cf_m2_cfo": pl_col(w30, 1, 10),
        "cf_m2_cfi": pl_col(w30, 1, 12),
        "cf_m2_cff": pl_col(w30, 1, 15),
        "cf_m2_close": pl_col(w30, 1, 17),
        # BS
        "bs_m1_ar": pl_col(w31, 0, 5),
        "bs_m1_assets": pl_col(w31, 0, 8),
        "bs_m1_equity": pl_col(w31, 0, 14),
        "bs_m1_diff": pl_col(w31, 0, 16),
        "bs_m2_ar": pl_col(w31, 1, 5),
        "bs_m2_nfa": pl_col(w31, 1, 7),
        "bs_m2_assets": pl_col(w31, 1, 8),
        "bs_m2_debt": pl_col(w31, 1, 10),
        "bs_m2_equity": pl_col(w31, 1, 14),
        "bs_m2_diff": pl_col(w31, 1, 16),
        "bs_m2_cash": pl_col(w31, 1, 4),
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
        "core": core,
        "checks": checks,
        "result": "PASS" if passed else "FAIL",
        "engine": ENGINE,
    }


def main():
    results = []

    # 1. Stage 2 baseline freeze
    results.append(
        run_case(
            "01_stage2_baseline_freeze",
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

    # 2. Init A failure1 — shared SES-001 + matcha-specific
    def mut_a1(wb):
        w10 = ws(wb, "10_Production Plan")
        set_in(w10["I5"], "SES-001")  # MAT into SES-001 with STR
        w11 = ws(wb, "11_Shift Plan")
        set_in(w11["H4"], "")  # $60 session-only on SES-001
        set_in(w11["I4"], "SES-001")
        set_in(w11["H5"], "PRD-MAT")  # $40 matcha-specific
        set_in(w11["I5"], "SES-001")
        return ["MAT→SES-001", "SH-001 session-only $60", "SH-002 MAT $40 on SES-001"]

    def pred_a1(core):
        ok = core.get("ok_dl") or {}
        return (
            near((ok.get("OK-001") or {}).get("allocated_dl"), 36)
            and near((ok.get("OK-002") or {}).get("allocated_dl"), 64)
            and near((ok.get("OK-003") or {}).get("allocated_dl"), 10)
            and near(core.get("payroll"), 110)
            and near(core.get("total_cogs"), 288)
        )

    results.append(run_case("02_init_a_failure1_session_payroll", mut_a1, {"a1": pred_a1}))

    # 3. Init A failure2 — multi-session OpKey + $20
    def mut_a2(wb):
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
        set_in(w11["F7"], 1.0)  # $20 at $20/hr
        set_in(w11["G7"], 1)
        set_in(w11["H7"], "")
        set_in(w11["I7"], "SES-004")
        set_in(w11["L7"], "Direct Production")
        set_in(w11["M7"], "Active")
        return ["STR split 30+30 SES-001/SES-004", "SH-004 $20 session-only SES-004"]

    results.append(
        run_case(
            "03_init_a_failure2_multi_session",
            mut_a2,
            {"total_cogs": 308, "payroll": 130},
        )
    )

    # 4. Init B sparse sales row 24 → readiness FAIL
    def mut_sparse(wb):
        w9 = ws(wb, "09_Sales Plan")
        # Row 24 = 4+20 = first overflow beyond SALES_CAP=20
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
        return ["Sales row 24 SP-OVERFLOW"]

    results.append(
        run_case(
            "04_init_b_sparse_overflow",
            mut_sparse,
            {"overall_readiness": "INVALID", "ready": "NOT READY"},
        )
    )

    # 5. Fixture A M1 FS
    results.append(
        run_case(
            "05_fixture_a_m1_fs",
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

    # 6. Fixture A M2 FS + BS identities
    results.append(
        run_case(
            "06_fixture_a_m2_fs",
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

    # 7. Unequal purchase still 294
    def mut_unequal(wb):
        w12 = ws(wb, "12_Purchase Plan")
        set_in(w12["D7"], 20)
        set_in(w12["G7"], 0.30)
        set_in(w12["A15"], "PU-004B")
        set_in(w12["B15"], "2026-01")
        set_in(w12["C15"], "MAT-FRUIT")
        set_in(w12["D15"], 40)
        set_in(w12["E15"], "Active")
        set_in(w12["F15"], "SUP-DEMO")
        set_in(w12["G15"], 0.90)
        return ["unequal fruit purchase"]

    results.append(run_case("07_unequal_purchase_294", mut_unequal, {"total_cogs": 294}))

    # 8. Source recon PASS on baseline
    results.append(
        run_case(
            "08_source_recon_pass",
            lambda wb: [],
            {"src_recon": "PASS", "payroll_id": "PASS"},
        )
    )

    # 9. Native Excel NOT EVALUATED
    results.append(
        {
            "tag": "09_native_excel",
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
        "/cursor/stores/bc-3c8878e9-fc31-40e3-a0a6-f0e1b3d92244/docs/stage3-v10-smoke.json"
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
            print("  actual:", {k: x["core"].get(k) for k in x["expected"]})


if __name__ == "__main__":
    main()
