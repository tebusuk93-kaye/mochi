#!/usr/bin/env python3
"""Stage 5A Final v1.2 smoke on actual XLSX via formulas 1.3.4.

P0 independent scenarios under all Active selections, fixture removal (Feb
dep/interest), month SKU recon, freeze retention, invalid nonselected.
Native Excel NOT EVALUATED.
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
    "Atelier_Mochi_Reference_Model_V2_Stage5A_Final_v1.2.xlsx"
)
OUT_JSON = Path("/tmp/stage5a_final_v12_smoke.json")
WORKDIR = Path("/tmp/stage5a-final-v12-smoke")
FONT_IN = Font(color="0000FF", name="Calibri", size=11)
TOL = 0.02
ENGINE = "formulas 1.3.4"
STORE_DOCS = Path(
    "/cursor/stores/bc-3c8878e9-fc31-40e3-a0a6-f0e1b3d92244/docs"
)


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
    outdir = path.parent / "out"
    if outdir.exists():
        shutil.rmtree(outdir)
    outdir.mkdir(parents=True)
    xl = formulas.ExcelModel().loads(str(path)).finish()
    xl.calculate()
    xl.write(dirpath=str(outdir))
    cands = [p for p in outdir.iterdir() if p.suffix.upper() == ".XLSX"]
    for p in cands:
        if p.stem.upper() == path.stem.upper():
            return p
    if not cands:
        raise RuntimeError(f"no calc output for {path}")
    return cands[0]


def cmp_row(w35, sid):
    for r in range(11, 14):
        if w35.cell(r, 1).value == sid:
            return {
                "rev": w35.cell(r, 11).value,
                "cogs": w35.cell(r, 12).value,
                "opex": w35.cell(r, 13).value,
                "ni": w35.cell(r, 14).value,
                "cash": w35.cell(r, 15).value,
                "dep": w35.cell(r, 16).value,
                "interest": w35.cell(r, 17).value,
                "status": w35.cell(r, 18).value,
                "fs_rev": w35.cell(r, 19).value,
                "fs_cogs": w35.cell(r, 20).value,
                "fs_ni": w35.cell(r, 21).value,
                "capex": w35.cell(r, 8).value,
                "fin": w35.cell(r, 9).value,
                "selected": w35.cell(r, 10).value,
            }
    return {}


def eng_block(wb, sid):
    w = ws(wb, "35S_Scenario Engine")
    for r in range(1, 200):
        if w.cell(r, 1).value == "Scenario ID" and w.cell(r, 2).value == sid:
            r0 = r - 1
            return {
                "hrs": w.cell(r0 + 11, 2).value,
                "pay": w.cell(r0 + 13, 2).value,
                "cogs": w.cell(r0 + 17, 2).value,
                "rev": w.cell(r0 + 18, 2).value,
                "opex": w.cell(r0 + 20, 2).value,
                "dep": w.cell(r0 + 21, 2).value,
                "int": w.cell(r0 + 22, 2).value,
                "ni": w.cell(r0 + 26, 2).value,
                "capex": w.cell(r0 + 27, 2).value,
                "fin": w.cell(r0 + 28, 2).value,
                "cash": w.cell(r0 + 33, 2).value,
                "status": w.cell(r0 + 34, 2).value,
            }
    return {}


def find_label(w, substr):
    for r in range(1, w.max_row + 1):
        v = w.cell(r, 1).value
        if isinstance(v, str) and substr.lower() in v.lower():
            return w.cell(r, 2).value
    return None


def read_core(wb):
    w29 = ws(wb, "29_P&L")
    w30 = ws(wb, "30_Cash Flow")
    w31 = ws(wb, "31_Balance Sheet")
    w32 = ws(wb, "32_Profitability")
    w33 = ws(wb, "33_Financial Ratios")
    w34 = ws(wb, "34_Funding Analysis")
    w35 = ws(wb, "35_Scenarios")
    w18 = ws(wb, "18_Revenue Calc")
    w36 = ws(wb, "36_Model Checks")

    ready = None
    for r in range(1, w18.max_row + 1):
        if isinstance(w18.cell(r, 1).value, str) and w18.cell(r, 1).value.startswith(
            "Plan Ready"
        ):
            ready = w18.cell(r, 2).value

    base, up, dn = cmp_row(w35, "Base"), cmp_row(w35, "Upside"), cmp_row(w35, "Downside")
    simul = None
    for r in range(1, 25):
        if w35.cell(r, 1).value == "Simultaneous comparison status":
            simul = w35.cell(r, 2).value

    peak = None
    for r in range(1, w34.max_row + 1):
        if isinstance(w34.cell(r, 1).value, str) and "Peak Funding" in str(
            w34.cell(r, 1).value
        ):
            peak = w34.cell(r, 2).value

    dscr = ic = None
    for r in range(1, w33.max_row + 1):
        if w33.cell(r, 1).value == "Interest Coverage" and w33.cell(r, 2).value == "2026-01":
            ic = w33.cell(r, 3).value
        if w33.cell(r, 1).value == "DSCR" and w33.cell(r, 2).value == "2026-01":
            dscr = w33.cell(r, 3).value

    def sku(s):
        for r in range(33, 38):
            if w32.cell(r, 1).value == s:
                return w32.cell(r, 6).value
        return None

    ch_recon = act_recon = sku_recon = None
    for r in range(1, 45):
        v = w32.cell(r, 1).value
        if isinstance(v, str) and "Channel Revenue Σ" in v:
            ch_recon = w32.cell(r, 4).value
        if isinstance(v, str) and "Activity Revenue Σ" in v:
            act_recon = w32.cell(r, 4).value
        if isinstance(v, str) and "SKU Direct Cost Σ" in v:
            sku_recon = w32.cell(r, 4).value

    ch_ret_rev = None
    for r in range(14, 18):
        if w32.cell(r, 1).value == "CH-RETAIL":
            ch_ret_rev = w32.cell(r, 3).value

    return {
        "ready": ready,
        "overall_readiness": find_label(w36, "Overall Readiness"),
        "fs_readiness": find_label(w36, "Overall Financial Readiness"),
        "pl_m1_rev": w29.cell(4, 2).value,
        "pl_m1_cogs": w29.cell(5, 2).value,
        "pl_m1_gp": w29.cell(6, 2).value,
        "pl_m1_opex": w29.cell(7, 2).value,
        "pl_m1_ni": w29.cell(16, 2).value,
        "pl_m1_op": w29.cell(10, 2).value,
        "pl_m2_ni": w29.cell(16, 3).value,
        "cf_m1_close": w30.cell(20, 2).value,
        "bs_m1_cash": w31.cell(4, 2).value,
        "bs_m2_cash": w31.cell(4, 3).value,
        "bs_m3_cash": w31.cell(4, 4).value,
        "bs_m1_debt": find_label(w31, "Debt") or w31.cell(20, 2).value,
        "vc": w32.cell(9, 9).value,
        "foh": w32.cell(9, 11).value,
        "pay": w32.cell(9, 12).value,
        "cm": w32.cell(9, 13).value,
        "cm_pct": w32.cell(9, 14).value,
        "ox": w32.cell(9, 15).value,
        "op": w32.cell(9, 17).value,
        "fixed": w32.cell(9, 20).value,
        "be": w32.cell(9, 21).value,
        "prof_validation": w32.cell(5, 2).value,
        "analysis_month": w32.cell(6, 2).value,
        "sku_str": sku("SKU-STR"),
        "channel_recon": ch_recon,
        "activity_recon": act_recon,
        "sku_recon": sku_recon,
        "ch_ret_rev": ch_ret_rev,
        "base_rev": base.get("rev"),
        "base_cogs": base.get("cogs"),
        "base_opex": base.get("opex"),
        "base_ni": base.get("ni"),
        "base_dep": base.get("dep"),
        "base_int": base.get("interest"),
        "base_cash": base.get("cash"),
        "base_capex": base.get("capex"),
        "base_fin": base.get("fin"),
        "base_status": base.get("status"),
        "base_fs_cogs": base.get("fs_cogs"),
        "up_rev": up.get("rev"),
        "up_cogs": up.get("cogs"),
        "up_opex": up.get("opex"),
        "up_ni": up.get("ni"),
        "up_status": up.get("status"),
        "up_fs_cogs": up.get("fs_cogs"),
        "dn_rev": dn.get("rev"),
        "dn_cogs": dn.get("cogs"),
        "dn_opex": dn.get("opex"),
        "dn_ni": dn.get("ni"),
        "dn_status": dn.get("status"),
        "dn_fs_cogs": dn.get("fs_cogs"),
        "simul": simul,
        "peak_shortfall": peak,
        "interest_coverage_m1": ic,
        "dscr_m1": dscr,
        "ratio_status": w33.cell(3, 2).value,
        "funding_status": w34.cell(4, 2).value,
        "eng_base": eng_block(wb, "Base"),
        "eng_up": eng_block(wb, "Upside"),
        "eng_dn": eng_block(wb, "Downside"),
    }


def main():
    WORKDIR.mkdir(parents=True, exist_ok=True)
    results = []

    def run_case(tag, mutator, expected=None, pred=None):
        expected = expected or {}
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
        out_wb = load_workbook(out, data_only=True)
        core = read_core(out_wb)
        checks = {}
        actual = {}
        for k, exp in expected.items():
            actual_v = core.get(k)
            actual[k] = actual_v
            checks[k] = near(actual_v, exp) if not isinstance(exp, str) else (actual_v == exp)
        if pred is not None:
            checks["pred"] = bool(pred(core))
            actual["pred_core"] = {
                k: core.get(k)
                for k in (
                    "base_cogs",
                    "up_cogs",
                    "dn_cogs",
                    "base_ni",
                    "up_ni",
                    "dn_ni",
                    "base_rev",
                    "up_rev",
                    "dn_rev",
                    "prof_validation",
                    "sku_recon",
                    "simul",
                    "pl_m1_cogs",
                    "pl_m1_ni",
                )
            }
        ok = all(checks.values())
        results.append(
            {
                "tag": tag,
                "mutated_cells": mutated,
                "expected": expected,
                "actual": actual,
                "checks": checks,
                "result": "PASS" if ok else "FAIL",
                "engine": ENGINE,
            }
        )

    # --- 01 Baseline freeze ---
    run_case(
        "01_baseline_freeze",
        lambda wb: [],
        {
            "pl_m1_rev": 374,
            "pl_m1_cogs": 288,
            "pl_m1_gp": 86,
            "pl_m1_ni": 56,
            "bs_m1_cash": 876,
            "bs_m2_cash": 1024.80,
            "bs_m3_cash": 923.60,
            "vc": 118,
            "pay": 110,
            "foh": 60,
            "ox": 30,
            "fixed": 200,
            "cm": 256,
            "be": 292.1875,
            "op": 56,
            "base_rev": 374,
            "up_rev": 374,
            "dn_rev": 374,
            "base_cogs": 288,
            "up_cogs": 288,
            "dn_cogs": 288,
            "base_opex": 30,
            "up_opex": 20,
            "dn_opex": 50,
            "base_ni": 56,
            "up_ni": 66,
            "dn_ni": 36,
            "simul": "PASS — independent 35S instances live for Base/Upside/Downside",
            "prof_validation": "OK",
            "sku_recon": "PASS",
            "sku_str": 62.0,
        },
    )

    # --- 02–04 Upside price independent under all Actives ---
    def mut_price(wb, active=None):
        set_in(ws(wb, "09_Sales Plan")["J9"], 6)
        touched = ["J9=6 Upside STR price"]
        if active:
            set_in(ws(wb, "01_Assumptions")["D5"], active)
            touched.append(f"Active={active}")
        return touched

    for i, active in enumerate(["Base", "Upside", "Downside"], start=2):
        run_case(
            f"0{i}_upside_price_active_{active.lower()}",
            lambda wb, a=active: mut_price(wb, a),
            {
                "base_rev": 374,
                "up_rev": 394,
                "dn_rev": 374,
                "base_cogs": 288,
                "up_cogs": 288,
                "dn_cogs": 288,
                "base_ni": 56,
                "up_ni": 86,
                "dn_ni": 36,
            },
            pred=lambda c, a=active: (
                (a != "Base" or (near(c.get("pl_m1_rev"), 374) and near(c.get("pl_m1_ni"), 56)))
                and (a != "Upside" or (near(c.get("pl_m1_rev"), 394) and near(c.get("pl_m1_ni"), 86)))
                and (a != "Downside" or near(c.get("pl_m1_opex"), 50))
            ),
        )

    # --- 05–07 P0 F7 +1h → COGS 288/308/288 NI 56/46/36 under all Actives ---
    def mut_f7(wb, active):
        set_in(ws(wb, "11_Shift Plan")["F7"], 4)
        set_in(ws(wb, "01_Assumptions")["D5"], active)
        return [f"F7=4 Active={active}"]

    for i, active in enumerate(["Base", "Upside", "Downside"], start=5):
        run_case(
            f"0{i}_f7_payroll_active_{active.lower()}",
            lambda wb, a=active: mut_f7(wb, a),
            {
                "base_rev": 374,
                "up_rev": 374,
                "dn_rev": 374,
                "base_cogs": 288,
                "up_cogs": 308,
                "dn_cogs": 288,
                "base_ni": 56,
                "up_ni": 46,
                "dn_ni": 36,
            },
            pred=lambda c: (
                c.get("base_status") == "OK"
                and c.get("up_status") == "OK"
                and c.get("dn_status") == "OK"
                and c.get("simul", "").startswith("PASS")
            ),
        )

    # --- 08 zero-output source fixed costs ---
    def mut_zero(wb):
        w9 = ws(wb, "09_Sales Plan")
        w10 = ws(wb, "10_Production Plan")
        touched = []
        for r in range(4, 25):
            if w9.cell(r, 12).value == "Base" and w9.cell(r, 1).value:
                set_in(w9.cell(r, 8), 0)
                set_in(w9.cell(r, 9), 0)
                touched.append(f"sales {r}")
            if w10.cell(r, 1).value and w10.cell(r, 12).value == "Base":
                set_in(w10.cell(r, 6), 0)
                touched.append(f"pp {r}")
        return touched

    run_case(
        "08_zero_output_source_fixed",
        mut_zero,
        {
            "pl_m1_cogs": 170,
            "pay": 110,
            "foh": 60,
            "ox": 30,
            "fixed": 200,
            "pl_m1_op": -200,
            "pl_m1_ni": -200,
        },
    )

    # --- 09 OPEX zero override ---
    run_case(
        "09_opex_zero_comparison",
        lambda wb: set_in(ws(wb, "13_OPEX Plan")["H4"], 0) or ["H4=0"],
        {"pl_m1_opex": 0, "base_opex": 0},
    )

    # --- 10 Feb SKU recon + ProfVal ---
    run_case(
        "10_feb_sku_recon",
        lambda wb: (
            set_in(ws(wb, "32_Profitability")["B6"], "2026-02") or ["Feb analysis"]
        ),
        {
            "channel_recon": "PASS",
            "activity_recon": "PASS",
            "sku_recon": "PASS",
            "prof_validation": "OK",
        },
        pred=lambda c: near(c.get("ch_ret_rev"), 0) and near(c.get("sku_str"), 0),
    )

    # --- 11 Feb comparison month: dep/interest (no fixture 0) → Base NI -101.20 ---
    run_case(
        "11_feb_cmp_dep_interest",
        lambda wb: set_in(ws(wb, "35_Scenarios")["B8"], "2026-02") or ["cmp Feb"],
        {
            "base_rev": 0,
            "base_cogs": 60,
            "base_opex": 30,
            "base_dep": 10,
            "base_int": 1.2,
            "base_ni": -101.2,
            "base_capex": 60,
            "base_fin": 120,
            "up_ni": -91.2,
            "dn_ni": -119.25,
        },
        pred=lambda c: (
            c.get("base_status") == "OK"
            and c.get("up_status") == "OK"
            and c.get("dn_status") == "OK"
            and not near(c.get("base_dep"), 0)  # must not be fixture-zero
            and not near(c.get("base_int"), 0)
        ),
    )

    # --- 12 Mar comparison month supported ---
    run_case(
        "12_mar_cmp_month",
        lambda wb: set_in(ws(wb, "35_Scenarios")["B8"], "2026-03") or ["cmp Mar"],
        {},
        pred=lambda c: (
            c.get("base_status") == "OK"
            and near(c.get("base_dep"), 10)
            and isinstance(c.get("base_ni"), (int, float))
        ),
    )

    # --- 13 CAPEX/financing isolation (M1 Base acq/draw = 0) ---
    run_case(
        "13_m1_capex_fin_filter",
        lambda wb: [],
        {"base_capex": 0, "base_fin": 0},
    )

    # --- 14 min cash / funding ---
    run_case(
        "14_min_cash",
        lambda wb: set_in(ws(wb, "01_Assumptions")["D27"], 1100) or ["min1100"],
        {},
        pred=lambda c: near(c.get("peak_shortfall"), 224),
    )

    # --- 15 ratio N/A ---
    run_case(
        "15_ratio_na",
        lambda wb: [],
        {},
        pred=lambda c: c.get("interest_coverage_m1") == "N/A" and c.get("dscr_m1") == "N/A",
    )

    # --- 16 invalid channel → NOT READY / INVALID ---
    run_case(
        "16_invalid_channel",
        lambda wb: set_in(ws(wb, "09_Sales Plan")["E4"], "CH-UNKNOWN") or ["bad ch"],
        {},
        pred=lambda c: (
            (c.get("ready") == "NOT READY" or c.get("fs_readiness") == "NOT READY")
            and (
                c.get("prof_validation") == "INVALID"
                or c.get("ratio_status") == "INVALID"
                or c.get("funding_status") == "INVALID"
            )
        ),
    )

    # --- 17 nonselected must not PASS FS recon ---
    run_case(
        "17_nonselected_fs_recon_blank",
        lambda wb: set_in(ws(wb, "01_Assumptions")["D5"], "Base") or ["Active=Base"],
        {},
        pred=lambda c: (
            c.get("base_fs_cogs") == "PASS"
            and (c.get("up_fs_cogs") in (None, ""))
            and (c.get("dn_fs_cogs") in (None, ""))
        ),
    )

    # --- 18 F7 under Upside Active: selected P&L COGS 308, comparison still 288/308/288 ---
    run_case(
        "18_f7_upside_active_pl_vs_cmp",
        lambda wb: mut_f7(wb, "Upside"),
        {
            "pl_m1_cogs": 308,
            "base_cogs": 288,
            "up_cogs": 308,
            "dn_cogs": 288,
            "base_ni": 56,
            "up_ni": 46,
            "dn_ni": 36,
        },
    )

    # --- 19 equal-volume alone is not PASS: simul requires numeric NI/COGS ---
    run_case(
        "19_simul_requires_numeric_pnl",
        lambda wb: [],
        {},
        pred=lambda c: (
            c.get("simul", "").startswith("PASS")
            and all(
                isinstance(c.get(k), (int, float))
                for k in (
                    "base_rev",
                    "up_rev",
                    "dn_rev",
                    "base_cogs",
                    "up_cogs",
                    "dn_cogs",
                    "base_ni",
                    "up_ni",
                    "dn_ni",
                )
            )
        ),
    )

    results.append(
        {
            "tag": "99_native_excel",
            "mutated_cells": [],
            "expected": {"native_excel": "manual Excel desktop verification"},
            "actual": {},
            "checks": {"native_excel": False},
            "result": "NOT EVALUATED",
            "engine": "Microsoft Excel (desktop) — not available",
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
    Path("/agent/repos/mochi/docs/stage5a-final-v12-smoke.json").write_text(
        json.dumps(summary, indent=2, default=str)
    )
    STORE_DOCS.mkdir(parents=True, exist_ok=True)
    (STORE_DOCS / "stage5a-final-v12-smoke.json").write_text(
        json.dumps(summary, indent=2, default=str)
    )
    print(
        json.dumps(
            {
                "pass": pass_n,
                "fail": fail_n,
                "not_evaluated": ne_n,
                "all_blocking_pass": fail_n == 0,
            },
            indent=2,
        )
    )
    for x in results:
        bad = {k: v for k, v in x["checks"].items() if not v}
        print(x["tag"], x["result"], bad or "ok")
        if x["result"] == "FAIL":
            print("  expected:", x["expected"])
            print("  actual:", {k: x["actual"].get(k) for k in x["expected"]})
            if "pred" in x["checks"] and not x["checks"]["pred"]:
                print("  pred_core:", x["actual"].get("pred_core"))


if __name__ == "__main__":
    main()
