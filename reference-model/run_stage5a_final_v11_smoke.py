#!/usr/bin/env python3
"""Stage 5A Final v1.1 smoke on actual XLSX via formulas 1.3.4.

P0 independent scenarios, P1 source fixed costs, freeze retention.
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
    "Atelier_Mochi_Reference_Model_V2_Stage5A_Final_v1.1.xlsx"
)
OUT_JSON = Path("/tmp/stage5a_final_v11_smoke.json")
WORKDIR = Path("/tmp/stage5a-final-v11-smoke")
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
                "status": w35.cell(r, 18).value,
            }
    return {}


def read_core(wb):
    w29 = ws(wb, "29_P&L")
    w31 = ws(wb, "31_Balance Sheet")
    w32 = ws(wb, "32_Profitability")
    w33 = ws(wb, "33_Financial Ratios")
    w34 = ws(wb, "34_Funding Analysis")
    w35 = ws(wb, "35_Scenarios")
    w18 = ws(wb, "18_Revenue Calc")
    w36 = ws(wb, "36_Model Checks")

    ready = None
    for r in range(1, w18.max_row + 1):
        if isinstance(w18.cell(r, 1).value, str) and w18.cell(r, 1).value.startswith("Plan Ready"):
            ready = w18.cell(r, 2).value

    base, up, dn = cmp_row(w35, "Base"), cmp_row(w35, "Upside"), cmp_row(w35, "Downside")
    simul = None
    for r in range(1, 25):
        if w35.cell(r, 1).value == "Simultaneous comparison status":
            simul = w35.cell(r, 2).value

    peak = None
    for r in range(1, w34.max_row + 1):
        if isinstance(w34.cell(r, 1).value, str) and "Peak Funding" in str(w34.cell(r, 1).value):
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

    ch_recon = act_recon = None
    for r in range(1, 45):
        v = w32.cell(r, 1).value
        if isinstance(v, str) and "Channel Revenue Σ" in v:
            ch_recon = w32.cell(r, 4).value
        if isinstance(v, str) and "Activity Revenue Σ" in v:
            act_recon = w32.cell(r, 4).value

    return {
        "ready": ready,
        "fs_readiness": None,
        "overall_readiness": None,
        "pl_m1_rev": w29.cell(4, 2).value,
        "pl_m1_cogs": w29.cell(5, 2).value,
        "pl_m1_gp": w29.cell(6, 2).value,
        "pl_m1_opex": w29.cell(7, 2).value,
        "pl_m1_ni": w29.cell(16, 2).value,
        "pl_m1_op": w29.cell(10, 2).value,
        "bs_m1_cash": w31.cell(4, 2).value,
        "bs_m2_cash": w31.cell(4, 3).value,
        "bs_m3_cash": w31.cell(4, 4).value,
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
        "base_rev": base.get("rev"),
        "base_cogs": base.get("cogs"),
        "base_opex": base.get("opex"),
        "base_ni": base.get("ni"),
        "up_rev": up.get("rev"),
        "up_cogs": up.get("cogs"),
        "up_opex": up.get("opex"),
        "up_ni": up.get("ni"),
        "dn_rev": dn.get("rev"),
        "dn_cogs": dn.get("cogs"),
        "dn_opex": dn.get("opex"),
        "dn_ni": dn.get("ni"),
        "simul": simul,
        "peak_shortfall": peak,
        "interest_coverage_m1": ic,
        "dscr_m1": dscr,
        "ratio_status": w33.cell(3, 2).value,
        "funding_status": w34.cell(4, 2).value,
        "ch_ret_rev": None,
    }


def find_label(w, substr):
    for r in range(1, w.max_row + 1):
        v = w.cell(r, 1).value
        if isinstance(v, str) and substr.lower() in v.lower():
            return w.cell(r, 2).value
    return None


def enrich(wb, core):
    w36 = ws(wb, "36_Model Checks")
    core["overall_readiness"] = find_label(w36, "Overall Readiness")
    core["fs_readiness"] = find_label(w36, "Overall Financial Readiness")
    w32 = ws(wb, "32_Profitability")
    for r in range(14, 18):
        if w32.cell(r, 1).value == "CH-RETAIL":
            core["ch_ret_rev"] = w32.cell(r, 3).value
    return core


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
        out_wb = load_workbook(out, data_only=True)
        core = enrich(out_wb, read_core(out_wb))
        checks = {}
        actual = {}
        for k, exp in expected.items():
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
                "expected": expected,
                "actual": actual,
                "checks": checks,
                "result": "PASS" if ok else "FAIL",
                "engine": ENGINE,
            }
        )

    run_case(
        "01_base_fixture",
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
            "simul": "PASS — independent 35S blocks live for Base/Upside/Downside",
            "prof_validation": "OK",
        },
    )

    def mut_price(wb):
        set_in(ws(wb, "09_Sales Plan")["J9"], 6)
        return ["J9=6 Upside STR price"]

    run_case(
        "02_upside_price_only_base_active",
        mut_price,
        {
            "base_rev": 374,
            "up_rev": 394,
            "dn_rev": 374,
            "base_cogs": 288,
            "up_cogs": 288,
            "dn_cogs": 288,
            "base_opex": 30,
            "up_opex": 20,
            "dn_opex": 50,
            "base_ni": 56,
            "up_ni": 86,
            "dn_ni": 36,
            "pl_m1_rev": 374,
            "pl_m1_ni": 56,
        },
    )

    def mut_price_up_active(wb):
        set_in(ws(wb, "09_Sales Plan")["J9"], 6)
        set_in(ws(wb, "01_Assumptions")["D5"], "Upside")
        return ["J9=6", "Active=Upside"]

    run_case(
        "03_upside_price_upside_active",
        mut_price_up_active,
        {
            "base_rev": 374,
            "up_rev": 394,
            "dn_rev": 374,
            "base_cogs": 288,
            "up_cogs": 288,
            "dn_cogs": 288,
            "base_opex": 30,
            "up_opex": 20,
            "dn_opex": 50,
            "base_ni": 56,
            "up_ni": 86,
            "dn_ni": 36,
            "pl_m1_rev": 394,
            "pl_m1_ni": 86,
        },
    )

    def mut_price_dn_active(wb):
        set_in(ws(wb, "09_Sales Plan")["J9"], 6)
        set_in(ws(wb, "01_Assumptions")["D5"], "Downside")
        return ["J9=6", "Active=Downside"]

    run_case(
        "04_upside_price_downside_active",
        mut_price_dn_active,
        {
            "base_rev": 374,
            "up_rev": 394,
            "dn_rev": 374,
            "base_ni": 56,
            "up_ni": 86,
            "dn_ni": 36,
            "pl_m1_opex": 50,
        },
    )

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
        "05_zero_output_source_fixed",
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

    run_case(
        "06_opex_zero_comparison",
        lambda wb: set_in(ws(wb, "13_OPEX Plan")["H4"], 0) or ["H4=0"],
        {"pl_m1_opex": 0, "base_opex": 0},
    )

    run_case(
        "07_feb_recon",
        lambda wb: set_in(ws(wb, "32_Profitability")["B6"], "2026-02") or ["Feb"],
        {"channel_recon": "PASS", "activity_recon": "PASS", "prof_validation": "OK"},
        pred=lambda c: near(c.get("ch_ret_rev"), 0),
    )

    run_case(
        "08_min_cash",
        lambda wb: set_in(ws(wb, "01_Assumptions")["D27"], 1100) or ["min1100"],
        {},
        pred=lambda c: near(c.get("peak_shortfall"), 224),
    )

    run_case(
        "09_ratio_na",
        lambda wb: [],
        {},
        pred=lambda c: c.get("interest_coverage_m1") == "N/A" and c.get("dscr_m1") == "N/A",
    )

    run_case(
        "10_invalid_channel",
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

    run_case(
        "11_sku_direct",
        lambda wb: [],
        {"sku_str": 62.0},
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
    Path("/agent/repos/mochi/docs/stage5a-final-v11-smoke.json").write_text(
        json.dumps(summary, indent=2, default=str)
    )
    store = Path("/cursor/stores/bc-3c8878e9-fc31-40e3-a0a6-f0e1b3d92244/docs/stage5a-final-v11-smoke.json")
    store.write_text(json.dumps(summary, indent=2, default=str))
    print(json.dumps({"pass": pass_n, "fail": fail_n, "not_evaluated": ne_n, "all_blocking_pass": fail_n == 0}, indent=2))
    for x in results:
        bad = {k: v for k, v in x["checks"].items() if not v}
        print(x["tag"], x["result"], bad or "ok")
        if x["result"] == "FAIL":
            print("  actual:", {k: x["actual"].get(k) for k in x["expected"]})


if __name__ == "__main__":
    main()
