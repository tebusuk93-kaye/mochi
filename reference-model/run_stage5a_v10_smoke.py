#!/usr/bin/env python3
"""Stage 5A v1.0 smoke on actual XLSX via formulas 1.3.4.

Preserves Stage 4 Final v1.2 freeze + Stage 5A analytical acceptance.
Native Excel NOT EVALUATED. Fixture expectations live here — not in CALC cells.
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
    "Atelier_Mochi_Reference_Model_V2_Stage5A_v1.0.xlsx"
)
OUT_JSON = Path("/tmp/stage5a_v10_smoke.json")
WORKDIR = Path("/tmp/stage5a-v10-smoke")
FONT_IN = Font(color="0000FF", name="Calibri", size=11)
TOL = 0.02
ENGINE = "formulas 1.3.4"

EXP_VC = 118.0
EXP_CM = 256.0
EXP_FIXED = 200.0
EXP_BE = 292.1875
EXP_CM_PCT = 256.0 / 374.0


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


def pl_col(w, month_idx, row):
    return w.cell(row, 2 + month_idx).value


def sku_direct(w32, sku):
    for r in range(1, w32.max_row + 1):
        if w32.cell(r, 1).value == sku:
            return w32.cell(r, 6).value
    return None


def channel_direct(w32, ch):
    for r in range(1, w32.max_row + 1):
        if w32.cell(r, 1).value == ch:
            return {
                "rev": w32.cell(r, 3).value,
                "sold_mfg": w32.cell(r, 4).value,
                "pack": w32.cell(r, 5).value,
                "direct": w32.cell(r, 6).value,
            }
    return None


def read_core(wb):
    w18 = ws(wb, "18_Revenue Calc")
    w23 = ws(wb, "23_COGS Calc")
    w36 = ws(wb, "36_Model Checks")
    w29 = ws(wb, "29_P&L")
    w31 = ws(wb, "31_Balance Sheet")
    w24 = ws(wb, "24_OPEX Calc")
    w32 = ws(wb, "32_Profitability")
    w33 = ws(wb, "33_Financial Ratios")
    w34 = ws(wb, "34_Funding Analysis")
    w35 = ws(wb, "35_Scenarios")

    draft, validated, ready = find_draft_validated(w18)

    cogs_lab = {}
    for r in range(1, 200):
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
            break

    shortfall = peak = None
    for r in range(1, w34.max_row + 1):
        if w34.cell(r, 1).value == "2026-01":
            shortfall = w34.cell(r, 11).value
        if isinstance(w34.cell(r, 1).value, str) and "Peak Funding" in str(w34.cell(r, 1).value):
            peak = w34.cell(r, 2).value

    ratio_na = ratio_status = dscr_m1 = de_m1 = None
    ratio_status = w33.cell(3, 2).value
    for r in range(1, w33.max_row + 1):
        if w33.cell(r, 1).value == "Interest Coverage" and w33.cell(r, 2).value == "2026-01":
            ratio_na = w33.cell(r, 3).value
        if w33.cell(r, 1).value == "DSCR" and w33.cell(r, 2).value == "2026-01":
            dscr_m1 = w33.cell(r, 3).value
        if w33.cell(r, 1).value == "Debt / Equity" and w33.cell(r, 2).value == "2026-01":
            de_m1 = w33.cell(r, 3).value

    ch_ret = channel_direct(w32, "CH-RETAIL")
    ch_wh = channel_direct(w32, "CH-WHOLESALE")

    channel_recon = activity_recon = None
    for r in range(1, w32.max_row + 1):
        v = w32.cell(r, 1).value
        if not isinstance(v, str):
            continue
        if "Channel Revenue Σ" in v:
            channel_recon = w32.cell(r, 4).value
        if "Activity Revenue Σ" in v:
            activity_recon = w32.cell(r, 4).value

    scenario_contam = scenario_recog = m1_capex_check = simul = None
    for r in range(1, w35.max_row + 1):
        lab = w35.cell(r, 1).value
        if not isinstance(lab, str):
            continue
        if "contamination" in lab.lower():
            scenario_contam = w35.cell(r, 2).value
        if "M1 CAPEX/Financing filter" in lab:
            m1_capex_check = w35.cell(r, 2).value
        if "Simultaneous comparison status" in lab:
            simul = w35.cell(r, 2).value
    scenario_recog = w35.cell(4, 2).value

    return {
        "draft_revenue": draft,
        "validated_revenue": validated,
        "ready": ready,
        "overall_readiness": find_label(w36, "Overall Readiness"),
        "schedule_integrity": find_label(w36, "Schedule Integrity"),
        "fs_readiness": find_label(w36, "Overall Financial Readiness"),
        "pl_m1_rev": pl_col(w29, 0, 4),
        "pl_m1_cogs": pl_col(w29, 0, 5),
        "pl_m1_gp": pl_col(w29, 0, 6),
        "pl_m1_opex_ex": pl_col(w29, 0, 7),
        "pl_m1_ni": pl_col(w29, 0, 16),
        "pl_m1_tax": pl_col(w29, 0, 15),
        "bs_m1_cash": pl_col(w31, 0, 4),
        "bs_m2_cash": pl_col(w31, 1, 4),
        "bs_m3_cash": pl_col(w31, 2, 4),
        "bs_m1_diff": pl_col(w31, 0, 17),
        "bs_m2_diff": pl_col(w31, 1, 17),
        "bs_m3_diff": pl_col(w31, 2, 17),
        "sold_mfg": pick("Sold-product manufacturing cost"),
        "sale_pack": pick("Sale-stage packaging"),
        "disposal": pick("Unsold FG disposal"),
        "unalloc": pick("Unallocated fixed manufacturing OH"),
        "bridge_direct": pick("Bridge Σ Direct Sales Cost"),
        "bridge_sold_recon": pick("Bridge vs Company Sold Mfg recon"),
        "sku_str": sku_direct(w32, "SKU-STR"),
        "sku_mat": sku_direct(w32, "SKU-MAT"),
        "sku_box": sku_direct(w32, "SKU-BOX"),
        "sku_tea": sku_direct(w32, "SKU-TEA"),
        "sku_set": sku_direct(w32, "SKU-SET"),
        "ch_retail_rev": (ch_ret or {}).get("rev"),
        "ch_retail_direct": (ch_ret or {}).get("direct"),
        "ch_wh_rev": (ch_wh or {}).get("rev"),
        "ch_wh_direct": (ch_wh or {}).get("direct"),
        "channel_recon": channel_recon,
        "activity_recon": activity_recon,
        "prof_validation": w32.cell(5, 2).value,
        "vc_m1": w32.cell(9, 9).value,
        "cm_m1": w32.cell(9, 13).value,
        "cm_pct_m1": w32.cell(9, 14).value,
        "fixed_payroll_m1": w32.cell(9, 12).value,
        "fixed_foh_m1": w32.cell(9, 11).value,
        "fixed_opex_m1": w32.cell(9, 15).value,
        "fixed_base_m1": w32.cell(9, 20).value,
        "be_m1": w32.cell(9, 21).value,
        "op_m1": w32.cell(9, 17).value,
        "analysis_month": w32.cell(6, 2).value,
        "ratio_status": ratio_status,
        "funding_status": w34.cell(4, 2).value,
        "funding_shortfall_m1": shortfall,
        "peak_shortfall": peak,
        "interest_coverage_m1": ratio_na,
        "dscr_m1": dscr_m1,
        "de_m1": de_m1,
        "scenario_contam": scenario_contam,
        "scenario_recog": scenario_recog,
        "m1_capex_check": m1_capex_check,
        "simul": simul,
        "opex_base": w35.cell(11, 7).value,
        "opex_up": w35.cell(12, 7).value,
        "opex_dn": w35.cell(13, 7).value,
        "ni_base": w35.cell(11, 14).value,
        "ni_up": w35.cell(12, 14).value,
        "ni_dn": w35.cell(13, 14).value,
        "ox_m1_total": w24.cell(ox_m1, 8).value if ox_m1 else None,
        "act_m2_rev": w32.cell(25, 2).value,
        "act_m3_rev": w32.cell(26, 2).value,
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
                "core": {k: core.get(k) for k in list(expected) + [
                    "overall_readiness", "fs_readiness", "ready", "prof_validation",
                    "vc_m1", "cm_m1", "fixed_base_m1", "be_m1", "simul",
                ]},
                "checks": checks,
                "result": "PASS" if ok else "FAIL",
                "engine": ENGINE,
            }
        )

    run_case(
        "01_base_fixture",
        lambda wb: [],
        {
            "validated_revenue": 374,
            "pl_m1_cogs": 288,
            "pl_m1_gp": 86,
            "pl_m1_ni": 56,
            "bs_m1_cash": 876,
            "bs_m2_cash": 1024.80,
            "bs_m3_cash": 923.60,
            "bs_m1_diff": 0,
            "bs_m2_diff": 0,
            "bs_m3_diff": 0,
            "overall_readiness": "OK",
            "ready": "READY",
            "fs_readiness": "READY",
            "sold_mfg": 229.822222,
            "sale_pack": 7,
            "bridge_direct": 236.822222,
            "bridge_sold_recon": "PASS",
            "prof_validation": "OK",
        },
    )
    run_case(
        "02_sku_direct_costs",
        lambda wb: [],
        {
            "sku_str": 62.0,
            "sku_mat": 30.533333,
            "sku_box": 117.888889,
            "sku_tea": 8.40,
            "sku_set": 18.0,
        },
    )
    run_case(
        "03_channel_direct_costs",
        lambda wb: [],
        {
            "ch_retail_rev": 194,
            "ch_retail_direct": 118.933333,
            "ch_wh_rev": 180,
            "ch_wh_direct": 117.888889,
            "channel_recon": "PASS",
        },
    )

    def mut_price(wb):
        w4 = ws(wb, "04_Products")
        for r in range(70, 85):
            if w4.cell(r, 1).value in ("CP-STR-RET", "CP-STR-RET-U", "CP-STR-RET-D"):
                set_in(w4.cell(r, 4), 6)
        return ["STR price 5→6"]

    run_case(
        "05_price_only_invariance",
        mut_price,
        {"pl_m1_rev": 394, "sku_str": 62.0, "pl_m1_cogs": 288, "pl_m1_gp": 106},
    )

    run_case(
        "09_cm_breakeven_5a",
        lambda wb: [],
        {
            "vc_m1": EXP_VC,
            "cm_m1": EXP_CM,
            "cm_pct_m1": EXP_CM_PCT,
            "fixed_payroll_m1": 110,
            "fixed_foh_m1": 60,
            "fixed_opex_m1": 30,
            "fixed_base_m1": EXP_FIXED,
            "be_m1": EXP_BE,
            "op_m1": 56,
        },
    )

    run_case(
        "11_scenario_upside",
        lambda wb: set_in(ws(wb, "01_Assumptions")["D5"], "Upside") or ["Upside"],
        {"pl_m1_opex_ex": 20, "pl_m1_cogs": 288, "bs_m1_diff": 0},
        pred=lambda c: near(c.get("pl_m1_ni"), 66),
    )
    run_case(
        "12_scenario_downside",
        lambda wb: set_in(ws(wb, "01_Assumptions")["D5"], "Downside") or ["Downside"],
        {"pl_m1_opex_ex": 50, "pl_m1_cogs": 288, "bs_m1_diff": 0},
    )
    run_case(
        "13_unknown_scenario",
        lambda wb: set_in(ws(wb, "01_Assumptions")["D5"], "Unknown") or ["Unknown"],
        {},
        pred=lambda c: c.get("ready") == "NOT READY" or c.get("fs_readiness") == "NOT READY"
        or c.get("scenario_recog") == "REJECT",
    )
    run_case(
        "14_simultaneous_scenario_comparison",
        lambda wb: [],
        {
            "opex_base": 30,
            "opex_up": 20,
            "opex_dn": 50,
            "ni_base": 56,
            "ni_up": 66,
            "ni_dn": 36,
            "m1_capex_check": "PASS — Base M1 CAPEX/draw = 0",
            "simul": "PASS — formula mirror live for Base/Upside/Downside",
            "scenario_contam": "PASS — only Active Scenario OPEX rows OK",
        },
    )

    run_case(
        "14b_opex_zero_in_comparison",
        lambda wb: set_in(ws(wb, "13_OPEX Plan")["H4"], 0) or ["H4=0"],
        {"pl_m1_opex_ex": 0, "opex_base": 0},
    )

    run_case(
        "15_min_cash_shortfall",
        lambda wb: set_in(ws(wb, "01_Assumptions")["D27"], 1100) or ["min cash 1100"],
        {},
        pred=lambda c: near(c.get("peak_shortfall"), 224) or near(c.get("funding_shortfall_m1"), 224),
    )
    run_case(
        "16_ratio_na",
        lambda wb: [],
        {},
        pred=lambda c: c.get("interest_coverage_m1") == "N/A" and c.get("dscr_m1") == "N/A",
    )

    run_case(
        "17_opex_blank_zero_positive",
        lambda wb: [],
        {"pl_m1_opex_ex": 30},
    )
    run_case(
        "17b_opex_zero",
        lambda wb: set_in(ws(wb, "13_OPEX Plan")["H4"], 0) or ["H4=0"],
        {"pl_m1_opex_ex": 0},
    )
    run_case(
        "17c_opex_50",
        lambda wb: set_in(ws(wb, "13_OPEX Plan")["H4"], 50) or ["H4=50"],
        {"pl_m1_opex_ex": 50},
    )

    def mut_feb(wb):
        set_in(ws(wb, "32_Profitability")["B6"], "2026-02")
        return ["analysis month Feb"]

    run_case(
        "20_month2_channel_recon",
        mut_feb,
        {"channel_recon": "PASS", "activity_recon": "PASS", "prof_validation": "OK"},
        pred=lambda c: near(c.get("ch_retail_rev"), 0) and near(c.get("act_m2_rev"), 0),
    )

    def mut_bad_channel(wb):
        set_in(ws(wb, "09_Sales Plan")["E4"], "CH-UNKNOWN")
        return ["unknown channel"]

    run_case(
        "19_invalid_gates_analytics",
        mut_bad_channel,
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

    def mut_tax_lag(wb):
        set_in(ws(wb, "01_Assumptions")["D21"], 0.20)
        set_in(ws(wb, "01_Assumptions")["D25"], 1)
        return ["tax lag1"]

    run_case("freeze_tax_lag", mut_tax_lag, {"pl_m1_tax": 11.20, "bs_m2_cash": 1013.60})
    run_case(
        "freeze_nonrec",
        lambda wb: (set_in(ws(wb, "01_Assumptions")["D23"], 0.13) or set_in(ws(wb, "01_Assumptions")["D24"], 0) or ["nonrec"]),
        {"pl_m1_cogs": 300.74},
    )

    results.append(
        {
            "tag": "99_native_excel",
            "mutated_cells": [],
            "expected": {"native_excel": "manual Excel desktop verification"},
            "actual": {},
            "core": {},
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
        "cm_be_fixture": {
            "vc": EXP_VC,
            "cm": EXP_CM,
            "fixed_base": EXP_FIXED,
            "be": EXP_BE,
            "cm_pct": EXP_CM_PCT,
        },
        "results": results,
    }
    OUT_JSON.write_text(json.dumps(summary, indent=2, default=str))
    Path("/agent/repos/mochi/docs/stage5a-v10-smoke.json").write_text(
        json.dumps(summary, indent=2, default=str)
    )
    store = Path("/cursor/stores/bc-3c8878e9-fc31-40e3-a0a6-f0e1b3d92244/docs/stage5a-v10-smoke.json")
    store.parent.mkdir(parents=True, exist_ok=True)
    store.write_text(json.dumps(summary, indent=2, default=str))
    print(json.dumps({"pass": pass_n, "fail": fail_n, "not_evaluated": ne_n, "all_blocking_pass": fail_n == 0}, indent=2))
    for x in results:
        bad = {k: v for k, v in x["checks"].items() if not v}
        print(x["tag"], x["result"], bad or "all checks ok")
        if x["result"] == "FAIL":
            print("  actual:", {k: x["actual"].get(k) for k in x["expected"]})


if __name__ == "__main__":
    main()
