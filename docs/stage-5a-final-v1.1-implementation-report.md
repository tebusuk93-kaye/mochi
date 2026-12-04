# Stage 5A Final v1.1 Implementation Report

**Deliverable:** `reference-model/Atelier_Mochi_Reference_Model_V2_Stage5A_Final_v1.1.xlsx`  
**Builders:** `build_stage5a_final_v11.py`, `stage5a_final_v11_fs.py`, `stage5a_final_v11_analysis.py`  
**Smoke:** `run_stage5a_final_v11_smoke.py` (formulas 1.3.4 on actual XLSX)  
**Approach:** `docs/stage-5a-final-v1.1-approach.md`  
**Branch:** `cursor/stage5a-final-v11-34e2`

## P0 — Independent scenario calculation

- `18_Revenue Calc` Comparison Line Revenue / Validation — always-on for Active sales rows (not gated by `01!D5`).
- `23_COGS` bridge OpKey inheritance keyed by **sales-line scenario**; Comparison Status OK independent of Active; company Validation remains Active-scoped.
- `35S_Scenario Engine` — formula-generated Base/Upside/Downside blocks (hardcoded Scenario ID). Full M1 P&L stack to NI (not Rev−COGS−OPEX shortcut).
- `35_Scenarios` retrieves completed 35S results only. Changing Active must not change comparison K–N.

## P1 — Source-based cost behaviour

- Fixed payroll from `20_DL Calc` source mfg loaded payroll (shifts), not UPC allocation residue.
- Fixed FOH = period alloc + unalloc; unalloc recognized once; unalloc kept off channel/activity rows.
- CM − fixed − non-mfg depr reconciles to OP (validation flag).
- Zero Base prod+sales: COGS 170, pay 110, FOH 60, OPEX 30, fixed 200, OP −200.

## Other

- SKU/channel/activity Analysis-Month scoped.
- DSCR = (CFO + Interest) / (Principal + Interest); Debt Maturity Completeness = INCOMPLETE until 5B.
- Guide does not claim maturity/DSCR complete.

## Deferred

5B horizon/maturity; 5C polish; native Excel; dashboard; full scenario-dimensional inventory when ops grains diverge beyond inheritance.
