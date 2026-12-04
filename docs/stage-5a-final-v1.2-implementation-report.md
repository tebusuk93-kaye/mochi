# Stage 5A Final v1.2 Implementation Report

## Problem (v1.1)

`35S` comparison COGS depended on Active-scoped UPC/DL. Mutation `11_Shift Plan!F7` 3→4 (+$20 Upside mfg payroll):

| Active | Comparison COGS (wrong) |
|---|---|
| Base | all 288 (Upside increase invisible) |
| Upside | all 308 (Base/Downside contaminated) |

Selected-scenario P&L correctly showed Upside COGS 308 — defect was comparison architecture.

## Fix (v1.2)

1. **Independent instances** — `35S_Scenario Engine` emits Base/Upside/Downside blocks with hardcoded Scenario ID (never `01!D5`).
2. **Payroll_S** — `11_Shift Plan` hours × LAB-PROD wage; no `20_DL` Active path.
3. **NonDL** — UPC cols H/J/K/L only (excludes DL) + unalloc FOH + sale pack.
4. **COGS_S = NonDL + Payroll_S** — Active DL never enters comparison.
5. **Schedule retrievals** — non-mfg dep, interest, fees, CAPEX acq, financing draws from plans (no hardcoded 0).
6. **Feb SKU** — month-filtered bridge direct; D39 FAIL → Profitability Validation INVALID.
7. **Active presentation** — `29–31` unchanged; `35` retrieves instances only.

## Verification highlights

- F7→4 under Base/Upside/Downside Active: simultaneous Rev 374/374/374, COGS 288/308/288, NI 56/46/36.
- Feb Comparison Month: Base NI −101.20 (dep 10, int 1.2).
- Feb analysis SKU recon PASS / ProfVal OK.
- Baseline freeze retained.

## Artifacts

- Workbook: `reference-model/Atelier_Mochi_Reference_Model_V2_Stage5A_Final_v1.2.xlsx`
- Builder: `build_stage5a_final_v12.py` + `stage5a_final_v12_{fs,analysis}.py`
- Smoke: `run_stage5a_final_v12_smoke.py`
- Approach: `docs/stage-5a-final-v1.2-approach.md`
