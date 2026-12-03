# Stage 4 Final v1.2 Completion Gate

**Status:** Delivered — awaiting owner independent approval  
**Workbook:** `Atelier_Mochi_Reference_Model_V2_Stage4_Final_v1.2.xlsx`  
**Prior:** Stage 4 v1.1 (profitability bridge; residual P0s remediating here)  
**Stop:** After Stage 4 Final v1.2; Stage 5 deferred; no dashboard; do not merge to main

## Freeze retained (must PASS)

Base M1: rev 374 / COGS 288 / GP 86 / NI 56; cash 876 / 1024.80 / 923.60.  
SKU directs: STR 62 / MAT 30.533333 / BOX 117.888889 / TEA 8.40 / SET 18; Σ 236.822222.  
Price-only: STR $5→$6 → STR direct 62; rev 394; COGS 288; GP 106.  
Init: income tax lag1 → M2 cash 1013.60; nonrec purch tax → COGS 300.74.

## P0 remediation gates (Final v1.2)

| ID | Gate | Evidence |
|---|---|---|
| P0-1 | Scenario-aware COGS bridge OpKey (23 Table D col L uses effective OpKey scenario); missing costs INVALID; COGS recon FAIL → Profitability INVALID | bridge + smoke 01/11/12 |
| P0-2 | CM excludes allocated FOH from variable; fixed base = period FOH + fixed OPEX; BE N/A if CM≤0 | 32 Table A; smoke 09 |
| P0-3 | Formula Base/Upside/Downside comparison; M1 CAPEX/financing month filter; no plugs; simultaneous FS noted INCOMPLETE | 35_Scenarios; smoke 14 |
| P0-4 | Analysis Month selector (no fixture-only hardcodes in channel analytics); DSCR/WC/liquidity; N/A undefined | 32/33/34 |
| P0-5 | OPEX H4 numeric 0 ≠ blank; ISNUMBER override retrieval; blank/zero/positive tests | 24_OPEX Calc; smoke 17/17b/17c |
| Carry | Inactive settlement INVALID; Unknown scenario REJECT; analytics gated on FS | smoke 13/18/19 |

## Smoke

`reference-model/run_stage4_final_v12_smoke.py` (formulas 1.3.4) on the actual exported XLSX.  
**22 PASS / 0 FAIL / 1 NOT EVALUATED** (native Excel). Blocking PASS.

## Deferred Stage 5

36-month horizon; Tables/capacity; headers/colour; formula simplification; full regression; lender-ready; native Excel evaluation.
