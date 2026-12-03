# Stage 4 v1.1 Completion Gate

**Status:** Delivered — awaiting owner independent approval  
**Workbook:** `Atelier_Mochi_Reference_Model_V2_Stage4_v1.1.xlsx`  
**Prior:** Stage 4 v1.0 (not approved — profitability bridge remediation)  
**Stop:** After Stage 4 v1.1; Stage 5 deferred; no dashboard

## Freeze retained (must PASS)

Base M1: rev 374 / COGS 288 / GP 86 / NI 56; cash 876 / 1024.80 / 923.60.  
Init: income tax lag1 → M2 cash 1013.60; nonrec purch tax → COGS 300.74; tax-incl override + tax treatment; residual OK; open-inv mismatch INVALID.  
Stage4: OPEX-only scenario switch; +$25 activity OPEX path; min cash 1100 → peak shortfall 224 (no auto finance).

## P0 remediation gates

| ID | Gate | Evidence |
|---|---|---|
| P0-1 | Sales COGS bridge (Scenario×Month×Sales×Composition); Forecast UPC; sale pack; no revenue-share | 23 Table D; bridge recon PASS |
| P0-2 | SKU direct STR 62 / MAT 30.533333 / BOX 117.888889 / TEA 8.40 / SET 18; channel Retail/Wholesale; company recon to COGS 288 | 32 Tables B–D |
| P0-3 | Price-only invariance STR 5→6 → rev 394, STR cost 62, COGS 288, GP 106 | smoke 05 |
| P0-4 | CM/break-even distinguish variable vs fixed; N/A if incomplete | 32 Table A |
| P0-5 | Scenario isolation/inheritance; Unknown reject; formula comparison | 35_Scenarios |
| Ratios/Funding | Complete metrics; current/noncurrent; DSCR; shortfall no inject | 33/34 |
| Carry A/B | OPEX H4=0 → 0 expense; inactive settlement INVALID | smoke 17–18 |
| Gate | Invalid FS → profitability/ratios/funding INVALID | smoke 19 |

## Smoke

`reference-model/run_stage4_v11_smoke.py` (formulas 1.3.4). **19 PASS / 0 FAIL / 1 NOT EVALUATED** (native Excel). Blocking PASS.

## Deferred Stage 5

36-month horizon; Tables/capacity; headers/colour; formula simplification; full regression; lender-ready; native Excel evaluation.
