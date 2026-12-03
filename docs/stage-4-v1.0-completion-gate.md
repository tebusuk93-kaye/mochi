# Stage 4 v1.0 Completion Gate

**Status:** Delivered — awaiting owner independent approval  
**Workbook:** `Atelier_Mochi_Reference_Model_V2_Stage4_v1.0.xlsx`  
**Prior freeze:** Stage 3 Final v1.2 (conditionally approved)  
**Stop:** After Stage 4; Stage 5 deferred; no dashboard

## Freeze retained (must PASS)

Fixture A M1–M3 FS: cash 876 / 1024.80 / 923.60; AR 180 / 0 / 0; BS0.  
AR/AP lags 0/1/2/4 + beyond horizon. Opening fruit → COGS 300 NI 44 cash 876.  
Tax-excl 13% / inclusive / income tax 20% immediate. Unknown OPEX + neg principal invalidate. Positive OPEX override works.

## Stage 4 initialization (A–E) — required before analysis

| ID | Gate | Actual (formulas 1.3.4) |
|---|---|---|
| A | Income tax lag 1 → M2 cash 1013.60 | PASS |
| B | Nonrecoverable purch tax → COGS 300.74 | PASS |
| C | Tax Treatment / basis override / inactive / neg | PASS |
| D | OPEX H4=0; residual pre-acquis not INVALID | PASS |
| E | D106 genuine detail recon; multi loan/asset | PASS |

## Stage 4 analytical scope

32_Profitability · 33_Financial Ratios · 34_Funding Analysis · 35_Scenarios  
One FS engine; shortfall displayed (no auto inject); ratio N/A on bad denom; scenario isolation.

## Smoke

`reference-model/run_stage4_v10_smoke.py` → 23 PASS / 0 FAIL / 1 NOT EVALUATED (native Excel)

## Deferred Stage 5

36-month horizon; Tables/capacity; headers/colour; formula simplification; full regression; lender-ready; native Excel evaluation.
