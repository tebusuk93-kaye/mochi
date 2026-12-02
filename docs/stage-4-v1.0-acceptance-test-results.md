# Stage 4 v1.0 Acceptance Test Results

**Workbook:** `Atelier_Mochi_Reference_Model_V2_Stage4_v1.0.xlsx`  
**Engine:** formulas 1.3.4 on actual XLSX  
**Smoke:** `reference-model/run_stage4_v10_smoke.py` → `docs/stage4-v10-smoke.json`  
**Native Excel:** NOT EVALUATED  
**Counts:** 23 PASS / 0 FAIL / 1 NOT EVALUATED (blocking PASS)

## Baseline freeze actuals

| Month | Cash | AR | BS diff |
|---|---|---|---|
| M1 | 876 | 180 | 0 |
| M2 | 1024.80 | 0 | 0 |
| M3 | 923.60 | 0 | 0 |

## Init A–E actuals

| ID | Case | Result | Key actual |
|---|---|---|---|
| A | Income tax 20% lag 1 | PASS | M1 payable 11.20; M2 paid 11.20; M2 cash **1013.60** |
| B | Purch tax 13% recoverability 0 | PASS | Nonrec 12.74; COGS **300.74** |
| C | TAX-DEMO-13 exclusive | PASS | Output 48.62; gross 422.62; wholesale AR 203.40 |
| C | Tax inclusive | PASS | Output tax > 0; BS0 |
| C | Inactive / negative rate | PASS | NOT READY / INVALID |
| D | OPEX H4=0 | PASS | OPEX excl = 0 (not master 30) |
| D | Residual G4=10 pre-acquis | PASS | Schedule OK; NFA 0 before acquis |
| E | D106 INV-OPEN | PASS | Control = detail sum |

## Stage 4 analytical

| Case | Result |
|---|---|
| Channel revenue recon | PASS |
| Interest coverage N/A (denom 0) | PASS |
| Funding shortfall displayed (min cash 2000) | PASS |
| Upside scenario OPEX 20 isolation | PASS |
| Downside scenario OPEX 50 isolation | PASS |
| Base = fixture with scenario seeds present | PASS |

## Stage 1–3 freeze subset

Opening inventory, AR lag 0, unknown OPEX, neg principal, income tax immediate, multi loan/asset — PASS.

## Native Excel

NOT EVALUATED
