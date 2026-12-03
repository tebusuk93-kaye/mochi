# Stage 3 Final v1.2 Acceptance Test Results

**Workbook:** `Atelier_Mochi_Reference_Model_V2_Stage3_Final_v1.2.xlsx`  
**Engine:** formulas 1.3.4 on actual XLSX  
**Smoke:** `reference-model/run_stage3_final_v12_smoke.py` → `docs/stage3-final-v12-smoke.json`  
**Native Excel:** NOT EVALUATED  
**Counts:** 29 PASS / 0 FAIL / 1 NOT EVALUATED (blocking PASS)

## Baseline actuals (formulas 1.3.4)

| Month | Cash | AR | BS diff |
|---|---|---|---|
| M1 | 876 | 180 | 0 |
| M2 | 1024.80 | 0 | 0 |
| M3 | 923.60 | 0 | 0 |

## Freeze baselines (v1.1 mutations)

| Case | Result |
|---|---|
| OPEX H4 $50 | PASS |
| Selling reclass (COGS 228 / OPEX 90 / NI 56) | PASS |
| CAPEX life 1 (M2 dep 60, M3 0) | PASS |
| Inactive CAPEX | PASS |
| Jan acquis / Feb in-service | PASS |
| 100% mfg use (M2 COGS 70, cash preserved) | PASS |
| Inactive loan | PASS |
| Fee $12 once | PASS |
| Excess principal detected | PASS |
| Opening AR+equity on BS | PASS |
| Sparse overflow | PASS |

## §7 smoke battery

| # | Case | Result |
|---|---|---|
| 1 | Baseline 3-month exact AR/cash | PASS |
| 2 | AR lag 0 | PASS |
| 3 | AR lag 1 (baseline) | PASS |
| 4 | AR lag 2 + beyond horizon | PASS |
| 4c | AP lag 1 | PASS |
| 5 | Opening inventory (COGS 300, cash 876, BS0) | PASS |
| 6–7 | Multi loan/asset with openings | PASS |
| 8 | Zero OPEX override | PASS |
| 9 | Unknown OPEX ID | PASS |
| 10 | Residual before acquisition | PASS |
| 11 | Negative principal rejected | PASS |
| 12 | Sales tax 13% gross AR / BS0 | PASS |
| 13 | Recoverable purchase tax | PASS |
| 14 | Income tax on EBT (11.20) | PASS |
| 15 | Monthly/overall readiness under invalids | PASS |
| 16 | Full 3-statement recon | PASS |
| 17 | Native Excel | NOT EVALUATED |
