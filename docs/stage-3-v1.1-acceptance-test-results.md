# Stage 3 v1.1 Acceptance Test Results

**Workbook:** `Atelier_Mochi_Reference_Model_V2_Stage3_v1.1.xlsx`  
**Engine:** formulas 1.3.4 on actual XLSX  
**Smoke:** `reference-model/run_stage3_v11_smoke.py` → `docs/stage3-v11-smoke.json`  
**Native Excel:** NOT EVALUATED

## Freeze baselines

| Case | Expected | Result |
|---|---|---|
| Stage 2 freeze (rev 374 / COGS 288 / GP 86 / READY / recon) | match | PASS |
| Fixture A M1 FS | 374/288/86/56/AR180/cash876/assets1056 | PASS |
| Fixture A M2 FS | NI−101.20 CFO88.80 CFI−60 CFF120 cash1024.80 NFA50 Debt120 Equity954.80 | PASS |
| Fixture A M3 FS | NI−101.20 debt110 cash923.60 NFA40 assets963.60 BS0 | PASS |
| Mixed session COGS 288 | 288 | PASS |
| Multi-session +$20 → 308 | 308 | PASS |
| Unused inventory purchase | COGS 288 unchanged | PASS |
| OPEX master 30→50 | M1 OPEX 50 | PASS |

## §11 mutations (feasible)

| # | Case | Result |
|---|---|---|
| 1 | OPEX Plan H4 override $50 | PASS |
| 2 | Event/Additional OPEX +20 | PASS |
| 3 | Payroll reclass Selling → OPEX | PASS |
| 4 | CAPEX life 1 mo (M2 dep 60, M3 0) | PASS |
| 5 | Inactive asset | PASS |
| 6 | Acquisition ≠ in-service | PASS |
| 7 | 100% mfg dep (COGS 70, NI −101.20, cash 1024.80) | PASS |
| 8 | Mixed use 50/50 | PASS |
| 9 | Settlement lag 2 | PASS |
| 10 | AR beyond horizon (lag 3) | PASS |
| 11 | AP credit lag | PASS |
| 12 | Opening AR+100 / Equity+100 | PASS |
| 13 | Opening debt + RE (balanced) | PASS |
| 14 | Inactive loan | PASS |
| 15 | Financing fee $12 | PASS |
| 16 | Invalid repayment 150 → not READY | PASS |
| 17 | Nonzero sales tax | PASS |
| 18 | Sparse sales row 24 overflow | PASS |
| 19 | 3-statement recon | PASS |
| — | Native Excel | NOT EVALUATED |

See `docs/stage3-v11-smoke.json` for raw actuals.
