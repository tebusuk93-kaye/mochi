# Stage 4 v1.1 Acceptance Test Results

**Workbook:** `Atelier_Mochi_Reference_Model_V2_Stage4_v1.1.xlsx`  
**Engine:** formulas 1.3.4 on actual XLSX  
**Smoke:** `reference-model/run_stage4_v11_smoke.py` → `/tmp/stage4_v11_smoke.json`  
**Native Excel:** NOT EVALUATED

## Counts

**19 PASS / 0 FAIL / 1 NOT EVALUATED** — `all_blocking_pass: true`  
Generated UTC: 2026-12-03T05:00:22Z (formulas 1.3.4)

### SKU / channel actuals (Base)

| SKU | Direct |
|---|---:|
| STR | 62 |
| MAT | 30.533333 |
| BOX | 117.888889 |
| TEA | 8.4 |
| SET | 18 |
| **Total** | **236.822222** |

| Channel | Rev | Sold mfg | Pack | Direct |
|---|---:|---:|---:|---:|
| Retail | 194 | 116.933333 | 2 | 118.933333 |
| Wholesale | 180 | 112.888889 | 5 | 117.888889 |

Price-only invariance (STR 5→6): PASS — STR direct stays 62; company rev 394; COGS 288; GP 106.

## §10 case map

| # | Case | Expected |
|---|---|---|
| 1 | Base fixture | rev 374 / COGS 288 / GP 86 / NI 56; cash 876 / 1024.80 / 923.60; READY |
| 2 | SKU direct costs | STR 62 / MAT 30.533333 / BOX 117.888889 / TEA 8.40 / SET 18; Σ 236.822222 |
| 3 | Channel direct | Retail 194 / 116.933333 / pack 2 / 118.933333; Wholesale 180 / 112.888889 / pack 5 / 117.888889 |
| 4 | Company COGS recon | rev 374; direct 236.822222; disposal 41.177778; unalloc FOH 10; COGS 288; GP 86 |
| 5 | Price-only invariance | STR 5→6 → STR rev 120; STR direct 62; company rev 394; COGS 288; GP 106 |
| 6–8 | Activity / new SKU paths | Non-fixture activity profit; no ACT-M1-only zeroing |
| 9–10 | CM / break-even | Fixed vs variable classified; BE documented or N/A |
| 11 | Upside OPEX | OPEX 20; COGS 288; BS0; NI ≈ 66 |
| 12 | Downside OPEX/CAPEX | OPEX 50; COGS 288; BS0; Downside CAPEX/loan excluded from Base |
| 13 | Unknown scenario | REJECT / NOT READY |
| 14 | Scenario comparison | Formula-driven; contamination PASS |
| 15 | Min cash 1100 | Peak shortfall 224; no auto finance |
| 16 | Ratio N/A | Interest coverage N/A (zero denom) |
| 17 | OPEX H4=0 | Expense 0 (explicit zero ≠ missing) |
| 18 | Inactive settlement | Schedule Integrity INVALID; FS NOT READY |
| 19 | Invalid channel | FS NOT READY + profitability/ratios/funding INVALID |
| 20 | Native Excel | NOT EVALUATED |

## Freeze subset

Tax lag M2 cash 1013.60; nonrec COGS 300.74; Base equals fixture with scenario seeds present.
