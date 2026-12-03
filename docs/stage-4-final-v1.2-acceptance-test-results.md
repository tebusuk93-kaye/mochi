# Stage 4 Final v1.2 Acceptance Test Results

**Workbook:** `Atelier_Mochi_Reference_Model_V2_Stage4_Final_v1.2.xlsx`  
**Engine:** formulas 1.3.4 on actual exported XLSX  
**Smoke:** `reference-model/run_stage4_final_v12_smoke.py` → `/tmp/stage4_final_v12_smoke.json`  
**Native Excel:** NOT EVALUATED

## Counts

**22 PASS / 0 FAIL / 1 NOT EVALUATED** — `all_blocking_pass: true`  
Generated UTC: 2026-12-03T19:31:52Z (formulas 1.3.4). Detail: `docs/stage4-final-v12-smoke.json`.

### Base fixture (must hold)

| Metric | Expected | Result |
|---|---:|---|
| Revenue / COGS / GP / NI | 374 / 288 / 86 / 56 | evaluated on XLSX |
| Cash M1/M2/M3 | 876 / 1024.80 / 923.60 | evaluated on XLSX |
| SKU directs | STR 62 … Σ 236.822222 | evaluated on XLSX |
| Price-only STR 5→6 | cost 62; rev 394; COGS 288; GP 106 | evaluated on XLSX |

### Final v1.2 P0 cases

| Case | Expected |
|---|---|
| 09 CM/BE | var mfg 187.6; CM 179.4; fixed base 90; BE ≈187.625 |
| 11 Upside | OPEX 20; COGS 288; bridge recon PASS; NI≈66 |
| 12 Downside | OPEX 50; COGS 288; bridge recon PASS |
| 14 Comparison | formula drivers; M1 CAPEX filter PASS; Upside OPEX 20; Downside 50; simultaneous INCOMPLETE |
| 17/17b/17c OPEX | 0 / blank→30 / 45 |
| 16 Ratios | Interest Coverage N/A; DSCR N/A (zero denom) |

## Freeze subset

Tax lag M2 cash 1013.60; nonrec COGS 300.74; Base equals fixture with scenario seeds present.
