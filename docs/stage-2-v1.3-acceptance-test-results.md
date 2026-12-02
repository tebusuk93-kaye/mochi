# Stage 2 v1.3 — Acceptance Test Results

**Engine:** formulas 1.3.4 (ExcelModel recalculation of actual XLSX)  
**Workbook:** `reference-model/Atelier_Mochi_Reference_Model_V2_Stage2_v1.3.xlsx`  
**SHA-256:** `1d637d997f01fa13022b2acd5667b83f07a5cfe927cf064afc37a192c4c0c8f6`  
**Size:** 244595 bytes  
**Generated (UTC):** 2026-12-02T14:05:25Z  
**Smoke:** `reference-model/run_stage2_v13_smoke.py` → `/tmp/stage2_v13_smoke.json`  

## Summary

| PASS | FAIL | NOT EVALUATED |
|---:|---:|---:|
| 17 | 0 | 0 |

## §9 release-blocking results

| # | Test | Mutated cells | Expected | Actual | Recon | Result | Engine |
|---|---|---|---|---|---|---|---|
| 1 | M1 baseline 374/288 | (none) | Rev 374, Incurred 281, COGS 288, GP 86 | match | formulas recalc | PASS | 1.3.4 |
| 2 | M2 baseline COGS 60 | (none) | M2 Total COGS 60 | 60 | formulas recalc | PASS | 1.3.4 |
| 3 | Same-pool split | PP F4=30; PP-004 30 STR POOL-M1 | COGS 288; incurred 281 | match | formulas recalc | PASS | 1.3.4 |
| 4 | Cross-pool split | PP 30+30 pools; OK-008; move SP-001 to POOL-M2 | COGS 288; STR DL 60; prod pack 5.40 | match | formulas recalc | PASS | 1.3.4 |
| 5 | WA opening fruit | Opening qty/value 60/60 | issue 0.80; close value 48; COGS 300 | match | formulas recalc | PASS | 1.3.4 |
| 6 | M2 prod → M2 consume | PP-M2-STR gross 10 + M2 purchases | M1 fruit consume 60; M2 consume 10 | match | formulas recalc | PASS | 1.3.4 |
| 7 | Nonzero M2 ops fixture | M2 sale qty5 + shift + prod/purch | M2 draft>0 and COGS>60 | match | formulas recalc | PASS | 1.3.4 |
| 8 | Third month coverage | (none; OK-007/POOL-M3 seeded) | M3 COGS 60 (FOH) | 60 | formulas recalc | PASS | 1.3.4 |
| 9 | Shared-session | SH-001 product blank; session SES-SHARED | payroll 110; identity PASS; incurred 281 | match | formulas recalc | PASS | 1.3.4 |
| 10 | Zero-output 170 | zero M1 prod+sales | payroll 110; COGS/incurred 170 | match | formulas recalc | PASS | 1.3.4 |
| 11 | Invalid sales channel | CH-DOES-NOT-EXIST on SP-001 | NOT READY; validated blank | match | formulas recalc | PASS | 1.3.4 |
| 12 | Demand without OpKey | SP-NOKEY POOL-NEW | demand cov FAIL; NOT READY | match | formulas recalc | PASS | 1.3.4 |
| 13 | Duplicate OpKey | OK-DUP same composite as OK-001 | dup FAIL; NOT READY | match | formulas recalc | PASS | 1.3.4 |
| 14 | Wage override | Shift J4=22 | payroll 116 | 116 | formulas recalc | PASS | 1.3.4 |
| 15 | Purchase price override | PU-004 G=0.99 | fruit issue rate >0.9 | match | formulas recalc | PASS | 1.3.4 |
| 16 | Tax basis exclusive 0 | (none) | draft net revenue 374 | 374 | formulas recalc | PASS | 1.3.4 |
| 17 | Sale w/o production | SP-006 M2 sale, OpKey exists | feasibility FAIL; validated blank; NOT READY | match | formulas recalc | PASS | 1.3.4 |

## Nonzero M2 fixture (test 7)

Minimal operating month: PP-M2-STR gross 10 @ yield 0.90 in POOL-M2; purchases for skin/fill/fruit/wrap; SP-M2-001 SKU-STR approved qty 5; SH-M2-001 1 paid hour on PRD-STR. Expect M2 draft revenue > 0 and Total COGS > baseline FOH-only 60.

## Remaining limitations

- Manufacturing depreciation remains explicitly 0 (Stage 2 scope).
- Microsoft Excel native recalc: NOT EVALUATED in this pass (formulas 1.3.4 only).
- Price-book Material\|Month XLOOKUP keys seeded from FromYM; months beyond FromYM without override fall back to MUC (DEMO prices equal MUC).
- Stage 3 / dashboard: not started.

**Status:** Ready for owner independent review of v1.3. Do not treat as approved until owner confirmation.
