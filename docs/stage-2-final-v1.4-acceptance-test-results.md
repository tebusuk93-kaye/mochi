# Stage 2 Final v1.4 — Acceptance Test Results

**Workbook:** `Atelier_Mochi_Reference_Model_V2_Stage2_Final_v1.4.xlsx`  
**Engine:** formulas 1.3.4 (ExcelModel recalculation of actual XLSX)  
**Smoke script:** `reference-model/run_stage2_final_v14_smoke.py`  
**Raw JSON:** `docs/stage2-final-v14-smoke.json`

## Artifact

| Field | Value |
|---|---|
| SHA-256 | `e5976d6ab696ee9016f4253c539f90173ac38f5e5431850eac3d09563e559744` |
| Size | 253702 bytes |
| Timestamp (UTC) | 2026-12-02T15:48:11Z |

## Summary

| Result | Count |
|---|---|
| PASS | 16 |
| FAIL | 0 |
| NOT EVALUATED | 1 (native Excel desktop) |

## Cases

| # | Case | Expected | Result |
|---|---|---|---|
| 1 | Baseline readiness | Ready; validated rev 374; COGS 288; GP 86; incurred 281; src recon PASS | PASS |
| 2 | M2/M3 COGS | 60 / 60 (FOH-only) | PASS |
| 3 | Same-pool split | COGS 288 invariant | PASS |
| 4 | Cross-pool split | COGS 288; STR DL 60; pack 5.4 | PASS |
| 5 | WA opening fruit | issue 0.80; consume/close $48; COGS 300 | PASS |
| 6 | M2 +10 STR prod | M1 fruit consume 60; M2 consume 10 | PASS |
| 7 | M2 +9 STR sales | M2 draft 45; M1 draft 374 | PASS |
| 8 | Missing M2 purchases | SHORTAGE; NOT READY | PASS |
| 9 | Blank product shift | payroll 110; identity PASS; COGS 288 | PASS |
| 10 | Unequal purchases | receipt 42; issue 0.70; consume 42; COGS 294 | PASS |
| 11 | Two distinct sessions | STR 60 / MAT 40 / TEA 10 (not month-wide mix) | PASS |
| 12 | Missing OpKey | demand cov FAIL; NOT READY | PASS |
| 13 | Composition overflow | Overall INVALID; NOT READY | PASS |
| 14 | Zero-output | COGS/incurred 170; payroll 110 | PASS |
| 15 | Nonzero M1+M2 fixture | M1 draft 374/COGS 288; M2 draft 50; fruit M2 receipt $16; payroll 150 | PASS |
| 16 | Native Excel | Desktop Excel | NOT EVALUATED |
| 17 | Invalid sales channel | NOT READY; validated blank | PASS |

## M1+M2 operating fixture expecteds (case 15)

Independent of allocated-path alone:

- Keep M1 baseline plans; add M2 production gross 20 STR (yield 90% → 18 sellable), sell 10 SKU-STR @ $5 → M2 draft **50**
- M2 MAT-FRUIT purchase 20 @ override **0.80** → receipt value **16**; M2 fruit consume **20**; M1 fruit consume stays **60**
- M2 shift 2.0 hrs → +$40 payroll; total payroll **150**; identity PASS
- M1 COGS remains **288**; M2 COGS **> 60** (FOH + operating costs)
