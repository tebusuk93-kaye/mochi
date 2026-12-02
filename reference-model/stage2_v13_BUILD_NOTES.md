# Stage 2 v1.3 Build Notes

**Workbook:** `Atelier_Mochi_Reference_Model_V2_Stage2_v1.3.xlsx`  
**Builder:** `build_stage2_v13.py` (extends `build_stage2_v12.py`)  
**Base Stage 1:** Final_v1.4 (unchanged standard costing sheets)  
**Guide version:** `Stage2_v1.3`  
**Engine smoke:** formulas 1.3.4 → `/tmp/stage2_v13_smoke.json` (17/17 PASS)

## SHA / size

- SHA-256: `1d637d997f01fa13022b2acd5667b83f07a5cfe927cf064afc37a192c4c0c8f6`
- Size: 244595 bytes
- Generated (UTC): 2026-12-02T14:05:25Z

## P0 root-cause fixes

| ID | Root cause (v1.2) | v1.3 fix |
|---|---|---|
| P0-1 | Table G keyed Product+Month; UPC SUMIFS again → cross-pool 4× DL; pack by product total repeated per pool | Table G one row per OpKey; DL = product-month payroll × OpKey gross share; UPC DL XLOOKUP OpKey; pack = OpKey sellable × month unit pack rate |
| P0-2 | Recipe/pack gross without month; M2 consume hardcoded 0 | Explosion × Month; inventory consume SUMIFS by month; WA issue per month; purchase override / Material\|Month / MUC |
| P0-3 | M2 draft/sale pack hardcoded 0; M1-only headline bleed | Identical monthly schedule for 2026-01/02/03; month-filtered revenue/pack/COGS |
| P0-4 | Blank product + session → Allocated without product grain, Unallocated=0 → cost omitted | SessionOnly flag; allocate by month gross or Unallocated=full; INVALID if session w/o driver; identity holds |
| P0-5 | Invalid sales left READY with partial validated; brittle SUMPRODUCT #VALUE! | Comprehensive readiness on 36; validated blank unless OK; Register Hit / ParentSKU Count / Dup Count helpers |

## Capacities

Sales 20, Prod/Shift/OpKeys 15, Purchases 25, Expansion 80, Months 3, Recipe explosion 120, Pack explosion 45.

## Smoke

All §9 tests PASS including freeze cases, cross-pool, monthly consume, shared-session, readiness negatives, wage/price overrides, tax-exclusive zero rate.

## Known gaps

- Native Microsoft Excel recalc not evaluated in smoke.
- Mfg depreciation explicitly zero until Stage 3.
- Price-book month keys use FromYM primary; non-FromYM months without override use MUC fallback.
