# Stage 2 v1.2 Build Notes

**Workbook:** `Atelier_Mochi_Reference_Model_V2_Stage2_v1.2.xlsx`  
**Builder:** `build_stage2_v12.py`  
**Base Stage 1:** Final_v1.4 (unchanged standard costing sheets)  
**Guide version:** `Stage2_v1.2`  
**Engine smoke:** formulas 1.3.4 → `/tmp/stage2_v12_smoke.json`

## Grain contract implemented

- **Operational Key Register** `15_Operational Keys` (DATA, capacity 15) seeded with Base|2026-01|POOL-M1|PRD-STR/MAT/TEA and Base|2026-02|POOL-M2|PRD-STR/MAT/TEA.
- `17_Quantity Calc` Table B reconciles **once per operational key** (SUMIFS production + demand by Month+Pool+Product). Split PP 60→30+30 stays one key.
- `22_UPC Calc` Table E / `23_COGS Calc` Table A: **one row per operational key** (DM/DL/pack/OH once).

## Critical fixes

| ID | Fix |
|---|---|
| A | Operational grain; demand-without-production feasibility FAIL; validated blank when NOT READY |
| B | WA issue rate = AvailableValue/AvailableQty; Opening Qty+Value; M2 opening = M1 closing |
| C | Total COGS = sold + disposal + unalloc FOH + **unabsorbed** + sale pack → zero-output **170** |
| D | OH by Scenario×Month×Cost Pool (not per supply pool) |
| E | Shift Plan: Session ID, wage/burden overrides, Classification; payroll alloc+unalloc identity |
| F | Channel Price LookupKey / Applicable / FromYM–ToYM helpers; sales-month dating |
| G | `23` Table C monthly schedule for M1 and M2 |
| H | Coverage: demand keys vs register; composition >4 FAIL; capacity overflow FAIL |

## Smoke (all PASS)

1. Baseline 374 / 281 / 288 / 86  
2. Split STR 60→30+30 → COGS ~288  
3. Zero M1 prod+sales → COGS ~170, payroll 110  
4. M2 STR sale qty1 no production → feasibility FAIL, validated blank  
5. Opening MAT-FRUIT 60+60 with purchases 60 → WA issue rate 0.8  
6. Burden 10% → payroll 121 / COGS 299  

## Known gaps

- Recipe/pack explosion still attributes Fixture A consumption to M1 (M2 consume=0); month-filtered explosion for simultaneous multi-month production is not fully generalized.
- Shared-session labour allocates by direct Physical Product for the DEMO fixture; multi-product session share driver is stubbed (session ID present; identity holds).
- Manufacturing depreciation remains explicitly 0; Stage 3 not included.
- Microsoft Excel native recalc: NOT EVALUATED in this smoke pass.
