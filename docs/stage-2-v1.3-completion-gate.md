# Stage 2 v1.3 — Completion Gate (Owner Requirements Summary)

**Status:** Binding Stage 2 remediation of Stage2_v1.2 grain failures  
**Deliverable:** `Atelier_Mochi_Reference_Model_V2_Stage2_v1.3.xlsx`  
**Builder:** `reference-model/build_stage2_v13.py`  
**Stage 1:** Frozen Final v1.4 — not redesigned  
**Stop:** Before Stage 3 / dashboard  

## Freeze (must still PASS)

| Case | Expectation |
|---|---|
| M1 baseline | Rev 374, Incurred 281, COGS 288, GP 86 |
| Same-pool STR 60→30+30 | COGS 288 |
| WA opening MAT-FRUIT 60 qty/$60 + purch 60@$0.60 | issue 0.80, consume/close $48, COGS 300 |
| Zero M1 prod+sales (payroll 110 + FOH 60) | COGS 170 |
| Sale without production when OpKey exists | feasibility FAIL |

## P0 remediations delivered

1. **Cross-pool duplication** — Shift payroll allocated once to OpKeys by product×month gross share; Table G keyed by OpKey (incl. pool); UPC DL via OpKey XLOOKUP; production pack at OpKey sellable grain.
2. **Monthly inventory** — Recipe/pack explosion × Forecast Month; consume month-filtered; WA issue per month; purchase override / Material\|Month price key / MUC fallback.
3. **Generic monthly schedule** — Identical formulas for 2026-01/02/03; M2 baseline COGS 60; M3 FOH coverage.
4. **Shared-session payroll** — Blank product + session allocates by month gross; else unallocated; incomplete session → INVALID; identity incurred = allocated + unallocated.
5. **Forecast readiness** — Invalid sales, missing/duplicate OpKeys, shortages, incomplete payroll, composition overflow → NOT READY; validated revenue blank; COUNTIFS/helper checks replace brittle SUMPRODUCT patterns.

## Modeling constraints preserved

DATA/CALC/OUTPUT; green link / black calc / blue input; XLOOKUP/SUMIFS/COUNTIFS preferred; no plugs; no Stage 3.

Authoritative detail: `docs/stage-2-v1.3-table-grain-register.md`, `reference-model/stage2_v13_BUILD_NOTES.md`.
