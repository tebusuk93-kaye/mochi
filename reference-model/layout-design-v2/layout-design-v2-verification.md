# Layout Prototype v2 - Verification Report

Executed with LibreOffice 24.2.7.2 headless (recalculation + conversion) and openpyxl; **Microsoft Excel itself was NOT available (Excel: NE)**. LibreOffice 24.2 has no XLOOKUP, so v2 uses INDEX/MATCH (mechanical swap to XLOOKUP for the V2 engine). Script: `reference-model/verify_layout_prototype_v2.py` (mutation tests rebuild copies of the workbook, recalculate in LibreOffice and read the results).

Result: 19/19 PASS

| Check | Status | Detail |
|---|---|---|
| S1 required sheets present in order | PASS | ['Start Here', 'ID Dictionary', 'Lists', 'Ingredients Master', 'Material Unit Cost', 'Recipe Register', 'Recipe Composition', 'Recipe Cost', 'Product and SKU Master', 'Trading and Events Master', 'Cos |
| S2 Excel Tables have unique non-empty headers | PASS | 30 tables; problems=[] |
| S3 no merged cells inside any table | PASS | [] |
| S4 Data Validation rules present | PASS | 88 rules (60 dropdown lists) |
| S5 no INDIRECT/OFFSET/XLOOKUP/dynamic-array functions | PASS | 2420 formulas; [] |
| C1 colour audit: constants blue, formulas green/black, green = retrieval only | PASS | blue constants=164, green formulas=1289, black formulas=1131; violations=[] |
| R1 LibreOffice recalculation: no #-errors or Err: values anywhere | PASS | [] |
| R2 no unresolved lookups (NOT FOUND) | PASS | [] |
| D1 every example dropdown value is a member of its dropdown source | PASS | 335 values checked; failures=[] |
| E1 recalculated values match independent Python computation | PASS | 19 figures; mismatches=[] |
| E2 missing price != confirmed zero | PASS | MAT-008=MISSING PRICE; MAT-007=CONFIRMED ZERO |
| E3 effective-dated selection: old price record not used | PASS | MAT-001 uses PRC-001 not PRC-001-OLD |
| E4 company COGS reconciliation reads OK | PASS | OK |
| M1 reporting month switched to Feb 2026 recalculates without errors | PASS | errors=[] total COGS=386.812666666667 strawberry gross=30 |
| M2 missing price on used material propagates: MISSING PRICE > recipe INVALID > UPC INVALID > COGS NOT READY | PASS | status=MISSING PRICE recipe=INVALID upc=INVALID cogs=NOT READY |
| M3 approved > requested flagged | PASS | APPROVED > REQUESTED |
| M4 SKU composition (not a hardcoded x4) drives sold quantity | PASS | strawberry sold = 54 (expect 54) |
| M5 sold above sellable is flagged as shortage and blocks COGS readiness | PASS | t1 validation=SHORTAGE: SOLD > SELLABLE; cogs=NOT READY |
| M6 supply pool auto-retrieved when unique, requires selection when ambiguous | PASS | auto=POOL-001; with pick=OK; pick removed=SELECT POOL |

## Not verified (honest limits)

- Opening the file in desktop Excel (Table/validation rendering, conditional-format display) - NE; recommended owner check: open, change Start Here reporting month, try a dropdown on Sales Plan and Recipe Composition.
- Dropdown lists contain trailing blank spare rows by design.
- Data Validation behaviour on typed entry (rejection pop-ups) was verified structurally (rules present, correct sources, all example values are members), not interactively.
- Capacities are prototype-only (12 materials, 14 price records, 8 recipes, 20 composition lines, 6 products, 6 SKUs, 15 sales lines, 10 production lines).
