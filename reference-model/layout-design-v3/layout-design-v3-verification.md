# Atelier Mochi Layout Prototype v3 - Verification

Workbook: `Atelier_Mochi_Layout_Prototype_v3.xlsx`, SHA-256 `db6b07e8f4befbeb96e5cfac31613f20cd904c98dd46884ee929f5c9995a4e16`.

Engine: LibreOffice 24.2.7.2 headless recalculation. **Microsoft Excel was not available: Excel behaviour is NE (not executed).** Anything not listed below was not executed.

Result: **40/40 checks PASS** (`verify_layout_prototype_v3.py`).

## How multiple logical tables are detected

The verifier does not trust native Table objects. For every sheet in `workbook.worksheets` (visible, hidden and very-hidden alike) it:
1. collects every populated cell, plus the area of native Tables and merged ranges;
2. removes the title/notes block (the contiguous run of rows at the top of the sheet that each hold a single italic or title-font text constant, ended by the first blank row);
3. clusters what remains by 8-neighbour connectivity (any blank row or column separates two clusters);
4. requires exactly ONE cluster, exactly ONE native Table, that the Table lies inside and ends where the cluster ends (no cells outside the Table), and no header-styled row embedded in the table body (catches stacked tables with no gap).

The scanner itself is tested: it must reject the v2 workbook (15 of 15 v2 sheets that stack tables or carry helper blocks are reported) and seven synthetic violations injected into a copy of v3 (stacked block below a table, block beside a table, hidden sheet with two blocks, very-hidden sheet with two blocks, second native Table, note-like helper block below a table, header row abutting inside the body). It must also report zero violations on the unmodified v3 workbook.

## Results

| Check | Status | Detail |
|---|---|---|
| S1 required sheets present, in order | PASS | 41 sheets |
| S2 every owner-required split exists as its own sheet | PASS | 33 required sheets; missing=[] |
| T1 ONE SHEET ONE TABLE: every sheet (hidden included) has exactly one populated region | PASS | 41 sheets scanned, hidden=[]; violations=[] |
| T2 exactly one native Excel Table per sheet, covering the single logical region | PASS |  |
| T3 native Table lies inside, and ends where, the logical region (no cells beyond the table) | PASS | [] |
| T4 no hidden rows or columns | PASS | [] |
| S3 Excel Tables have unique non-empty headers; no merged cells inside a table body | PASS | 41 tables; problems=[], merged=[] |
| S4 table names unique | PASS | 41 tables |
| S5 Data Validation rules present | PASS | 88 rules (60 dropdown lists) |
| S6 no INDIRECT/OFFSET/XLOOKUP/dynamic-array functions | PASS | 2489 formulas; [] |
| S7 tab colour matches worksheet class | PASS | [] |
| S8 control named ranges defined and point at Assumptions | PASS | {'Ctl_Scenario': "'Assumptions'!$D$11", 'Ctl_AsOf': "'Assumptions'!$D$12", 'Ctl_Start': "'Assumptions'!$D$13", 'Ctl_RepMonth': "'Assumptions'!$D$14", 'Ctl_RepKey': "'Assumptions'!$D$15"} |
| S9 every cross-sheet reference points to an existing v3 sheet (no stale v2 sheet names) | PASS | [] |
| N1 Navigation lists every worksheet exactly once | PASS | 41 rows vs 41 sheets |
| N2 register complete: class, table name, purpose, granularity, primary key, logical-table count (=scanned), working hyperlink | PASS | [] |
| N3 every sheet has a back-link in B4 (Navigation, or Start Here for Navigation) | PASS | [] |
| N4 register upstream dependencies equal dependencies re-derived from formulas, Ctl_ names and dropdown sources | PASS | [] |
| N5 ID Dictionary names the v3 owning sheets | PASS | 30 v3 sheets referenced |
| C1 colour audit: constants blue, formulas green/black, green = retrieval only | PASS | blue constants=170, green formulas=1425, black formulas=1064; violations=[] |
| R1 LibreOffice recalculation: no #-errors or Err: values anywhere | PASS | [] |
| R2 no unresolved lookups (NOT FOUND) | PASS | [] |
| D1 every example dropdown value is a member of its dropdown source (sources re-pointed to v3 sheets) | PASS | 335 values checked; failures=[] |
| D2 every dropdown source lives on a DATA or SUPPORT sheet (never on a calc/output sheet) | PASS | [] |
| D3 dedicated List* sheets serve as dropdown sources | PASS | ['Activity Master', 'Ingredients Master', 'Labour Master', 'List Codes', 'List Months', 'List Packaging Targets', 'List Recipe Inputs', 'List Units', 'Physical Product Master', 'Recipe Register', 'Sales Channel Master', 'Selling SKU Master', 'Supplier Master', 'Supply Pool Master'] |
| E1 recalculated values match independent Python computation | PASS | 19 figures; mismatches=[] |
| E1b Total COGS Jan 2026 = 538.15 | PASS | 538.151511111111 |
| E2 missing price != confirmed zero | PASS |  |
| E3 effective-dated selection: old price record not used | PASS | MAT-001 uses PRC-001 not PRC-001-OLD |
| E4 company COGS reconciliation reads OK | PASS |  |
| V1 v3 results equal v2 results (Jan 2026 base): materials, recipes, UPC, quantities, COGS lines | PASS | 100 figures compared; mismatches=[]; v2 Total COGS=538.151511111111 v3=538.151511111111 |
| M1 reporting month Feb 2026: no errors, equals v2 Feb result | PASS | errors=[] v3 total COGS=386.812666666667 v2=386.812666666667 strawberry gross=30 |
| M2 missing price propagates: MISSING PRICE > recipe INVALID > UPC INVALID > COGS NOT READY (across split sheets) | PASS | status=MISSING PRICE recipe=INVALID upc=INVALID cogs=NOT READY |
| M3 approved > requested flagged | PASS | APPROVED > REQUESTED |
| M4 SKU composition (not a hardcoded x4) drives sold quantity | PASS | strawberry sold = 54 (expect 54) |
| M5 sold above sellable flagged as shortage and blocks COGS readiness | PASS | qty validation=SHORTAGE: SOLD > SELLABLE; cogs=NOT READY |
| M6 supply pool auto-retrieved when unique, selection required when ambiguous | PASS | auto=POOL-001; picked=OK; removed=SELECT POOL |
| M7 as-of date change selects the older effective-dated price (Price Applicability Calc > Material Unit Cost) | PASS | MAT-001 purchase price at 2025-06-01 = 19 |
| X1 verifier REJECTS the v2 workbook (stacked tables on multiple sheets) | PASS | 15 v2 sheets violate: ['COGS', 'Cost Drivers', 'ID Dictionary', 'Ingredients Master', 'Lists', 'Material Unit Cost', 'Product and SKU Master', 'Production Plan', 'Recipe Composition', 'Recipe Cost', 'Recipe Register', 'Sales Plan', 'Start Here', 'Trading and Events Master', 'Unit Production Cost'] |
| X2 verifier detects every synthetic multi-table violation (stacked, beside, hidden, veryHidden, second native, note-like block, embedded header) | PASS | {"stacked below with gap": true, "block beside table": true, "hidden sheet with two blocks": true, "veryHidden sheet with two blocks": true, "second native Table object": true, "note-like helper block below table": true, "header row abutting inside body": true} |
| X3 verifier does not flag the unmodified v3 workbook (no false positives) | PASS | [] |

## v3 equals v2

100 figures of the Jan 2026 Base scenario were read from both recalculated workbooks and compared: cost per usable base unit and price status of all 11 materials, cost per batch and per output unit of all 5 recipes, standard and forecast gross UPC, sellable UPC, sellable quantity, sold, disposed, shortage and normal defects per product, every per-product COGS cost column, sale-stage packaging per SKU, company lines A-L and the reconciliation status. Zero differences. Total COGS Jan 2026 = 538.1515 in both (Total COGS 538.15). With the reporting month set to Feb 2026, v3 and v2 both give Total COGS 386.8127.

## Mutation tests (re-run on v3)

| Mutation | Expected | Result |
|---|---|---|
| Reporting month to Feb 2026 | no errors; equals v2 Feb | PASS (M1) |
| Blank a purchase price on a used material | MISSING PRICE > recipe INVALID > UPC INVALID > COGS NOT READY across the split sheets | PASS (M2) |
| Approved above requested | APPROVED > REQUESTED | PASS (M3) |
| Change SKU composition 2 to 3 | sold quantity follows composition (30 + 3 x 8 = 54) | PASS (M4) |
| Sell more than sellable | SHORTAGE flagged; COGS NOT READY | PASS (M5) |
| Remove the pool pick on a multi-pool event | SELECT POOL | PASS (M6) |
| As-of date before the new price | older effective-dated price selected | PASS (M7) |

## Limits

- Illustrative layout prototype only. DEMO data. LibreOffice, not Excel, executed the formulas; lookups use INDEX/MATCH (the V2 engine uses XLOOKUP).
- Visual rendering was spot-checked in LibreOffice only. Excel dropdown behaviour, conditional formatting display and row-height autofit are NE.
- Row-level capacities are fixed per sheet in the prototype (spare blank rows inside each table); the V2 engine would extend them.
