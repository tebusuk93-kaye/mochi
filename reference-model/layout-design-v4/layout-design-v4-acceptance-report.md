# Atelier Mochi Layout Prototype v4 - Acceptance Report

Workbook: `Atelier_Mochi_Layout_Prototype_v4.xlsx`, SHA-256 `935e84a7438393dda385183bcfa58ba1fc2a3805dd4c79b69cb531e5d5010de3`. Verifier: `verify_layout_prototype_v4.py` (results in `verification_results.json`).

Engine: LibreOffice 24.2.7.2 headless recalculation. **Microsoft Excel was not available: Excel behaviour is NOT EVALUATED.** A check that was not executed is never reported as PASS.

## Result: PASS 87 | FAIL 0 | NOT EVALUATED 7

## How multiple logical tables are detected

For every sheet in `workbook.worksheets` (visible, hidden and very-hidden) the verifier collects populated cells, removes the title/notes block, clusters what remains by 8-neighbour connectivity and requires exactly one cluster, exactly one native Table that lies inside and ends where the cluster ends, and no header-styled row embedded in the table body. Negative controls: the scanner rejects the v2 workbook (15 sheets) and seven synthetic violations (stacked, beside, hidden, very-hidden, second native Table, note-like block, embedded header); a label detector rejects v3 (196 findings); a legacy detector rejects v3 (List* sheets and numeric IDs, 184 findings); none of them flags v4.

## PASS

| Check | Detail |
|---|---|
| S1 required sheets present, in order | 40 sheets |
| S2 Category Master / Unit Conversion Master / Forecast Calendar / User Guide exist; all five List* sheets are gone | new=['User Guide', 'Category Master', 'Unit Conversion Master', 'Forecast Calendar']; absent=['List Codes', 'List Units', 'List Months', 'List Recipe Inputs', 'List Packaging Targets'] |
| S2b List Recipe Inputs and List Packaging Targets are not replaced by any other dropdown-helper sheet | [] |
| T1 ONE SHEET ONE TABLE: every sheet (hidden included) has exactly one populated region and one native Table | 40 sheets scanned, hidden=[]; violations=[] |
| T2 native Table lies inside, and ends where, the logical region | [] |
| T3 no hidden rows or columns | [] |
| S3 Excel Tables: unique non-empty headers, no merged cells inside, unique table names | 40 tables; [] [] |
| S4 no INDIRECT/OFFSET/XLOOKUP/LET/LAMBDA/FILTER; no VBA (xlsx) | 2830 formulas |
| S5 tab colour matches worksheet class (DATA / CALC / OUTPUT / SUPPORT / GUIDE) | [] |
| S6 control named ranges (Ctl_*) defined and point at Assumptions |  |
| S7 every cross-sheet reference points to an existing sheet | [] |
| N1 Navigation lists every worksheet exactly once | 40 rows vs 40 sheets |
| N2 register complete: class, table name, purpose, granularity, primary key, logical-table count (= scanned), working hyperlink | [] |
| N3 every sheet has a back-link in B4 | [] |
| N4 register upstream dependencies equal dependencies re-derived from formulas, Ctl_/Rng_/Cat_ names and dropdown sources | [] |
| N5 ID Dictionary has the nine required fields for every entity/key family; authoritative masters exist; all nine entity prefixes covered | 19 rows; headers ok=True complete=True masters=True |
| N6 User Guide (in the workbook) covers renaming, sorting, retiring, adding, dropdowns, units, forecast months, prices, colours, validation | missing=[] |
| I1 every master ID matches its entity prefix, upper-case/digits/hyphens, readable word (not a number), unique | 37 IDs; [] |
| I2 required example IDs present |  |
| I3 no legacy numeric IDs (MAT-001 style) and no typed line IDs anywhere | [] |
| I4 no manually typed line/record ID columns (price record, plan line, recipe line, packaging line, SKU line) | [] |
| I5 Labour Master carries LAB-BAKER 20.00 / 20% / loaded 24.00 and LAB-SALES 18.00 / 20% / loaded 21.60 |  |
| L1 no 'Name [ID]' labels, no label / pick-list columns, no formula that builds or parses a bracketed label | [] |
| L2 every ID dropdown draws from an ID column (or Unit / Forecast Month), never from a name or label column | [] |
| L3 names are typed only on their own Master: every Name column elsewhere is a formula (retrieved by ID) | [] |
| K1 every column of every data/calc/output/support table is classified into one of the seven classes and exists in the workbook | 392 columns; {'Manual business input': 53, 'Controlled dropdown input': 59, 'Cross-sheet retrieval': 145, 'Local calculation': 81, 'Automatically derived classification': 17, 'Validation result': 31, 'Static structural data': 6}; problems=[] |
| K2 classification agrees with content: input columns hold no formulas, calc/derived/validation columns are all formulas, retrieval columns reference another sheet, dropdown columns carry a list | [] |
| K3 packaging Application Stage and Consumption Driver are derived formulas from Target Type (no input, no dropdown) |  |
| K4 other derivable fields are formulas, not inputs: material base unit & conversion, SKU type, loaded wage, all keys |  |
| K5 package content is entered only for package purchase units (kg/L/g purchase units carry none) | [] |
| C1 colour audit: constants blue, formulas green/black, green = retrieval only | blue constants=171, green formulas=1478, black formulas=1352; violations=[] |
| R1 LibreOffice recalculation: no #-errors or Err: values anywhere | [] |
| R2 no unresolved lookups (NOT FOUND) in the delivered data | [] |
| R3 every Validation column reads OK except the one intended missing-price chain (MAT-BLACKSESAME) | [('Material Unit Cost', 16, 'INVALID')] |
| D1 every dropdown value in the workbook is a member of its source (named ID ranges, categories, units, months, type-dependent IF sources) | 350 values checked (17 through type-dependent IF sources); failures=[] unparsed=[] |
| D2 every Rng_* ID range spans the whole master table body including spare rows (new records appear in dropdowns at once) | [] |
| D3 dropdown sources live on masters, Category Master, Unit Conversion Master or the derived Forecast Calendar; never on a calc/output sheet other than the Calendar | ['Activity Master', 'Category Master', 'Forecast Calendar', 'Ingredients Master', 'Labour Master', 'Physical Product Master', 'Recipe Register', 'Sales Channel Master', 'Selling SKU Master', 'Supplier Master', 'Supply Pool Master', 'Unit Conversion Master'] |
| D4 type-dependent dropdowns exist exactly for Recipe Composition (Input ID) and Packaging Composition (Target ID); no helper table is used | [('Recipe Composition', 'E11:E32', 'IF($D11="Ingredient",Rng_MaterialID,Rng_RecipeID)'), ('Packaging Composition', 'C10:C17', 'IF($B10="Physical Product",Rng_ProductID,Rng_SKUID)')] |
| D5 Forecast Calendar: 36 consecutive months from the forecast start, fiscal year = calendar year when FY starts in January, all active at horizon 36 | 2026-01-01 00:00:00..2028-12-01 00:00:00 |
| E1 recalculated values match an independent Python computation (DM, UPC, quantities, absorbed 419.3915, unabsorbed FOH 99, COGS) | 19 figures; mismatches=[] |
| E1b Total COGS Jan 2026 = 538.15 (538.1515); absorbed = 419.39; unabsorbed FOH = 99.00 | 538.151511111111 |
| E2 missing price != confirmed zero (MAT-BLACKSESAME missing; MAT-WATER confirmed zero at cost 0) |  |
| E3 effective-dated selection: the 2026 price applies at the as-of date, the older record does not |  |
| E4 company COGS reconciliation reads OK |  |
| V1 v4 results equal v3 results (Jan 2026 base) for materials, recipes, UPC, quantities, packaging and all COGS lines; only keys differ | 100 figures compared via ID_MAP_OLD_TO_NEW; mismatches=[]; v3 Total COGS=538.151511111111 v4=538.151511111111 |
| M1 reporting month Feb 2026: no errors, equals v3 Feb result (386.8127), strawberry gross 30 | v4=386.812666666667 v3=386.812666666667 errors=[] |
| M2 missing price propagates: MISSING PRICE > recipe INVALID > UPC INVALID > COGS NOT READY |  |
| M3 approved > requested flagged |  |
| M4 SKU composition (not a hard-coded multiplier) drives sold quantity |  |
| M5 sold above sellable flagged as SHORTAGE and blocks readiness | SHORTAGE: SOLD > SELLABLE |
| M6 supply pool auto-retrieved when the event has one pool; selection required (SELECT POOL) when several | auto=POOL-OPENING-JAN; removed=['OK', 'OK', 'OK', 'OK', 'SELECT POOL'] |
| M7 as-of date change selects the older effective-dated price | MAT-RICEFLOUR purchase price at 2025-06-01 = 19 |
| MR1 renaming EVERY master record (incl. Production baker) changes no cost, quantity, key or status; no old name survives anywhere downstream | 37 records renamed; total=538.151511111111; stale old-name cells=[]; value diffs=[]; errors=[] |
| MR2 'Production baker' renamed once on Labour Master: the new name appears in Monthly Production Drivers and Monthly Cost Pools |  |
| MD1 two records with the SAME display name are allowed and never confused: results identical (lookups use the ID) | total=538.151511111111; diffs=[] |
| DI1 duplicate material ID: both rows flagged DUPLICATE ID, costs INVALID, COGS NOT READY | flags=['DUPLICATE ID', 'DUPLICATE ID', 'OK', 'OK'] ready=NOT READY |
| DI2 duplicate labour ID: both rows flagged, payroll INVALID, COGS NOT READY | ['DUPLICATE ID', 'DUPLICATE ID', None] NOT READY |
| DI3 case-insensitive duplicate and lower-case ID rejected (DUPLICATE ID / BAD ID FORMAT) |  |
| DI4 bad ID format (wrong prefix, space) -> BAD ID FORMAT |  |
| MS-reverse sorting (reverse) every master and transaction table leaves every result unchanged (all lookups are ID-keyed) | total=538.151511111111; diffs=[]; errors=[] |
| MS-shuffle sorting (shuffle) every master and transaction table leaves every result unchanged (all lookups are ID-keyed) | total=538.151511111111; diffs=[]; errors=[] |
| MA1 new ingredient + new component recipe added in spare rows with typed IDs: names retrieved, validation OK, costs flow (+0.06 strawberry/matcha, +0.018 sencha per piece) | dDM strawberry=0.06000000000000005, matcha=0.06, sencha=0.017999999999999988; errors=[] |
| MA2 new physical product + finished recipe + SKU + composition + packaging + plans added in spare rows: no errors, every new row OK, product appears in UPC and COGS sheets, COGS increases | total 538.151511111111 -> 538.831511111111; ready=OK; errors=[]; pq=OK |
| MT1 Input Type changed without changing Input ID: line flagged INPUT ID NOT FOUND FOR TYPE, recipe INVALID, COGS NOT READY; the type-dependent list no longer contains the ID (evaluated per row) | dropdown mismatch rows=[('Recipe Composition', 'E18', 'MAT-STRAWBERRY', 'Rng_RecipeID')] |
| MT2 Input Type AND Input ID changed together (ingredient -> component recipe): valid, retrieves the new name, cost changes, dropdown membership holds | total=516.731511111111 dd=[] |
| MT3 Packaging Target Type changed without the Target ID: flagged TARGET ID NOT VALID FOR TYPE; stage/driver switch automatically; COGS NOT READY |  |
| MT4 Packaging Target Type and Target ID changed together (product -> SKU): stage derived Sale, driver Per selling unit sold, SKU-STRAWBERRY1 sale packaging = 30 x 0.08, no errors | total=535.991511111111 |
| MX1 deactivating MAT-SUGAR: still-referenced recipe lines flagged INACTIVE INPUT; historical cost unchanged; dropdown still lists it (membership data check) |  |
| MX2 deactivating a SKU / channel / activity still used by an active Sales Plan line is flagged (INACTIVE SKU / CHANNEL / ACTIVITY) and COGS reads NOT READY until resolved |  |
| MX3 deactivating a product / supplier / labour role flags referencing rows (INACTIVE PRODUCT / SUPPLIER / LABOUR) without altering the numbers; no errors |  |
| MX4 deactivating one recipe LINE removes its cost (inactive line is excluded) without errors | 538.151511111111 -> 537.417111111111 |
| MU1 recipe line 0.04 kg re-entered as 40 g: identical Quantity in Base Unit and unchanged cost (units convert through the Unit Conversion Master) |  |
| MU2 incompatible unit (g -> ml on a weight ingredient): flagged INVALID UNIT OR QTY, recipe INVALID, COGS NOT READY (never silently converted) |  |
| MU3 changing the kg conversion factor in the Unit Conversion Master re-costs kg-priced materials everywhere (single source of truth): rice flour cost per g doubles | 0.0045 -> 0.009 |
| MU4 a new unit (mg) added in the Unit Conversion Master appears in dropdowns and converts correctly (120000 mg = 120 g, unchanged cost) |  |
| MC1 forecast start moved to Feb 2026: calendar starts Feb 2026 (36 months), reporting month Jan 2026 is no longer an active period -> COGS NOT READY; no errors | first=2026-02-01 00:00:00 ready=NOT READY |
| MC2 forecast start AND reporting month both Feb 2026: COGS equals the Feb result (386.8127) and reads OK | 386.812666666667 |
| MC3 horizon 1 month: only the first period is active; Jan reporting still OK | 1 active |
| MC4 fiscal year starting in April: Mar 2026 = FY2026, Apr 2026 = FY2027; no cost changes |  |
| X1 scanner REJECTS the v2 workbook (stacked tables) | 15 v2 sheets violate |
| X2 label detector REJECTS v3 (Name [ID] labels and pick-list columns) - negative control | 196 findings |
| X3 legacy detector REJECTS v3 (List* sheets, numeric IDs) - negative control | 184 findings |
| X4 scanner detects every synthetic multi-table violation (stacked, beside, hidden, veryHidden, second native, note-like block, embedded header) | {"stacked below with gap": true, "block beside table": true, "hidden sheet with two blocks": true, "veryHidden sheet with two blocks": true, "second native Table object": true, "note-like helper block below table": true, "header row abutting inside body": true |
| X5 legacy detector flags a re-introduced List Recipe Inputs sheet |  |
| X6 label detector flags a typed 'Name [ID]' value |  |
| X7 label detector flags a Pick-list Label column header |  |
| X8 scanner and detectors do not flag the unmodified v4 workbook (no false positives) |  |

## FAIL

None.

## NOT EVALUATED

| Check | Why not executed |
|---|---|
| NE1 Microsoft Excel desktop recalculation | No Excel in this environment; LibreOffice 24.2 headless is the only engine. Results may differ in untested Excel-specific behaviour. |
| NE2 Excel dropdown UI for named-range and IF() type-dependent list sources | Data-level membership (including per-row evaluation of the IF source) is verified in PASS items; how Excel draws the arrow and filters the list is not. |
| NE3 Excel behaviour when a named-range source includes blank spare rows | Blank entries in a list source can appear as empty choices in Excel; not observable here. |
| NE4 Excel table auto-expansion when a user types below the last row | The tables carry spare formatted rows (capacity); structured auto-expansion was not exercised. |
| NE5 Excel sort / filter UI on the native Tables | Sorting is simulated by rewriting row order and recalculating (MS tests); the Excel sort button and its effect on calc-sheet mirror rows were not exercised. |
| NE6 Visual rendering, column widths, freeze panes, hyperlinks click-through in Excel | Only LibreOffice headless; no desktop rendering reviewed. |
| NE7 Business correctness of the illustrative DEMO data | All wages, prices, hours and overhead pools remain assumptions awaiting owner confirmation. |

## v4 equals v3 (regression)

100 figures of the Jan 2026 Base scenario were read from the recalculated v3 workbook (`Atelier_Mochi_Layout_Prototype_v3.xlsx`, SHA-256 `db6b07e8...`) and v4, matched through the v3-to-v4 ID map: all 11 materials, 5 recipes, UPC, quantities, packaging, every per-product COGS column and company lines A-L. Zero differences; only the keys differ. Total COGS Jan 2026 = 538.1515 in both (538.15), absorbed overhead 419.39, unabsorbed fixed overhead 99.00. With the reporting month set to Feb 2026 both give 386.8127.

## Mutation tests

| Group | What was changed | Expected result | Status |
|---|---|---|---|
| MR | Every master record renamed (37), incl. Production baker | No cost, quantity, key or status changes; no old name survives; new name appears downstream | PASS |
| MD | Two records with the same display name | Identical results (lookups by ID) | PASS |
| DI | Duplicate ID (material, labour), case-insensitive duplicate, bad format | DUPLICATE ID / BAD ID FORMAT on the row; dependent costs INVALID; COGS NOT READY | PASS |
| MS | Every master and transaction table sorted reverse and shuffled | All results unchanged | PASS |
| MA | New ingredient + component recipe; new product + recipe + SKU + packaging + plans in spare rows | Names retrieved, rows OK, costs flow, COGS increases | PASS |
| MT | Input / Target Type changed alone and together with the ID | Stale ID flagged and COGS NOT READY when changed alone; valid when changed together; stage and driver switch automatically | PASS |
| MX | Deactivate material, SKU, channel, activity, product, supplier, labour role, one recipe line | Flagged as INACTIVE ...; see rules below | PASS |
| MU | kg to g re-entry; incompatible unit; kg factor changed; new unit mg | Equal cost; INVALID UNIT OR QTY; cost re-derived everywhere; new unit appears in dropdown and converts | PASS |
| MC | Forecast start moved; reporting month moved; horizon 1; fiscal year from April | Calendar re-derived; COGS NOT READY when the reporting month leaves the calendar; fiscal year follows | PASS |

## Deactivation semantics

- Deactivating a record does not change any number: history and costs stay as they are. The record stays in the dropdown lists (no helper list is used to hide it).
- Every row that still references an inactive record shows `INACTIVE <ENTITY>` in Validation. These flags are non-blocking: they do not turn costs INVALID.
- An **active Sales Plan line** that references an inactive SKU, channel or activity makes COGS Summary read NOT READY until the plan is fixed, because new sales should not be planned against a retired record.
- An **inactive recipe line** (Active status = Inactive on the line itself) is excluded from the recipe cost; an inactive packaging line is excluded from packaging cost.
- A packaging line that fails validation (for example the Target Type does not match the Target ID) makes the packaging cost INVALID and COGS Summary NOT READY (check line 'packaging lines failing validation').

## Honest limits

- Illustrative layout prototype with DEMO data. Wages, prices, hours and overhead pools are assumptions awaiting owner confirmation.
- LibreOffice, not Excel, executed the formulas. Lookups use INDEX/MATCH (the V2 engine uses XLOOKUP). Excel dropdown display of the type-dependent IF sources and of blank spare rows, table auto-expansion and the Excel sort button were not exercised.
- Capacity is fixed per sheet (spare formatted blank rows inside each table); the V2 engine would extend it.
- No full V2 migration, no new accounting function, no VBA/macros, no dashboard.
