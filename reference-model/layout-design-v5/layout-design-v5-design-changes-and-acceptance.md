# Atelier Mochi Layout Prototype v5 - Design Changes and Acceptance Report

Workbook: `Atelier_Mochi_Layout_Prototype_v5.xlsx`, SHA-256 `59a4e0a309e456ee74b8f80bb1bd20190c99181f39f22a868df18e00a529ebd7`. Verifier: `reference-model/verify_layout_prototype_v5.py` (every check and detail in `layout-design-v5/verification_results.json`).

Engine: LibreOffice 24.2.7.2 headless recalculation. **Microsoft Excel was not available: Excel behaviour is NOT EVALUATED.** A check that was not executed is never reported as PASS.

## Result: PASS 136 | FAIL 0 | NOT EVALUATED 8

v5 is a refinement of v4, not a redesign: the v4 layout, IDs, masters, derived packaging/SKU fields and calculation order are kept. Total COGS Jan 2026 is 538.1515 (v4 538.1515) and Feb 2026 is 386.8127 (v4 386.8127); 100 figures equal v4.

## 1. Expandable structured ranges

- Every master, transaction and calculation sheet is an Excel Table. Formulas use `tblX[[Column]]` and `[#This Row]` references; defined names (`Rng_*`, `Cat_*`) are built from table columns. No A1 range remains anywhere (SR1, SR2).
- 323 formula columns whose text is identical in every row are declared as Table calculated columns, so Excel is expected to fill them into new rows (NOT EVALUATED; the verifier simulates growth by rewriting the Table range and copying the last row's formulas).
- Downstream coverage: calculation sheets are separate Tables that mirror their master by position. Growing a master does not grow them by itself, so the new **Coverage Check** sheet compares record counts for 13 master/calculation pairs and a blocking line in COGS Summary turns NOT READY until the calculation tables are extended (MB4, MB7 negative controls).
- Tested beyond the original boundary: ingredient + price + recipe line (MB1/MB2), a whole new product chain across nine tables (MB6), unit and category values (MB9), with sort reversal (MB8). In each case lookups, dropdowns, costs and COGS follow the new records.
- Limits: Unit and Category lists size their dropdown name by COUNTA/MATCH, so those two sheets must stay contiguous (LIM1); calculation tables still have to be grown by hand; 5,000-row scale and recalculation time were not measured.

## 2. Active-only eligible dropdowns

- Each master carries derived `... Rank` and `... ID List` columns: the rank counts active, eligible rows (COUNTIFS running count) and the ID list returns the k-th eligible ID. The dropdown name trims that list (`INDEX(list,1):INDEX(list,MAX(1,COUNT(rank)))`). No FILTER, no helper sheet.
- Eligibility: ingredients and packaging materials by Material Type and Active; Component and Finished recipes by type and Active; products, SKUs, suppliers, channels, activities, pools and labour roles by Active; recipe version keys by Active.
- Type-dependent lists stay: `IF(Input Type="Ingredient", Rng_ActiveIngredientID, Rng_ActiveComponentRecipeID)` and `IF(Target Type="Physical Product", Rng_ActiveProductID, Rng_ActiveSKUID)`.
- Validation remains a secondary safeguard: an inactive or ineligible record typed over the dropdown is still flagged (`INACTIVE ...`, `INPUT NOT ELIGIBLE`) and historical references keep their ID and cost; nothing is deleted or re-pointed.
- Limit: Excel's rendering of these names as dropdowns, and its behaviour with a one-entry list when a master is empty, are NOT EVALUATED (NE4).

## 3. Recipe versions tied to composition and effective dates

- Recipe Register has **one row per version**, keyed `Recipe Version Key` = `RecipeID/Version` (derived). A new version keeps the Recipe ID, gets a version label and its own From/To dates and scenario.
- Recipe Composition lines belong to a **version key** (dropdown of active version keys). Component Recipe inputs name a recipe ID; the applicable version of that recipe is resolved, not guessed.
- A version is **applicable** when Active, its scenario equals the model scenario and the as-of date lies in [From, To] inclusive. Recipe Unit Cost shows `Version Selection`: APPLICABLE, NOT APPLICABLE, or AMBIGUOUS VERSIONS. Products and component lines use a recipe only when exactly one version is applicable; zero or two is INVALID and COGS reads NOT READY (never zero cost).
- Register checks: OVERLAPPING VERSIONS, DUPLICATE VERSION, MISSING VERSION, TYPE / NAME / UNIT DIFFERS BETWEEN VERSIONS, CHECK DATES.
- Demo data: Mochi skin v1 (to 30 Jun 2026, sugar 0.04 kg) and v2 (from 1 Jul 2026, sugar 0.05 kg). January and February costs use v1 and equal v4; an as-of date in July selects v2 and the cost changes (RV1 to RV3).

## 4. Circular and nested recipe protection

- Only Component recipes may be inputs. A Component recipe may not contain a Component Recipe line: `NESTED COMPONENT NOT SUPPORTED`. A recipe listing itself: `SELF-REFERENCE`. A Finished Product used as an input: `INPUT NOT ELIGIBLE`.
- Because a component can never contain a component, a cycle cannot form; A to B to A is reported on both lines instead of producing a circular-reference error (NC3: no #-error, no Err:522/523). Nesting deeper than one level is deliberately unsupported rather than silently mis-costed; the owner can request it for the full model.
- Every violation blocks the parent recipe and the finished products that depend on it, and COGS Summary reads NOT READY.

## 5. Category Master audit

| Category | Class | v4 location | v5 treatment | Reason |
|---|---|---|---|---|
| Material Type | FIXED POLICY | Category Master | Inline dropdown list | Formulas test "Ingredient" and "Packaging" literally; adding a value would not change any calculation |
| Recipe Type | FIXED POLICY | Category Master | Inline dropdown list | Formulas test "Component" and "Finished Product" literally |
| Input Type | FIXED POLICY | Category Master | Inline dropdown list | Formulas test "Ingredient" and "Component Recipe" literally; drives the type-dependent Input ID list |
| Target Type | FIXED POLICY | Category Master | Inline dropdown list | Formulas test "Physical Product" and "Selling SKU" literally; drives the type-dependent Target ID list |
| Status | FIXED POLICY | Category Master | Inline dropdown list | Every active/inactive test uses "Active" literally |
| Measurement Dimension | FIXED POLICY | Category Master | Inline dropdown list | Validation tests the "Package" dimension literally |
| Packaging Stage | DERIVED | Category Master | Removed (derived column) | Value is calculated from Target Type in Packaging Composition; listing it duplicated the rule |
| Consumption Driver | DERIVED | Category Master | Removed (derived column) | Value is calculated from Target Type in Packaging Composition; listing it duplicated the rule |
| SKU Type | DERIVED | Category Master | Removed (derived column) | Single / Bundle is calculated from the SKU composition quantity |
| Production Method | USER-SELECTABLE | Category Master | Kept | Descriptive classification; no formula depends on a value |
| Inventory Policy | USER-SELECTABLE | Category Master | Kept | Descriptive classification in this prototype; no formula depends on a value |
| Scenario | USER-SELECTABLE | Category Master | Kept | Owner may add scenarios; formulas compare to the control, never to a literal |
| Data Status | USER-SELECTABLE | Category Master | Kept | Descriptive label; no formula depends on a value |
| Pool Granularity | USER-SELECTABLE | Category Master | Kept | Descriptive label; no formula depends on a value |
| Activity Type | USER-SELECTABLE | Category Master | Kept | Descriptive classification; no formula depends on a value |

Category Master now holds only the six user-selectable categories. Its Validation reads OK / INCOMPLETE / DUPLICATE VALUE / CATEGORY BLOCK SPLIT and a COGS Summary line counts rows that are not OK. Descriptive categories (Production Method, Inventory Policy, Data Status, Pool Granularity, Activity Type) are not re-validated downstream; a value typed over the dropdown that is not in the list is not flagged by any formula (LIM2).

## 6. Acceptance

### PASS by area

| Checks | Area | What was shown |
|---|---|---|
| S, T, N, I, L, K, C, R, D | Structure and hygiene (v4 rules kept) | Required sheets; ONE SHEET ONE TABLE scan of every sheet incl. hidden; unique table names; no INDIRECT/OFFSET/XLOOKUP/FILTER/LET/VBA; navigation, ID dictionary, user guide; ID format and uniqueness; no Name+ID labels; column classification, colour audit, no #-errors, every dropdown value is a member of its source |
| SR | Structured ranges | No A1 range anywhere in formulas, dropdown sources or names; every Rng_*/Cat_* name is built from table columns; uniform formula columns declared as Table calculated columns; headers need no escaping |
| E, V, M | Calculation and v4 parity | Independent Python recomputation (19 figures); Total COGS Jan 2026 = 538.1515 and Feb 2026 = 386.8127; 100 figures equal to the recalculated v4 workbook; missing price, effective-dated price, approved above requested, SKU composition, shortage, supply pool |
| MR, MD, DI | Rename, same-name, duplicate IDs | All 37 master records renamed without any value change; two records with one name never confused; duplicate and badly formatted IDs flagged, costs INVALID, COGS NOT READY |
| MS | Sorting | Every master and transaction table reversed and shuffled: all results unchanged |
| MA, MT, MX, MU, MC | Add, type/ID mismatch, inactive, unit conversion, calendar | New records in spare rows; type changed alone or with the ID; deactivated records; unit re-entry, incompatible unit, changed factor, new unit; forecast start, reporting month, horizon, fiscal-year start |
| EL | Eligible dropdowns | Rank/ID-list columns and the Rng_Active* names list exactly the active eligible records (checked against a Python-computed set) and follow status, type and date edits; inactive history preserved; type-dependent IF sources |
| RV | Recipe versions | Version resolved by status, scenario and inclusive effective dates (30 Jun / 1 Jul switch changes cost); overlaps, gaps, duplicates, inactive, scenario mismatch, differing type/unit/name, bad dates |
| NC | Nested / circular protection | Component-in-component, self reference, A to B to A, finished product as input, component with no active version: always a named flag and COGS NOT READY, never a #-error or Err:522/523, never a silent partial cost |
| CA, LIM | Category Master audit and documented limits | Six fixed lists inline, three derived categories removed, six user lists kept; block checks (INCOMPLETE, DUPLICATE VALUE, CATEGORY BLOCK SPLIT); new values appear in Cat_* at once; two limitations evidenced as limitations (contiguity of Unit/Category rows, descriptive categories not re-validated) |
| CV, MB | Coverage and records beyond the original boundary | 13 master/calculation pairs covered; ingredient, price, recipe line, a whole new product chain (nine tables), unit and category values written BEYOND the original table end after growing the tables: lookups, dropdowns, costs and COGS follow, reversed sort unchanged; negative controls where the calculation tables are NOT grown: Coverage Check flags it and COGS reads NOT READY |
| PK | Packaging / SKU derivation | Packaging stage, consumption driver and SKU type are formulas and switch automatically |
| X | Scanner self-tests | The one-table scanner rejects v2 and seven synthetic violations; label and legacy detectors reject v3; none flags v5 |

136 PASS checks in total; each is listed with its measured detail in `verification_results.json`.

### FAIL

None. (Earlier runs of this verifier did fail; the defects it found were fixed in the builder or, for mis-specified expectations, in the test, and the full suite was re-run: Category audit count counted blank spare rows; colour classes of count/aggregate columns; recipe-version expectations of the demo data; test placement beyond filled spare rows.)

### NOT EVALUATED

| Check | Why not executed |
|---|---|
| NE1 Microsoft Excel desktop recalculation | No Excel in this environment; LibreOffice 24.2 headless is the only engine. Structured references, the INDEX():INDEX() range construction used in defined names, COUNTIFS on [#This Row] and every other formula may behave differently in Excel. |
| NE2 Excel acceptance of the delivered .xlsx without a repair prompt | Table calculatedColumnFormula and structured-reference defined names are written by openpyxl and read by LibreOffice; Excel was never used to open the file. |
| NE3 Excel table auto-expansion and calculated-column auto-fill | Table growth was SIMULATED by rewriting the table range and copying the last row's formulas (the expand() helper). Excel's own auto-expansion when typing below the last row, and its fill of calculated columns, were not exercised. |
| NE4 Excel dropdown rendering for defined names built from INDEX():INDEX() over table columns | Data-level membership is verified; whether Excel's dropdown arrow lists exactly those values and how it treats a one-cell list when a table is empty is not observable here. |
| NE5 Excel sort / filter buttons on the native Tables | Sorting is simulated by rewriting row order and recalculating (MS and MB8 tests); the Excel sort button, and how it interacts with positional-mirror calculation sheets, was not exercised. |
| NE6 Calculation sheets that are separate tables are grown by hand | In Excel a user must add rows to each mirror calculation table too; the Coverage Check detects the omission (MB4, MB7) but nothing grows the calculation tables automatically. Tables of 5,000+ rows and recalculation time were not measured. |
| NE7 Visual rendering, column widths, freeze panes, hyperlink click-through in Excel | Only LibreOffice headless; no desktop rendering reviewed. |
| NE8 Business correctness of the illustrative DEMO data | All wages, prices, hours and overhead pools remain assumptions awaiting owner confirmation. |

## 7. Known limitations (documented, not hidden)

- Calculation tables are separate positional mirrors and must be extended by hand; Coverage Check detects the omission and blocks COGS.
- Unit Conversion Master and Category Master dropdown lists need contiguous rows (LIM1). A unit typed after blank rows still converts but is not offered.
- Existing references to an inactive record are flagged but not blocked, except active sales-plan lines (blocking, as in v4).
- Deep nested IF validation cascades remain in some Validation columns; they are correct but long.
- LibreOffice executed the formulas with INDEX/MATCH (the V2 engine uses XLOOKUP). Wages, prices, hours and overhead pools are illustrative assumptions.

## 8. Next step after approval

Apply the accepted layout to the full V2 model: map every V2 sheet onto the one-sheet-one-table pattern, structured references, active-only dropdowns, versioned recipes, Category Master and Coverage Check, while preserving the V2 financial functionality: scenario inheritance, effective-dated pricing, supply-pool accounting, transaction capacities and the integrated statements. This prototype contains no part of that migration.
