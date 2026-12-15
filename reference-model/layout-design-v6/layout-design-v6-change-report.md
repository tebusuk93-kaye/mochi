# Atelier Mochi Layout Prototype v6 - Change Report and Acceptance

Workbook: `Atelier_Mochi_Layout_Prototype_v6.xlsx`, SHA-256 `fe27c5a93a6855d41481a2c7d22724c271bb01b9915b1c6e444ca80d4fc84858`. Verifier: `verify_layout_prototype_v6.py`.

Engine: LibreOffice 24.2.7.2 headless. **Microsoft Excel was not available: Excel behaviour is NOT EVALUATED.**

## Result: PASS 111 | FAIL 0 | NOT EVALUATED 8

v6 is a bounded correction of accepted v5 (not a redesign). Total COGS Jan 2026 = 538.1515; Feb 2026 = 386.8127 (v4/v5 parity).

## Corrections

### 1. One Sheet, One Logical Table — compacted lists removed

- Removed every Active Rank / ID List column from business masters (Labour, Ingredients, Recipes, Products, SKUs, Suppliers, Channels, Activities, Pools).
- Dropdowns use the master ID column via `Rng_*` names trimmed by COUNTA. Eligibility (Active, type) is enforced by Validation.
- Deactivating LAB-BAKER no longer places LAB-SALES on the LAB-BAKER row (DEMO1).

### 2. Recipe identity separated from versions

| Sheet | Granularity | Editable | Retrieved |
|---|---|---|---|
| Recipe Master | One row per Recipe ID | Name, Type, Output Unit, Active status | — |
| Recipe Version Register | One row per Recipe ID + Version | Recipe ID, Version, Batch qty, dates, scenario, status | Name, Type, Output Unit from Master |
| Recipe Composition | One row per version + input | Parent version key, input type/ID, qty, unit | Parent name/type; input name/type |
- Renaming a recipe = one Master Name cell (DEMO2). Version applicability by status, scenario and inclusive dates preserved (DEMO3).
- Nesting / self-reference / circularity still blocked.

### 3. No manual CALC maintenance inside capacity

- CALC table capacities equal their source masters (same approved numbers as v5; **not raised**).
- Spare CALC rows are pre-filled with formulas. Adding a DATA record in a spare row needs no CALC edit (DEMO4).
- Coverage Check reads `CAPACITY EXCEEDED` (and COGS NOT READY) when a master is expanded beyond calc capacity (DEMO5).
- User Guide no longer instructs manual CALC extension.

## Six demonstration points

| # | Requirement | Check | Status |
|---|---|---|---|
| DEMO1 de | DEMO1 deactivating LAB-BAKER does not place LAB-SALES (or any other labour ID) on the LAB-BAKER row; no Rank/ID List columns exist on Labour Master | baker row values=['Production baker', 'LAB-BAKER', 20, 0.2, 24, 'Inactive', 'OK'] | PASS |
| DEMO2 re | DEMO2 renaming a recipe requires changing only the Recipe Master Name cell: every version row and composition parent name retrieve the new name; cost unchanged | total=538.151511111111 | PASS |
| DEMO3 ba | DEMO3 base model: each applicable recipe has exactly one applicable version; Mochi skin v1 APPLICABLE and v2 NOT APPLICABLE at Jan 2026 as-of |  | PASS |
| DEMO3b a | DEMO3b as-of 2026-07-15 selects Mochi skin v2 (not v1); strawberry/matcha direct materials follow the v2 sugar change |  | PASS |
| DEMO4 ad | DEMO4 adding ingredient + price + recipe line in spare rows (within approved capacity) requires no CALC table edit: calc table refs unchanged, Coverage Check OK, costs flow, COGS OK | ready=OK; calc_unchanged=True; dm=1.17508888888889 | PASS |
| DEMO5 Co | DEMO5 Coverage Check detects unsupported records: master expanded beyond calc capacity -> CAPACITY EXCEEDED on Material Unit Cost, COGS NOT READY | CAPACITY EXCEEDED; ready=NOT READY | PASS |
| DEMO6 ev | DEMO6 every worksheet has exactly one logical table (scanner on the delivered v6 workbook, hidden included) | [] | PASS |
| DEMO6b n | DEMO6b no master carries Rank or ID List columns (compacted lists removed) |  | PASS |

## PASS / FAIL / NOT EVALUATED

111 PASS (full list in `verification_results.json`).

### FAIL

None.

### NOT EVALUATED

| Check | Why |
|---|---|
| NE1 Microsoft Excel desktop recalculation | No Excel in this environment; LibreOffice 24.2 headless is the only engine. Structured references, the INDEX():INDEX() range construction used in defined names, COUNTIFS on [#This Row] and every other formula may behave differently in Excel. |
| NE2 Excel acceptance of the delivered .xlsx without a repair prompt | Table calculatedColumnFormula and structured-reference defined names are written by openpyxl and read by LibreOffice; Excel was never used to open the file. |
| NE3 Excel table auto-expansion and calculated-column auto-fill | Table growth was SIMULATED by rewriting the table range and copying the last row's formulas (the expand() helper). Excel's own auto-expansion when typing below the last row, and its fill of calculated columns, were not exercised. |
| NE4 Excel dropdown rendering for defined names built from INDEX():INDEX() over table columns | Data-level membership is verified; whether Excel's dropdown arrow lists exactly those values and how it treats a one-cell list when a table is empty is not observable here. |
| NE5 Excel sort / filter buttons on the native Tables | Sorting is simulated by rewriting row order and recalculating (MS and MB8 tests); the Excel sort button, and how it interacts with positional-mirror calculation sheets, was not exercised. |
| NE6 Excel behaviour of preallocated spare formula rows and Coverage Check overflow in desktop Excel | Spare CALC rows and CAPACITY EXCEEDED detection are verified under LibreOffice; Excel table auto-expansion beyond capacity and desktop Coverage Check UX were not exercised. Capacities were not raised. Tables of 5,000+ rows were not measured. |
| NE7 Visual rendering, column widths, freeze panes, hyperlink click-through in Excel | Only LibreOffice headless; no desktop rendering reviewed. |
| NE8 Business correctness of the illustrative DEMO data | All wages, prices, hours and overhead pools remain assumptions awaiting owner confirmation. |

## Next step after approval

Migrate the full V2 model into this architecture (preserve financial functionality, scenario inheritance, effective-dated pricing, supply-pool accounting, transaction capacities and integrated statements). No dashboard.
