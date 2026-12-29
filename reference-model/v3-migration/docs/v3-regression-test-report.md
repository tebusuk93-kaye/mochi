# V3 Regression Test Report

Workbook version: V3 v1.0. Tested files (SHA-256):

- `Atelier_Mochi_Financial_Model_V3_DEMO_v1.0.xlsx`: `8fb7cf495d3b36e51d222700575eef11ca66db3d3a1b0da0cc88057127b30fe0`
- `Atelier_Mochi_Financial_Model_V3_Production_v1.0.xlsx`: `673ff67915583da75142de0b7dbca5738ddc3ef1bdc79b7c7778bd7257f1c896`

| Suite | Engine | Result |
|---|---|---|
| Numerical | LibreOffice Calc 24.2.7.2 (headless, forced full recalculation on load) | 39 PASS, 0 FAIL, 0 NOT EVALUATED (449 assertions) |
| Structural | Python inspection of the exported XLSX XML | 26 PASS, 0 FAIL, 0 NOT EVALUATED |
| Microsoft Excel recalculation | Not available | NOT EVALUATED |
| Interactive dropdown and sorting behaviour in a spreadsheet UI | Not run | NOT EVALUATED |

Each numerical case starts from the exported workbook, changes input cells in a copy and recalculates the whole workbook. Money tolerance is 0.01. The DEMO baseline is the restored original fixture. The four-flavour (N07) and multi-month (N13) cases are separate mutations. Sorting was simulated by reordering input rows.

## Recalculation and performance

| Case | Seconds | Peak memory (MB) |
|---|---:|---:|
| DEMO baseline | 16.1 | 1538 |
| Production template | 14.0 | 1528 |
| Full capacity (N08) | 18.2 | 1547 |

Times include loading, full recalculation and saving. Two cases ran in parallel on a 4-core Linux machine.

## Structural tests

| ID | Workbook | Test | Result | Detail |
|---|---|---|---|---|
| S01 | DEMO | Exactly one native table per sheet, no content outside it, no hidden rows or columns | PASS | 116 sheets |
| S02 | DEMO | No hidden sheets | PASS | 0 hidden |
| S03 | DEMO | Class label, group header, unit and header on every sheet and column | PASS |  |
| S04 | DEMO | Font colours #0000FF, #008000, #000000 in exported styles | PASS | #0000FF: 51484, #008000: 232175, #000000: 237265 |
| S05 | DEMO | Input cells exist only on DATA sheets and hold no formulas | PASS |  |
| S06 | DEMO | Every retrieval and calculation cell holds a formula | PASS | 452645 formulas |
| S07 | DEMO | No INDIRECT, OFFSET, volatile functions, macros or external links; formulas within Excel length | PASS | longest formula 1561 characters |
| S08 | DEMO | Cross-sheet ranges cover the full capacity of their source | PASS |  |
| S09 | DEMO | Dropdowns use table references; no COUNTA ranges | PASS | 169 list validations, 26 table-based names |
| S10 | DEMO | Same-row calculations read only columns to their left | PASS |  |
| S11 | DEMO | Mandated capacities met, none below V2, every calculation path matches its source | PASS |  |
| S12 | DEMO | Regression assertions exist only in DEMO and feed nothing | PASS |  |
| S01 | Production | Exactly one native table per sheet, no content outside it, no hidden rows or columns | PASS | 115 sheets |
| S02 | Production | No hidden sheets | PASS | 0 hidden |
| S03 | Production | Class label, group header, unit and header on every sheet and column | PASS |  |
| S04 | Production | Font colours #0000FF, #008000, #000000 in exported styles | PASS | #0000FF: 51484, #008000: 232158, #000000: 237191 |
| S05 | Production | Input cells exist only on DATA sheets and hold no formulas | PASS |  |
| S06 | Production | Every retrieval and calculation cell holds a formula | PASS | 452611 formulas |
| S07 | Production | No INDIRECT, OFFSET, volatile functions, macros or external links; formulas within Excel length | PASS | longest formula 1561 characters |
| S08 | Production | Cross-sheet ranges cover the full capacity of their source | PASS |  |
| S09 | Production | Dropdowns use table references; no COUNTA ranges | PASS | 169 list validations, 26 table-based names |
| S10 | Production | Same-row calculations read only columns to their left | PASS |  |
| S11 | Production | Mandated capacities met, none below V2, every calculation path matches its source | PASS |  |
| S12 | Production | Regression assertions exist only in DEMO and feed nothing | PASS |  |
| S13 | Production | Production holds no records or business assumptions | PASS | Only units, generic categories and structural defaults |
| S14 | Production | DEMO and Production share identical formulas on every common sheet | PASS | 115 common sheets |

178 black calculation columns read another sheet or a named control directly, mostly month indexes, effective dates and block parameters. They are listed in `results_structural.json`.

## Numerical tests

| ID | Area | Case | Assertions | Seconds | Result |
|---|---|---|---|---|---|
| N01 | Original regression | Unmodified DEMO workbook against spec section 11 | 95 | 16.1 | PASS |
| N02 | ID and rename | Rename every master record | 9 | 16.1 | PASS |
| N03 | Sorting and sparse rows | Reverse every input table and insert blank rows | 7 | 18.1 | PASS |
| N04 | Duplicate ID and invalid FK | Duplicate sales ID, unknown material, unknown scenario, negative quantity | 10 | 17.0 | PASS |
| N05 | Recipe versions and effective dates | Tea recipe v2, new tea price and new selling price from February | 9 | 20.2 | PASS |
| N06 | Unit conversion | Buy in kg, stock in g, consume in g; buy tea by the dozen | 8 | 18.1 | PASS |
| N07 | Four-flavour assortment | Activate the four-flavour box mutation | 14 | 15.6 | PASS |
| N08 | Capacity boundaries | Fill sales 800, production 400, shifts 400, purchases 400, keys 800, OPEX 200, materials 40, recipe lines 100, packaging 50 | 16 | 18.2 | PASS |
| N09 | Capacity boundaries | Entry below the last row; fifth product in one SKU | 7 | 17.2 | PASS |
| N10 | Shared session payroll | One 5-hour shift shared by strawberry and matcha | 10 | 16.7 | PASS |
| N11 | Pool disposal | Second supply pool in the same month disposes its own surplus | 5 | 18.3 | PASS |
| N12 | Pool shortage | Sales in an empty pool cannot use another pool's surplus | 7 | 16.1 | PASS |
| N13 | Multi-month weighted average | Activate April and carry inventory at mixed prices | 14 | 15.7 | PASS |
| N14 | Scenario inheritance | Upside: own OPEX and sales, inherited production, record-level overrides | 9 | 15.1 | PASS |
| N15 | Scenario inheritance | Upside overrides leave Base unchanged | 7 | 15.1 | PASS |
| N16 | Scenario inheritance | Downside with its own asset and loan | 7 | 16.7 | PASS |
| N17 | Months 12, 13, 36 and annual reconciliation | Activity in months 12, 13 and 36 | 34 | 15.6 | PASS |
| N18 | Start and duration | Start one month earlier (pre-opening), 13 months, June year end | 13 | 16.1 | PASS |
| N19 | Start and duration | Two-month horizon totals from spec 11.5 | 6 | 16.5 | PASS |
| N20 | Start and duration | Plan rows outside a shortened horizon are rejected | 5 | 17.1 | PASS |
| N21 | Historical references | Deactivate material, recipe, product, role and SKU after their use | 13 | 17.1 | PASS |
| N22 | Historical references | Use on or after deactivation is rejected | 10 | 17.6 | PASS |
| N23 | Coverage | Same number of keys, wrong pool for one product | 6 | 19.1 | PASS |
| N24 | Coverage | Tampered calculation row with the right ID but wrong month | 4 | 17.6 | PASS |
| N25 | Spec 12.3 | Add $20 strawberry payroll | 8 | 17.0 | PASS |
| N26 | Spec 12.3 | Fixed overhead 72 | 5 | 18.1 | PASS |
| N27 | Spec 12.3 | Yield 70% causes shortage | 7 | 16.6 | PASS |
| N28 | Spec 12.3 | Yield 70% with reduced approved sales | 4 | 16.6 | PASS |
| N29 | Spec 12.3 | Collect wholesale in month 1 | 6 | 15.6 | PASS |
| N30 | Component recipes | Double component batch output; change ingredient; scale a recipe | 10 | 16.1 | PASS |
| N31 | Invalid inputs | Missing price, incompatible unit, circular component, missing composition, overlap | 11 | 15.6 | PASS |
| N32 | Invalid inputs | Zero yield and confirmed zero price | 7 | 15.6 | PASS |
| N33 | Operations mutations | Price, session overhead, capacity, abnormal loss, made to order, new SKU | 14 | 14.5 | PASS |
| N34 | Finance mutations | Tax, AP lag, processor lag, CAPEX, loans, owner funding, opening balances | 20 | 14.5 | PASS |
| N35 | Zero activity | Zero production with payroll; negative cash | 7 | 16.1 | PASS |
| P01 | Production readiness | Unmodified Production template | 8 | 14.0 | PASS |
| P02 | Production readiness | Confirmed zeros and no sales | 3 | 15.7 | PASS |
| P03 | Production readiness | Fixture entered into Production gives identical results | 7 | 17.2 | PASS |
| P04 | Production readiness | Blank minimum cash, unconfirmed yield, DEMO record | 7 | 15.2 | PASS |

## Assertions

### N01 Unmodified DEMO workbook against spec section 11

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Overall readiness | READY | READY | PASS |
| Max BS difference, every month | 0 | 0 | PASS |
| Max COGS reconciliation, every month | 0 | 0 | PASS |
| M1 rev | 374 | 374 | PASS |
| M1 cogs | 288 | 288 | PASS |
| M1 gp | 86 | 86 | PASS |
| M1 ox | 30 | 30 | PASS |
| M1 ebit | 56 | 56 | PASS |
| M1 ebitda | 56 | 56 | PASS |
| M1 ni | 56 | 56 | PASS |
| M1 oc | 1000 | 1000 | PASS |
| M1 cfo | -124 | -124 | PASS |
| M1 ncc | -124 | -124 | PASS |
| M1 cash | 876 | 876 | PASS |
| M1 ar | 180 | 180 | PASS |
| M1 ta | 1056 | 1056 | PASS |
| M1 tl | 0 | 0 | PASS |
| M1 eq | 1000 | 1000 | PASS |
| M1 re | 56 | 56 | PASS |
| M1 te | 1056 | 1056 | PASS |
| M1 uf | 10 | 10 | PASS |
| M1 sc | 229.8222 | 229.8222 | PASS |
| M1 dc | 41.1778 | 41.1778 | PASS |
| M1 sp | 7 | 7 | PASS |
| M2 rev | 0 | 0 | PASS |
| M2 cogs | 60 | 60 | PASS |
| M2 uf | 60 | 60 | PASS |
| M2 gp | -60 | -60 | PASS |
| M2 ox | 30 | 30 | PASS |
| M2 dep | 10 | 10 | PASS |
| M2 ebit | -100 | -100 | PASS |
| M2 ebitda | -90 | -90 | PASS |
| M2 int | 1.2 | 1.2 | PASS |
| M2 ni | -101.2 | -101.2 | PASS |
| M2 oc | 876 | 876 | PASS |
| M2 cfo | 88.8 | 88.8 | PASS |
| M2 cfi | -60 | -60 | PASS |
| M2 cff | 120 | 120 | PASS |
| M2 ncc | 148.8 | 148.8 | PASS |
| M2 cash | 1,024.8 | 1,024.8 | PASS |
| M2 ar | 0 | 0 | PASS |
| M2 nfa | 50 | 50 | PASS |
| M2 ta | 1,074.8 | 1,074.8 | PASS |
| M2 tl | 120 | 120 | PASS |
| M2 eq | 1000 | 1000 | PASS |
| M2 re | -45.2 | -45.2 | PASS |
| M2 te | 954.8 | 954.8 | PASS |
| M2 tle | 1,074.8 | 1,074.8 | PASS |
| M3 cash | 923.6 | 923.6 | PASS |
| M1 collections | 194 | 194 | PASS |
| M1 incurred | 281 | 281 | PASS |
| M1 payroll | 110 | 110 | PASS |
| M1 closing inventory | 0 | 0 | PASS |
| OK-001 sq | 54 | 54 | PASS |
| OK-001 dq | 6 | 6 | PASS |
| OK-001 sold | 44 | 44 | PASS |
| OK-001 disp | 10 | 10 | PASS |
| OK-001 dm | 60 | 60 | PASS |
| OK-001 dl | 60 | 60 | PASS |
| OK-001 voh | 12 | 12 | PASS |
| OK-001 foh | 30 | 30 | PASS |
| OK-001 pk | 5.4 | 5.4 | PASS |
| OK-001 al | 167.4 | 167.4 | PASS |
| OK-001 u | 3.1 | 3.1 | PASS |
| OK-002 sq | 36 | 36 | PASS |
| OK-002 dq | 4 | 4 | PASS |
| OK-002 sold | 32 | 32 | PASS |
| OK-002 disp | 4 | 4 | PASS |
| OK-002 dm | 20 | 20 | PASS |
| OK-002 dl | 40 | 40 | PASS |
| OK-002 voh | 8 | 8 | PASS |
| OK-002 foh | 20 | 20 | PASS |
| OK-002 pk | 3.6 | 3.6 | PASS |
| OK-002 al | 91.6 | 91.6 | PASS |
| OK-002 u | 2.5444 | 2.5444 | PASS |
| OK-003 sq | 10 | 10 | PASS |
| OK-003 dq | 0 | 0 | PASS |
| OK-003 sold | 10 | 10 | PASS |
| OK-003 disp | 0 | 0 | PASS |
| OK-003 dm | 2 | 2 | PASS |
| OK-003 dl | 10 | 10 | PASS |
| OK-003 voh | 0 | 0 | PASS |
| OK-003 foh | 0 | 0 | PASS |
| OK-003 pk | 0 | 0 | PASS |
| OK-003 al | 12 | 12 | PASS |
| OK-003 u | 1.2 | 1.2 | PASS |
| FOH rate | 0.5 | 0.5 | PASS |
| FOH allocated | 50 | 50 | PASS |
| Component unit cost | 0.15 | 0.15 | PASS |
| One batch = ten units | 1.5 | 1.5 | PASS |
| DEMO Regression all pass | 17 | 17 | PASS |
| Channel profitability = EBIT | -124 | -124 | PASS |
| Gross margin ratio | 0.2299 | 0.2299 | PASS |
| Zero-sales margin N/A | N/A | N/A | PASS |

### N02 Rename every master record

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Overall readiness | READY | READY | PASS |
| Revenue | 374 | 374 | PASS |
| COGS | 288 | 288 | PASS |
| NI | 56 | 56 | PASS |
| Cash M1 | 876 | 876 | PASS |
| Cash M3 | 923.6 | 923.6 | PASS |
| New name flows through | Renamed MAT-GF | Renamed MAT-GF | PASS |
| P&L channel label | Renamed CH-RETAIL | Renamed CH-RETAIL | PASS |

### N03 Reverse every input table and insert blank rows

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Overall readiness | READY | READY | PASS |
| Revenue | 374 | 374 | PASS |
| COGS | 288 | 288 | PASS |
| NI | 56 | 56 | PASS |
| Cash M1 | 876 | 876 | PASS |
| Cash M3 | 923.6 | 923.6 | PASS |

### N04 Duplicate sales ID, unknown material, unknown scenario, negative quantity

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Overall readiness | NOT READY | NOT READY | PASS |
| P&L blocked | NOT READY | NOT READY | PASS |
| Balance sheet blocked | NOT READY | NOT READY | PASS |
| CHK-DATA | FAIL | FAIL | PASS |
| CHK-SCN | FAIL | FAIL | PASS |
| Duplicate | DUPLICATE ID | DUPLICATE ID | PASS |
| Invalid FK | INVALID MATERIAL ID | INVALID MATERIAL ID | PASS |
| Negative | INVALID AMOUNT | INVALID AMOUNT | PASS |
| Operations blocked | NOT READY | NOT READY | PASS |

### N05 Tea recipe v2, new tea price and new selling price from February

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Overall readiness | READY | READY | PASS |
| M1 version | RCP-TEA-v1 | RCP-TEA-v1 | PASS |
| M2 version | RCP-TEA-v2 | RCP-TEA-v2 | PASS |
| M1 revenue | 374 | 374 | PASS |
| M1 COGS | 288 | 288 | PASS |
| M2 revenue | 40 | 40 | PASS |
| M2 DM | 10 | 10 | PASS |
| M2 DL | 15 | 15 | PASS |

### N06 Buy in kg, stock in g, consume in g; buy tea by the dozen

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Overall readiness | READY | READY | PASS |
| Cost per g | 0.025 | 0.025 | PASS |
| kg to g line | 10 | 10 | PASS |
| Receipt g | 600 | 600 | PASS |
| Dozen receipt | 12 | 12 | PASS |
| COGS unchanged | 288 | 288 | PASS |
| Inventory left | 0.4 | 0.4 | PASS |

### N07 Activate the four-flavour box mutation

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Overall readiness | READY | READY | PASS |
| Max BS difference, every month | 0 | 0 | PASS |
| Max COGS reconciliation, every month | 0 | 0 | PASS |
| Components | 4 | 4 | PASS |
| Expanded products | 4 | 4 | PASS |
| OK-001 sold | 34 | 34 | PASS |
| OK-002 sold | 22 | 22 | PASS |
| OK-008 sold | 10 | 10 | PASS |
| OK-009 sold | 10 | 10 | PASS |
| Above capacity FOH rate | 0.4615 | 0.4615 | PASS |
| Box cost | 110.356 | 110.356 | PASS |
| Custard DM | 9.75 | 9.75 | PASS |
| COGS | 345.35 | 345.35 | PASS |

### N08 Fill sales 800, production 400, shifts 400, purchases 400, keys 800, OPEX 200, materials 40, recipe lines 100, packaging 50

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Overall readiness | READY | READY | PASS |
| Max BS difference, every month | 0 | 0 | PASS |
| Max COGS reconciliation, every month | 0 | 0 | PASS |
| Sales row 800 | SP-F799 | SP-F799 | PASS |
| Expansion of row 800 | SP-F799 | SP-F799 | PASS |
| Production row 400 | PP-F399 | PP-F399 | PASS |
| Key row 800 | OK-F799 | OK-F799 | PASS |
| Material 40 month 36 | MAT-39 | MAT-39 | PASS |
| Recipe line 100 | 796 | 796 | PASS |
| Packaging line 50 | PK-F49 | PK-F49 | PASS |
| Revenue | 2723 | 2723 | PASS |
| Payroll | 497 | 497 | PASS |
| Tea receipts | 1105 | 1105 | PASS |
| OPEX | 221 | 221 | PASS |
| COGS | 74,831.2 | 74,831.2 | PASS |

### N09 Entry below the last row; fifth product in one SKU

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Overall readiness | NOT READY | NOT READY | PASS |
| P&L blocked | NOT READY | NOT READY | PASS |
| Balance sheet blocked | NOT READY | NOT READY | PASS |
| CHK-COV | FAIL | FAIL | PASS |
| Overflow | CAPACITY EXCEEDED | CAPACITY EXCEEDED | PASS |
| Fifth product | TOO MANY COMPONENTS | TOO MANY COMPONENTS | PASS |

### N10 One 5-hour shift shared by strawberry and matcha

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Overall readiness | READY | READY | PASS |
| Revenue | 374 | 374 | PASS |
| COGS | 288 | 288 | PASS |
| NI | 56 | 56 | PASS |
| Cash M1 | 876 | 876 | PASS |
| Cash M3 | 923.6 | 923.6 | PASS |
| Strawberry share | 60 | 60 | PASS |
| Matcha share | 40 | 40 | PASS |
| Total payroll | 110 | 110 | PASS |

### N11 Second supply pool in the same month disposes its own surplus

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Overall readiness | READY | READY | PASS |
| Pool 1 disposal | 10 | 10 | PASS |
| Pool 2 disposal | 9 | 9 | PASS |
| Pool 2 disposal cost | 17.9 | 17.9 | PASS |

### N12 Sales in an empty pool cannot use another pool's surplus

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Overall readiness | NOT READY | NOT READY | PASS |
| P&L blocked | NOT READY | NOT READY | PASS |
| Balance sheet blocked | NOT READY | NOT READY | PASS |
| CHK-QTY | FAIL | FAIL | PASS |
| Shortage in pool 2 | 5 | 5 | PASS |
| Surplus in pool 1 | 30 | 30 | PASS |

### N13 Activate April and carry inventory at mixed prices

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Overall readiness | READY | READY | PASS |
| Max BS difference, every month | 0 | 0 | PASS |
| Max COGS reconciliation, every month | 0 | 0 | PASS |
| M1 rate | 0.25 | 0.25 | PASS |
| M1 COGS | 288 | 288 | PASS |
| M3 inventory | 5 | 5 | PASS |
| M4 opening | 20 | 20 | PASS |
| M4 weighted rate | 0.5 | 0.5 | PASS |
| M4 closing value | 8 | 8 | PASS |
| M4 strawberry DM | 25 | 25 | PASS |
| M4 disposal | 2 | 2 | PASS |
| M4 revenue | 74 | 74 | PASS |
| M4 COGS | 70.8 | 70.8 | PASS |

### N14 Upside: own OPEX and sales, inherited production, record-level overrides

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Overall readiness | READY | READY | PASS |
| Production inherits | INHERITS BASE | INHERITS BASE | PASS |
| OPEX own | OWN PLAN | OWN PLAN | PASS |
| Overridden price | 6 | 6 | PASS |
| Inherited price | 4 | 4 | PASS |
| Revenue | 394 | 394 | PASS |
| Payroll | 60.5 | 60.5 | PASS |
| OPEX | 20 | 20 | PASS |

### N15 Upside overrides leave Base unchanged

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Overall readiness | READY | READY | PASS |
| Revenue | 374 | 374 | PASS |
| COGS | 288 | 288 | PASS |
| NI | 56 | 56 | PASS |
| Cash M1 | 876 | 876 | PASS |
| Cash M3 | 923.6 | 923.6 | PASS |

### N16 Downside with its own asset and loan

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Overall readiness | READY | READY | PASS |
| Max BS difference, every month | 0 | 0 | PASS |
| Max COGS reconciliation, every month | 0 | 0 | PASS |
| OPEX | 50 | 50 | PASS |
| Depreciation | 5 | 5 | PASS |
| Debt | 150 | 150 | PASS |

### N17 Activity in months 12, 13 and 36

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Overall readiness | READY | READY | PASS |
| Max BS difference, every month | 0 | 0 | PASS |
| Max COGS reconciliation, every month | 0 | 0 | PASS |
| M12 revenue | 30 | 30 | PASS |
| M12 COGS | 14 | 14 | PASS |
| M13 revenue | 60 | 60 | PASS |
| M13 COGS | 18 | 18 | PASS |
| M36 revenue | 90 | 90 | PASS |
| M36 COGS | 22 | 22 | PASS |
| Y1 revenue | 404 | 404 | PASS |
| Y2 revenue | 60 | 60 | PASS |
| Y3 revenue | 90 | 90 | PASS |
| Y1 ni | -176.7 | -176.7 | PASS |
| Y2 ni | 41.7 | 41.7 | PASS |
| Y3 ni | 68 | 68 | PASS |
| Total ni | -67 | -67 | PASS |
| Y1 cogs | 422 | 422 | PASS |
| Y2 cogs | 18 | 18 | PASS |
| Y3 cogs | 22 | 22 | PASS |
| Total cogs | 462 | 462 | PASS |
| Y1 cfo | -116.7 | -116.7 | PASS |
| Y2 cfo | 41.7 | 41.7 | PASS |
| Y3 cfo | 68 | 68 | PASS |
| Total cfo | -7 | -7 | PASS |
| Y1 cff | 20 | 20 | PASS |
| Y2 cff | -20 | -20 | PASS |
| Y3 cff | 0 | 0 | PASS |
| Total cff | 0 | 0 | PASS |
| Y1 closing cash | 843.3 | 843.3 | PASS |
| Y2 opening cash | 843.3 | 843.3 | PASS |
| Total assets | 933 | 933 | PASS |
| Annual margin | 0.1661 | 0.1661 | PASS |
| Summary cash | 933 | 933 | PASS |

### N18 Start one month earlier (pre-opening), 13 months, June year end

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Overall readiness | READY | READY | PASS |
| Max BS difference, every month | 0 | 0 | PASS |
| Max COGS reconciliation, every month | 0 | 0 | PASS |
| Pre-opening revenue | 0 | 0 | PASS |
| Pre-opening cash | 1000 | 1000 | PASS |
| M2 revenue | 374 | 374 | PASS |
| M4 cash | 923.6 | 923.6 | PASS |
| M14 blank |  |  | PASS |
| Y1 months | 7 | 7 | PASS |
| Y2 label | FY2027 | FY2027 | PASS |
| Total cash = M13 | 827.3 | 827.3 | PASS |
| Total NI | -192.7 | -192.7 | PASS |

### N19 Two-month horizon totals from spec 11.5

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Overall readiness | READY | READY | PASS |
| Revenue | 374 | 374 | PASS |
| COGS | 348 | 348 | PASS |
| NI | -45.2 | -45.2 | PASS |
| Cash | 1,024.8 | 1,024.8 | PASS |

### N20 Plan rows outside a shortened horizon are rejected

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Overall readiness | NOT READY | NOT READY | PASS |
| P&L blocked | NOT READY | NOT READY | PASS |
| Balance sheet blocked | NOT READY | NOT READY | PASS |
| Outside horizon | OUTSIDE HORIZON | OUTSIDE HORIZON | PASS |

### N21 Deactivate material, recipe, product, role and SKU after their use

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Overall readiness | READY | READY | PASS |
| Revenue | 374 | 374 | PASS |
| COGS | 288 | 288 | PASS |
| NI | 56 | 56 | PASS |
| Cash M1 | 876 | 876 | PASS |
| Cash M3 | 923.6 | 923.6 | PASS |
| Standard readiness | READY | READY | PASS |
| Not offered | No | No | PASS |
| pu historical | HISTORICAL | HISTORICAL | PASS |
| pc historical | HISTORICAL | HISTORICAL | PASS |
| pay historical | HISTORICAL | HISTORICAL | PASS |
| rev historical | HISTORICAL | HISTORICAL | PASS |

### N22 Use on or after deactivation is rejected

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Overall readiness | NOT READY | NOT READY | PASS |
| P&L blocked | NOT READY | NOT READY | PASS |
| Balance sheet blocked | NOT READY | NOT READY | PASS |
| MATERIAL DEACTIVATED | MATERIAL DEACTIVATED | MATERIAL DEACTIVATED | PASS |
| RECIPE DEACTIVATED | RECIPE DEACTIVATED | RECIPE DEACTIVATED | PASS |
| PRODUCT DEACTIVATED | PRODUCT DEACTIVATED | PRODUCT DEACTIVATED | PASS |
| ROLE DEACTIVATED | ROLE DEACTIVATED | ROLE DEACTIVATED | PASS |
| SKU DEACTIVATED | SKU DEACTIVATED | SKU DEACTIVATED | PASS |
| Consumption rejected | 1 | 1 | PASS |

### N23 Same number of keys, wrong pool for one product

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Overall readiness | NOT READY | NOT READY | PASS |
| P&L blocked | NOT READY | NOT READY | PASS |
| Balance sheet blocked | NOT READY | NOT READY | PASS |
| CHK-COV | FAIL | FAIL | PASS |
| Sales coverage | 2 | 2 | PASS |

### N24 Tampered calculation row with the right ID but wrong month

| Check | Expected | Actual | Result |
|---|---|---|---|
| Overall readiness | NOT READY | NOT READY | PASS |
| P&L blocked | NOT READY | NOT READY | PASS |
| Balance sheet blocked | NOT READY | NOT READY | PASS |
| Mismatch | 1 | 1 | PASS |

### N25 Add $20 strawberry payroll

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Overall readiness | READY | READY | PASS |
| Incurred | 301 | 301 | PASS |
| COGS | 308 | 308 | PASS |
| NI | 36 | 36 | PASS |
| Cash | 856 | 856 | PASS |
| Equity | 1036 | 1036 | PASS |
| Fixture assertion fails without affecting readiness | FAIL | FAIL | PASS |

### N26 Fixed overhead 72

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Overall readiness | READY | READY | PASS |
| Allocated | 60 | 60 | PASS |
| Unallocated | 12 | 12 | PASS |
| COGS | 300 | 300 | PASS |

### N27 Yield 70% causes shortage

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Overall readiness | NOT READY | NOT READY | PASS |
| P&L blocked | NOT READY | NOT READY | PASS |
| Balance sheet blocked | NOT READY | NOT READY | PASS |
| Sellable | 42 | 42 | PASS |
| Shortage | 2 | 2 | PASS |
| Validated revenue | NOT READY | NOT READY | PASS |

### N28 Yield 70% with reduced approved sales

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Overall readiness | READY | READY | PASS |
| Revenue | 364 | 364 | PASS |
| Unfulfilled | 10 | 10 | PASS |

### N29 Collect wholesale in month 1

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Overall readiness | READY | READY | PASS |
| AR | 0 | 0 | PASS |
| NI | 56 | 56 | PASS |
| Cash M1 | 1056 | 1056 | PASS |
| Cash M2 | 1,024.8 | 1,024.8 | PASS |

### N30 Double component batch output; change ingredient; scale a recipe

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Unit cost | 0.075 | 0.075 | PASS |
| Ten units | 0.75 | 0.75 | PASS |
| One batch | 1.5 | 1.5 | PASS |
| Scaled recipe | 0.8 | 0.8 | PASS |
| Yield applied once | 0.4 | 0.4 | PASS |
| Overall readiness | NOT READY | NOT READY | PASS |
| P&L blocked | NOT READY | NOT READY | PASS |
| Balance sheet blocked | NOT READY | NOT READY | PASS |
| CHK-INV | FAIL | FAIL | PASS |

### N31 Missing price, incompatible unit, circular component, missing composition, overlap

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Overall readiness | NOT READY | NOT READY | PASS |
| P&L blocked | NOT READY | NOT READY | PASS |
| Balance sheet blocked | NOT READY | NOT READY | PASS |
| MISSING PURCHASE PRICE | MISSING PURCHASE PRICE | MISSING PURCHASE PRICE | PASS |
| INVALID LINE OR UNIT | INVALID LINE OR UNIT | INVALID LINE OR UNIT | PASS |
| INVALID INPUT LINE | INVALID INPUT LINE | INVALID INPUT LINE | PASS |
| NO COMPOSITION | NO COMPOSITION | NO COMPOSITION | PASS |
| PACKAGING SETUP MISMATCH | PACKAGING SETUP MISMATCH | PACKAGING SETUP MISMATCH | PASS |
| OVERLAPPING RECORDS | OVERLAPPING RECORDS | OVERLAPPING RECORDS | PASS |
| Forecast line fails | 1 | 1 | PASS |

### N32 Zero yield and confirmed zero price

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Overall readiness | NOT READY | NOT READY | PASS |
| P&L blocked | NOT READY | NOT READY | PASS |
| Balance sheet blocked | NOT READY | NOT READY | PASS |
| Zero yield | INVALID YIELD | INVALID YIELD | PASS |
| Confirmed zero | CONFIRMED ZERO | CONFIRMED ZERO | PASS |
| Activity dates | OUTSIDE ACTIVITY DATES | OUTSIDE ACTIVITY DATES | PASS |

### N33 Price, session overhead, capacity, abnormal loss, made to order, new SKU

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Overall readiness | READY | READY | PASS |
| Max BS difference, every month | 0 | 0 | PASS |
| Max COGS reconciliation, every month | 0 | 0 | PASS |
| Standard DM | 1.1 | 1.1 | PASS |
| Forecast DM | 66 | 66 | PASS |
| VOH | 30 | 30 | PASS |
| FOH rate | 0.3 | 0.3 | PASS |
| Abnormal | 8.4 | 8.4 | PASS |
| Made to order | 10 | 10 | PASS |
| New SKU revenue | 20 | 20 | PASS |
| Output tax | 2.6 | 2.6 | PASS |
| Fees | 0.765 | 0.765 | PASS |
| COGS | 303.6 | 303.6 | PASS |

### N34 Tax, AP lag, processor lag, CAPEX, loans, owner funding, opening balances

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Overall readiness | READY | READY | PASS |
| Max BS difference, every month | 0 | 0 | PASS |
| Max COGS reconciliation, every month | 0 | 0 | PASS |
| Processor receivable | 113 | 113 | PASS |
| AP | 131.6 | 131.6 | PASS |
| Sales tax payable | 11.2 | 11.2 | PASS |
| COGS incl. non-recoverable tax | 289.8 | 289.8 | PASS |
| EBT | 39.875 | 39.875 | PASS |
| Income tax | 7.975 | 7.975 | PASS |
| Tax payable | 17.975 | 17.975 | PASS |
| CAPEX payable | 60 | 60 | PASS |
| No depreciation before service | 10 | 10 | PASS |
| Gain | 10 | 10 | PASS |
| Long-term debt | 100 | 100 | PASS |
| Fee expense | 6 | 6 | PASS |
| Level principal | 9.4619 | 9.4619 | PASS |
| Equity | 1200 | 1200 | PASS |
| Funding gap | 930.325 | 930.325 | PASS |
| CHK-CASH | FAIL | FAIL | PASS |

### N35 Zero production with payroll; negative cash

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Overall readiness | READY | READY | PASS |
| Max BS difference, every month | 0 | 0 | PASS |
| Max COGS reconciliation, every month | 0 | 0 | PASS |
| Unallocated payroll | 110 | 110 | PASS |
| COGS | 170 | 170 | PASS |
| Cash | -298 | -298 | PASS |

### P01 Unmodified Production template

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Overall readiness | NOT READY | NOT READY | PASS |
| P&L blocked | NOT READY | NOT READY | PASS |
| Balance sheet blocked | NOT READY | NOT READY | PASS |
| CHK-ASM | FAIL | FAIL | PASS |
| CHK-OPEN | FAIL | FAIL | PASS |
| Missing burden | MISSING | MISSING | PASS |
| Missing tax | MISSING | MISSING | PASS |

### P02 Confirmed zeros and no sales

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Overall readiness | READY | READY | PASS |
| Revenue | 0 | 0 | PASS |

### P03 Fixture entered into Production gives identical results

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Overall readiness | READY | READY | PASS |
| Revenue | 374 | 374 | PASS |
| COGS | 288 | 288 | PASS |
| NI | 56 | 56 | PASS |
| Cash M1 | 876 | 876 | PASS |
| Cash M3 | 923.6 | 923.6 | PASS |

### P04 Blank minimum cash, unconfirmed yield, DEMO record

| Check | Expected | Actual | Result |
|---|---|---|---|
| No formula errors | 0 | 0 | PASS |
| Overall readiness | NOT READY | NOT READY | PASS |
| P&L blocked | NOT READY | NOT READY | PASS |
| Balance sheet blocked | NOT READY | NOT READY | PASS |
| CHK-DEMO | FAIL | FAIL | PASS |
| Blank | MISSING | MISSING | PASS |
| Unconfirmed | NOT CONFIRMED | NOT CONFIRMED | PASS |
