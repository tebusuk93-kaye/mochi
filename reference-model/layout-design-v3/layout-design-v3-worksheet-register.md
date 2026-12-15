# Atelier Mochi Layout Prototype v3 - Worksheet Register

Status: ILLUSTRATIVE layout acceptance only (DEMO data). Not the V2 migration; no new accounting functionality.

Workbook: `Atelier_Mochi_Layout_Prototype_v3.xlsx` (SHA-256 `db6b07e8f4befbeb96e5cfac31613f20cd904c98dd46884ee929f5c9995a4e16`).

## Rule

**ONE SHEET, ONE LOGICAL TABLE.** Each worksheet contains exactly one logical table (any structured data or calculation block, whether or not it is a native Excel Table). Allowed on a sheet besides the table: a title, short notes above the table, a multi-level header and a unit row. No stacked tables, no side-by-side tables, no helper / assumption / validation blocks beside or below the table, on visible, hidden or very-hidden sheets. Different record granularities live on different sheets. The previous permission for vertically stacked tables is revoked.

41 worksheets: 14 CALC, 17 DATA, 3 GUIDE, 1 OUTPUT, 6 SUPPORT. No hidden sheets, rows or columns.

## Register

The same register is the **Navigation** sheet of the workbook (hyperlinked). Upstream sheets are derived automatically from formulas, named controls (`Ctl_*`) and dropdown sources, and the verifier re-derives them independently.

| # | Worksheet | Class | Table name | Purpose | Row granularity | Primary key | Upstream sheets | Dropdown sources | Logical tables |
|---|---|---|---|---|---|---|---|---|---|
| 1 | Start Here | GUIDE | `tblWorkflow` | Operational guide: the input workflow in order, with links to every sheet. | One workflow step | Step | - | - | 1 |
| 2 | Navigation | GUIDE | `tblNavigation` | Worksheet register and hyperlinked navigation index. | One worksheet | Sheet name | - | - | 1 |
| 3 | Assumptions | SUPPORT | `tblAssumptions` | General assumptions and controls: scenario, as-of date, forecast start, reporting month. | One control / assumption | Assumption ID | List Codes, List Months | List Codes, List Months | 1 |
| 4 | ID Dictionary | GUIDE | `tblIDDictionary` | Every ID family: owner, creation point, assign / select / retrieve / derive. | One entity or key family | Entity | - | - | 1 |
| 5 | List Codes | SUPPORT | `tblListCodes` | Dropdown source: enumerated code lists (contiguous block per list). | One allowed value of one list | List name + value | - | - | 1 |
| 6 | List Units | SUPPORT | `tblListUnits` | Dropdown source and conversion basis: units, dimension, factor. | One unit | Unit | - | - | 1 |
| 7 | List Months | SUPPORT | `tblListMonths` | Dropdown source: twelve forecast months from the forecast start month. | One forecast month | Forecast month | Assumptions | - | 1 |
| 8 | List Recipe Inputs | SUPPORT | `tblListRecipeInputs` | Dropdown source: ingredients and recipes selectable as recipe inputs, with type and unit. | One selectable input | Input ID | Ingredients Master, Recipe Register | - | 1 |
| 9 | List Packaging Targets | SUPPORT | `tblListPackagingTargets` | Dropdown source: physical products and selling SKUs that packaging can apply to. | One selectable target | Applies-to ID | Physical Product Master, Selling SKU Master | - | 1 |
| 10 | Supplier Master | DATA | `tblSuppliers` | Suppliers. | One supplier | Supplier ID | List Codes | List Codes | 1 |
| 11 | Ingredients Master | DATA | `tblMaterials` | Materials: units, conversion, usable yield, default supplier. | One material | Material ID | List Codes, List Units, Supplier Master | List Codes, List Units, Supplier Master | 1 |
| 12 | Supplier Price Master | DATA | `tblPriceRecords` | Effective-dated supplier price records. Blank price = missing; 0 = confirmed zero. | One price record | Price record ID | List Codes, Supplier Master, Ingredients Master | List Codes, Supplier Master, Ingredients Master | 1 |
| 13 | Price Applicability Calc | CALC | `tblPriceApplicability` | Flags which price record applies (date, scenario, active, supplier). | One price record | Price record ID | Assumptions, Ingredients Master, Supplier Price Master | - | 1 |
| 14 | Material Unit Cost | CALC | `tblMaterialUnitCost` | Applicable price and cost per purchase / base / usable base unit. | One material | Material ID | Ingredients Master, Price Applicability Calc | - | 1 |
| 15 | Recipe Register | DATA | `tblRecipeRegister` | Recipes: type, batch output, version, validity. | One recipe | Recipe ID | List Codes, List Units | List Codes, List Units | 1 |
| 16 | Recipe Composition | DATA | `tblRecipeComposition` | Recipe input lines with dropdown parent and input. | One recipe input line | Recipe line ID | List Codes, List Units, List Recipe Inputs, Recipe Register | List Codes, List Units, List Recipe Inputs, Recipe Register | 1 |
| 17 | Recipe Line Cost | CALC | `tblRecipeLineCost` | Costs each composition line (ingredient or component). | One recipe input line | Recipe line ID | Assumptions, Material Unit Cost, Recipe Register, Recipe Composition, Recipe Unit Cost | - | 1 |
| 18 | Recipe Unit Cost | CALC | `tblRecipeUnitCost` | Recipe cost per batch and per output unit (one component nesting level). | One recipe | Recipe ID | Recipe Register, Recipe Line Cost | - | 1 |
| 19 | Physical Product Master | DATA | `tblPhysicalProducts` | Physical products: finished recipe, production policy, standard yield. | One physical product | Physical product ID | List Codes, Recipe Register | List Codes, Recipe Register | 1 |
| 20 | Selling SKU Master | DATA | `tblSellingSKUs` | Selling SKUs: what the customer buys. | One selling SKU | Selling SKU ID | List Codes, SKU Composition | List Codes | 1 |
| 21 | SKU Composition | DATA | `tblSKUComposition` | Physical products inside each selling SKU (four-piece box = 2 + 2). | One SKU contents line | Composition ID | List Codes, Physical Product Master, Selling SKU Master | List Codes, Physical Product Master, Selling SKU Master | 1 |
| 22 | Packaging Composition | DATA | `tblPackagingComposition` | Packaging materials by application stage (production on product, sale on SKU). | One packaging line | Packaging composition ID | List Codes, List Units, List Packaging Targets, Ingredients Master | List Codes, List Units, List Packaging Targets, Ingredients Master | 1 |
| 23 | Sales Channel Master | DATA | `tblChannels` | Sales channels. | One channel | Channel ID | List Codes | List Codes | 1 |
| 24 | Activity Master | DATA | `tblActivities` | Events and activities. | One event / activity | Activity ID | List Codes | List Codes | 1 |
| 25 | Supply Pool Master | DATA | `tblSupplyPools` | Supply pools (one per selling day, or a labelled monthly approximation). | One supply pool | Supply pool ID | List Codes, Activity Master | List Codes, Activity Master | 1 |
| 26 | Labour Master | DATA | `tblLabourRoles` | Labour roles and wages (illustrative assumptions). | One labour role | Labour role ID | - | - | 1 |
| 27 | Monthly Production Drivers | DATA | `tblMonthlyPools` | Monthly planned hours, fixed overhead pool, normal capacity (illustrative assumptions). | One month and scenario | Month-scenario key | List Codes, List Months, Labour Master | List Codes, List Months, Labour Master | 1 |
| 28 | Standard Product Drivers | DATA | `tblProductDrivers` | Standard labour hours and variable overhead per gross unit (illustrative assumptions). | One physical product | Physical product ID | Physical Product Master | Physical Product Master | 1 |
| 29 | Production Plan | DATA | `tblProductionPlan` | Gross production and abnormal loss by month, event, product. | One production plan line | Production plan ID | List Codes, List Months, Physical Product Master, Activity Master, Supply Pool Master | List Codes, List Months, Physical Product Master, Activity Master, Supply Pool Master | 1 |
| 30 | Sales Plan | DATA | `tblSalesPlan` | Human-readable sales plan: requested and approved selling quantity. | One sales plan line | Sales plan ID | List Codes, List Months, Selling SKU Master, Sales Channel Master, Activity Master, Supply Pool Master | List Codes, List Months, Selling SKU Master, Sales Channel Master, Activity Master, Supply Pool Master | 1 |
| 31 | Monthly Production Quantity | CALC | `tblMonthlyProductionQty` | Reporting-month gross production, abnormal loss and labour-hour base per product. | One physical product | Product ID | Assumptions, Physical Product Master, Standard Product Drivers, Production Plan | - | 1 |
| 32 | Monthly Cost Pools | CALC | `tblMonthlyCostPools` | Reporting-month payroll, overhead pool, absorption base, absorbed and unabsorbed overhead. | One reporting month | Month-scenario key | Assumptions, Monthly Production Drivers, Monthly Production Quantity | - | 1 |
| 33 | Standard UPC | CALC | `tblStandardUPC` | Standard gross manufacturing unit cost per physical product. | One physical product | Product ID | Recipe Unit Cost, Physical Product Master, Standard Product Drivers, Monthly Cost Pools | - | 1 |
| 34 | Forecast UPC | CALC | `tblForecastUPC` | Forecast gross manufacturing unit cost per physical product for the reporting month. | One physical product | Product ID | Recipe Unit Cost, Physical Product Master, Standard Product Drivers, Monthly Production Quantity, Monthly Cost Pools | - | 1 |
| 35 | Packaging Cost Calc | CALC | `tblPackagingLineCost` | Packaging line costing for both stages with unit conversion. | One packaging composition line | Packaging composition ID | List Units, Material Unit Cost, Packaging Composition | - | 1 |
| 36 | Sellable Unit Cost | CALC | `tblSellableUnitCost` | Applicable yield, production-stage packaging, standard and forecast sellable UPC. | One physical product | Product ID | Physical Product Master, Monthly Production Quantity, Standard UPC, Forecast UPC, Packaging Cost Calc | - | 1 |
| 37 | Sales Quantity Expansion | CALC | `tblCogsComposition` | Approved selling quantity x SKU composition = physical units sold. | One SKU contents line | Composition line | Assumptions, SKU Composition, Sales Plan | - | 1 |
| 38 | Product Quantity Calc | CALC | `tblCogsQuantity` | Gross, abnormal, normal defects, sellable, sold, disposed, shortage per product. | One physical product | Product ID | Physical Product Master, Sellable Unit Cost, Sales Quantity Expansion | - | 1 |
| 39 | Product COGS Calc | CALC | `tblCogsProductCost` | Sold manufacturing, disposal and abnormal-loss costs per product (UPC retrieved). | One physical product | Product ID | Physical Product Master, Sellable Unit Cost, Product Quantity Calc | - | 1 |
| 40 | Sale Packaging Calc | CALC | `tblCogsSkuPackaging` | Sale-stage packaging cost per selling SKU. | One selling SKU | Selling SKU ID | Assumptions, Selling SKU Master, Sales Plan, Packaging Cost Calc | - | 1 |
| 41 | COGS Summary | OUTPUT | `tblCogsSummary` | Company-level COGS reconciliation for the reporting month. | One reconciliation line | Line | Assumptions, Sales Plan, Monthly Cost Pools, Product Quantity Calc, Product COGS Calc, Sale Packaging Calc | - | 1 |

## How the v2 multi-table sheets were split

| v2 sheet (rejected) | v3 sheets (one table each) |
|---|---|
| Ingredients Master (2 tables) | Ingredients Master; Supplier Price Master |
| Material Unit Cost (2 tables) | Price Applicability Calc; Material Unit Cost |
| Recipe Cost (2 tables) | Recipe Line Cost; Recipe Unit Cost |
| Product and SKU Master (4 tables) | Physical Product Master; Selling SKU Master; SKU Composition; Packaging Composition |
| Trading and Events Master (4 tables) | Supplier Master; Sales Channel Master; Activity Master; Supply Pool Master |
| Cost Drivers (3 tables) | Labour Master; Monthly Production Drivers; Standard Product Drivers |
| Unit Production Cost (control block + 4 tables) | Monthly Production Quantity; Monthly Cost Pools; Standard UPC; Forecast UPC; Packaging Cost Calc; Sellable Unit Cost |
| COGS (4 tables + vertical summary) | Sales Quantity Expansion; Product Quantity Calc; Product COGS Calc; Sale Packaging Calc; COGS Summary |
| Start Here (guide + control block) | Start Here (workflow); Assumptions (controls); Navigation (register) |
| Lists (15 code blocks, units, months, pick lists) | List Codes; List Units; List Months; List Recipe Inputs; List Packaging Targets |
| ID Dictionary / Recipe Register / Recipe Composition / Production Plan / Sales Plan (banner or helper blocks) | Same sheet names, one table each; notes moved above the table, controls moved to Assumptions |

## Where each control and helper went

| v2 location | v3 location |
|---|---|
| Start Here scenario / as-of / forecast start / reporting month | Assumptions (named ranges `Ctl_Scenario`, `Ctl_AsOf`, `Ctl_Start`, `Ctl_RepMonth`, `Ctl_RepKey`) |
| Unit Production Cost control and monthly key-value block | Monthly Cost Pools (one row for the reporting month) and Monthly Production Quantity (one row per product) |
| Lists sheet dropdown blocks | List Codes (all enumerations in one contiguous-block table), List Units, List Months |
| Lists pick-list formula blocks | List Recipe Inputs (ingredients + recipes), List Packaging Targets (products + SKUs) |
| Vertical COGS Table 4 | COGS Summary (one row per reconciliation line) |

## Conventions

- Tab colours by class: GUIDE dark green, SUPPORT grey, DATA blue, CALC black, OUTPUT red.
- Each sheet: B1 title, B2 class and purpose, B3 colour legend, B4 back-link to Navigation (Navigation links to Start Here), optional notes, then the table (group row, unit row, header row, data rows).
- Cell colours: input blue `#0000FF`, cross-sheet retrieval green `#008000`, local calculation black `#000000`; yellow fill = illustrative ASSUMPTION.
- Left-to-right calculation: retrieve (green) then calculate (black) inside one row; a calculation that needs another granularity retrieves its result by key from that sheet.
- Dropdown sources are only DATA masters and SUPPORT list sheets; no dropdown points at a calc or output sheet.
