# Atelier Mochi Layout Prototype v4 - Worksheet Register

Status: ILLUSTRATIVE layout acceptance only (DEMO data). Not the V2 migration; no new accounting functionality; no VBA.

Workbook: `Atelier_Mochi_Layout_Prototype_v4.xlsx` (SHA-256 `935e84a7438393dda385183bcfa58ba1fc2a3805dd4c79b69cb531e5d5010de3`).

## Principles

- **One Sheet, One Table.** Every worksheet (visible, hidden or very hidden) holds exactly one logical table. Allowed besides the table: title, short notes above it, group row and unit row.
- **One Table, One Purpose. One Row, One Record. One Column, One Attribute or one calculation step.**
- **One Input, One Source of Truth.** A fact is typed once, on its Master. Everything else selects an ID from a dropdown or retrieves by ID.
- Strict class separation: DATA (typed inputs and masters), CALC (formulas only), OUTPUT (reconciliation), SUPPORT (controls, categories, units), GUIDE (documentation).
- Colours: inputs blue `#0000FF`, cross-sheet retrievals green `#008000`, local calculations black `#000000`; yellow fill = illustrative ASSUMPTION.

40 worksheets: 15 CALC, 17 DATA, 4 GUIDE, 1 OUTPUT, 3 SUPPORT. No hidden sheets, rows or columns.

## Register

The same register is the **Navigation** sheet of the workbook (hyperlinked). Upstream sheets are derived from formulas, named controls (`Ctl_*`), ID/unit/month ranges (`Rng_*`), category blocks (`Cat_*`) and dropdown sources, and the verifier re-derives them independently.

| # | Worksheet | Class | Table name | Purpose | Row granularity | Primary key | Upstream sheets | Dropdown sources (named ranges) | Logical tables |
|---|---|---|---|---|---|---|---|---|---|
| 1 | Start Here | GUIDE | `tblWorkflow` | Operational guide: the input workflow in order, with links to every sheet. | One workflow step | Step | - | - | 1 |
| 2 | User Guide | GUIDE | `tblUserGuide` | Business-owner guide: IDs, dropdowns, colours, what to do when something changes. | One guide topic | Topic | - | - | 1 |
| 3 | Navigation | GUIDE | `tblNavigation` | Worksheet register and hyperlinked navigation index. | One worksheet | Sheet name | - | - | 1 |
| 4 | ID Dictionary | GUIDE | `tblIDDictionary` | Every ID family: prefix, master, creation point, where referenced, assign / select / retrieve / derive. | One entity or key family | Entity | - | - | 1 |
| 5 | Assumptions | SUPPORT | `tblAssumptions` | Controls: scenario, as-of date, forecast start, reporting month, horizon, fiscal-year start. | One control | Control ID | Category Master, Forecast Calendar | Cat_Scenario, Rng_ForecastMonth | 1 |
| 6 | Category Master | SUPPORT | `tblCategoryMaster` | Allowed values of every enumerated field (replaces List Codes). Source of dropdowns. | One allowed value of one category | Category + Allowed Value | - | - | 1 |
| 7 | Unit Conversion Master | SUPPORT | `tblUnitConversion` | Units, dimension, base unit and conversion factor (replaces List Units). Source of dropdowns and conversions. | One unit | Unit | Category Master | Cat_MeasurementDimension | 1 |
| 8 | Forecast Calendar | CALC | `tblForecastCalendar` | 36 forecast periods derived from the forecast start month, horizon and fiscal-year start (replaces List Months). | One forecast period | Forecast Month | Assumptions | - | 1 |
| 9 | Supplier Master | DATA | `tblSuppliers` | Suppliers. | One supplier | Supplier ID | Category Master | Cat_Status | 1 |
| 10 | Ingredients Master | DATA | `tblMaterials` | Materials: type, purchase unit, package content, usable yield, default supplier. Base unit and conversion are derived. | One material | Material ID | Category Master, Unit Conversion Master, Supplier Master | Cat_DataStatus, Cat_MaterialType, Cat_Status, Rng_SupplierID, Rng_Unit | 1 |
| 11 | Supplier Price Master | DATA | `tblPriceRecords` | Effective-dated supplier price records. Blank price = missing; 0 = confirmed zero. | One price record | Price Record Key (derived) | Category Master, Supplier Master, Ingredients Master | Cat_Scenario, Cat_Status, Rng_MaterialID, Rng_SupplierID | 1 |
| 12 | Price Applicability Calc | CALC | `tblPriceApplicability` | Flags which price record applies (date, scenario, active, supplier). | One price record | Price Record Key | Assumptions, Ingredients Master, Supplier Price Master | - | 1 |
| 13 | Material Unit Cost | CALC | `tblMaterialUnitCost` | Applicable price and cost per purchase / base / usable base unit. | One material | Material ID | Ingredients Master, Price Applicability Calc | - | 1 |
| 14 | Recipe Register | DATA | `tblRecipeRegister` | Recipes: type, batch output, version, validity. | One recipe | Recipe ID | Category Master, Unit Conversion Master | Cat_RecipeType, Cat_Scenario, Cat_Status, Rng_Unit | 1 |
| 15 | Recipe Composition | DATA | `tblRecipeComposition` | Recipe input lines: parent recipe ID, input type, input ID (type-dependent dropdown), quantity, unit. | One recipe input line | Recipe Line Key (derived) | Category Master, Unit Conversion Master, Ingredients Master, Recipe Register | Cat_InputType, Cat_Status, Rng_MaterialID, Rng_RecipeID, Rng_Unit | 1 |
| 16 | Recipe Line Cost | CALC | `tblRecipeLineCost` | Costs each composition line (ingredient or component). | One recipe input line | Recipe Line Key | Assumptions, Material Unit Cost, Recipe Register, Recipe Composition, Recipe Unit Cost | - | 1 |
| 17 | Recipe Unit Cost | CALC | `tblRecipeUnitCost` | Recipe cost per batch and per output unit (one component nesting level). | One recipe | Recipe ID | Recipe Register, Recipe Line Cost | - | 1 |
| 18 | Physical Product Master | DATA | `tblPhysicalProducts` | Physical products: finished recipe, production policy, standard yield. | One physical product | Physical Product ID | Category Master, Recipe Register | Cat_InventoryPolicy, Cat_ProductionMethod, Cat_Status, Rng_RecipeID | 1 |
| 19 | Selling SKU Master | DATA | `tblSellingSKUs` | Selling SKUs: what the customer buys. SKU type is derived from the composition. | One selling SKU | Selling SKU ID | Category Master, Unit Conversion Master, SKU Composition | Cat_Status, Rng_Unit | 1 |
| 20 | SKU Composition | DATA | `tblSKUComposition` | Physical products inside each selling SKU (four-piece box = 2 + 2). | One SKU contents line | SKU Line Key (derived) | Category Master, Physical Product Master, Selling SKU Master | Cat_Status, Rng_ProductID, Rng_SKUID | 1 |
| 21 | Packaging Composition | DATA | `tblPackagingComposition` | Packaging materials: target type, target ID (type-dependent dropdown), material, quantity. Stage and driver are derived. | One packaging line | Packaging Line Key (derived) | Category Master, Unit Conversion Master, Ingredients Master, Physical Product Master, Selling SKU Master | Cat_Status, Cat_TargetType, Rng_MaterialID, Rng_ProductID, Rng_SKUID, Rng_Unit | 1 |
| 22 | Sales Channel Master | DATA | `tblChannels` | Sales channels. | One channel | Channel ID | Category Master | Cat_Status | 1 |
| 23 | Activity Master | DATA | `tblActivities` | Events and activities. | One event / activity | Activity ID | Category Master | Cat_ActivityType, Cat_Status | 1 |
| 24 | Supply Pool Master | DATA | `tblSupplyPools` | Supply pools (one per selling day, or a labelled monthly approximation). | One supply pool | Supply Pool ID | Category Master, Activity Master | Cat_PoolGranularity, Cat_Status, Rng_ActivityID | 1 |
| 25 | Labour Master | DATA | `tblLabourRoles` | Labour roles: base wage, employer burden; loaded wage is derived (illustrative assumptions). | One labour role | Labour ID | Category Master | Cat_Status | 1 |
| 26 | Monthly Production Drivers | DATA | `tblMonthlyPools` | Monthly planned hours, fixed overhead pool, normal capacity by labour role (illustrative assumptions). | One month, scenario | Month-Scenario Key (derived) | Category Master, Forecast Calendar, Labour Master | Cat_Scenario, Rng_ForecastMonth, Rng_LabourID | 1 |
| 27 | Standard Product Drivers | DATA | `tblProductDrivers` | Standard labour hours and variable overhead per gross unit (illustrative assumptions). | One physical product | Physical Product ID | Physical Product Master | Rng_ProductID | 1 |
| 28 | Production Plan | DATA | `tblProductionPlan` | Gross production and abnormal loss by month, event, product. | One production plan line | Operational Key (derived) | Category Master, Forecast Calendar, Physical Product Master, Activity Master, Supply Pool Master | Cat_Scenario, Cat_Status, Rng_ActivityID, Rng_ForecastMonth, Rng_PoolID, Rng_ProductID | 1 |
| 29 | Sales Plan | DATA | `tblSalesPlan` | Requested and approved selling quantity by month, event, channel, SKU. | One sales plan line | Month + Event + Channel + SKU | Category Master, Forecast Calendar, Selling SKU Master, Sales Channel Master, Activity Master, Supply Pool Master | Cat_Scenario, Cat_Status, Rng_ActivityID, Rng_ChannelID, Rng_ForecastMonth, Rng_PoolID, Rng_SKUID | 1 |
| 30 | Monthly Production Quantity | CALC | `tblMonthlyProductionQty` | Reporting-month gross production, abnormal loss and labour-hour base per product. | One physical product | Product ID | Assumptions, Physical Product Master, Standard Product Drivers, Production Plan | - | 1 |
| 31 | Monthly Cost Pools | CALC | `tblMonthlyCostPools` | Reporting-month payroll, overhead pool, absorption base, absorbed and unabsorbed overhead. | One reporting month | Month-Scenario Key | Assumptions, Labour Master, Monthly Production Drivers, Monthly Production Quantity | - | 1 |
| 32 | Standard UPC | CALC | `tblStandardUPC` | Standard gross manufacturing unit cost per physical product. | One physical product | Product ID | Recipe Unit Cost, Physical Product Master, Standard Product Drivers, Monthly Cost Pools | - | 1 |
| 33 | Forecast UPC | CALC | `tblForecastUPC` | Forecast gross manufacturing unit cost per physical product for the reporting month. | One physical product | Product ID | Recipe Unit Cost, Physical Product Master, Standard Product Drivers, Monthly Production Quantity, Monthly Cost Pools | - | 1 |
| 34 | Packaging Cost Calc | CALC | `tblPackagingLineCost` | Packaging line costing for both stages with unit conversion. | One packaging line | Packaging Line Key | Unit Conversion Master, Material Unit Cost, Packaging Composition | - | 1 |
| 35 | Sellable Unit Cost | CALC | `tblSellableUnitCost` | Applicable yield, production-stage packaging, standard and forecast sellable UPC. | One physical product | Product ID | Physical Product Master, Monthly Production Quantity, Standard UPC, Forecast UPC, Packaging Cost Calc | - | 1 |
| 36 | Sales Quantity Expansion | CALC | `tblCogsComposition` | Approved selling quantity x SKU composition = physical units sold. | One SKU contents line | SKU Line Key | Assumptions, SKU Composition, Sales Plan | - | 1 |
| 37 | Product Quantity Calc | CALC | `tblCogsQuantity` | Gross, abnormal, normal defects, sellable, sold, disposed, shortage per product. | One physical product | Product ID | Physical Product Master, Sellable Unit Cost, Sales Quantity Expansion | - | 1 |
| 38 | Product COGS Calc | CALC | `tblCogsProductCost` | Sold manufacturing, disposal and abnormal-loss costs per product (UPC retrieved). | One physical product | Product ID | Physical Product Master, Sellable Unit Cost, Product Quantity Calc | - | 1 |
| 39 | Sale Packaging Calc | CALC | `tblCogsSkuPackaging` | Sale-stage packaging cost per selling SKU. | One selling SKU | Selling SKU ID | Assumptions, Selling SKU Master, Sales Plan, Packaging Cost Calc | - | 1 |
| 40 | COGS Summary | OUTPUT | `tblCogsSummary` | Company-level COGS reconciliation for the reporting month. | One reconciliation line | Line | Assumptions, Forecast Calendar, Sales Plan, Monthly Cost Pools, Packaging Cost Calc, Sellable Unit Cost, Product Quantity Calc, Product COGS Calc, Sale Packaging Calc | - | 1 |

## Changes from v3

| v3 | v4 |
|---|---|
| List Codes (all enumerations) | **Category Master** (Category, Allowed Value, Description) |
| List Units | **Unit Conversion Master** (Unit, Measurement Dimension, Base Unit, Conversion Factor) |
| List Months (typed) | **Forecast Calendar** (CALC; 36 months derived from forecast start, horizon and fiscal-year start) |
| List Recipe Inputs | removed; the Input ID dropdown is `IF(Input Type="Ingredient", Rng_MaterialID, Rng_RecipeID)` |
| List Packaging Targets | removed; the Target ID dropdown is `IF(Target Type="Physical Product", Rng_ProductID, Rng_SKUID)` |
| (none) | **User Guide** sheet: business-owner guide inside the workbook |
| 41 worksheets | 40 worksheets (see the list consolidation summary) |

## Conventions

- Each sheet: B1 title, B2 class and purpose, B3 colour legend, B4 back-link to Navigation (Navigation links to Start Here), optional notes, then the table (group row, unit row, header row, data rows).
- Left-to-right calculation: retrieve (green) then calculate (black) inside a row; a calculation needing another granularity retrieves its result by ID from that sheet.
- Names and IDs are always in separate columns. No `Name [ID]` label and no pick-list label column exists anywhere (verified by an automatic label detector).
- Dropdown sources: only DATA masters (ID columns), Category Master, Unit Conversion Master and the derived Forecast Calendar. No dropdown points at another calc or output sheet.
