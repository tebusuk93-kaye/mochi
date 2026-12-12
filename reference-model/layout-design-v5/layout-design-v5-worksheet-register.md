# Atelier Mochi Layout Prototype v5 - Worksheet Register

Status: ILLUSTRATIVE layout acceptance (DEMO data). Not the V2 migration; no new accounting functionality; no VBA; no dashboard.

Workbook: `Atelier_Mochi_Layout_Prototype_v5.xlsx` (SHA-256 `59a4e0a309e456ee74b8f80bb1bd20190c99181f39f22a868df18e00a529ebd7`). 41 worksheets: 16 CALC, 17 DATA, 4 GUIDE, 1 OUTPUT, 3 SUPPORT. 3363 formulas, 323 declared Table calculated columns.

## Principles (unchanged from v4)

- **One Sheet, One Table.** Every worksheet (visible, hidden or very hidden) holds exactly one logical table plus a title, notes, group row and unit row. Verified by an automatic scan of every sheet.
- **One Table, One Purpose. One Row, One Record. One Column, One Attribute or one calculation step.**
- **One Input, One Source of Truth.** A fact is typed once on its Master; everything else selects an ID or retrieves by ID. Names and IDs are separate columns; no `Name [ID]` label exists.
- Classes: DATA (typed masters and transactions), CALC (formulas only), OUTPUT, SUPPORT (controls, categories, units), GUIDE. Colours: inputs blue, cross-sheet retrievals green, local calculations black; yellow fill = ASSUMPTION.
- Left-to-right calculation inside a row; every lookup is keyed by ID, so sorting and renaming change nothing.

## What v5 adds to the register

- **Structured ranges.** Every range is an Excel Table reference (`tblX[[Column]]`, `tblX[[#This Row],[Column]]`). No formula, dropdown source or defined name contains an A1 range (checked by SR1/SR2).
- **Coverage Check** (new CALC sheet): row-aligned calculation sheets mirror their master by position; Coverage Check compares record counts for 13 master/calculation pairs and COGS Summary refuses to read OK while any pair is uncovered.
- **Recipe Register is now one row per recipe version**; Recipe Composition lines belong to a version; Recipe Unit Cost shows the version selection.
- **Eligible-record support columns** on each master (derived Rank and ID List columns) feed active-only dropdowns; **Category Master** keeps only user-selectable categories.
- Removed from v4: nothing structural; the sheet count grows from 40 to 41 (Coverage Check).

## Register

Identical to the hyperlinked **Navigation** sheet of the workbook. Upstream sheets are derived from structured references, `Ctl_*` controls, `Rng_*`/`Cat_*` names and dropdown sources; the verifier re-derives them independently (N4). Capacity is the Table's current number of rows (spare blank rows included).

| # | Worksheet | Class | Table name | Purpose | Row granularity | Primary key | Upstream sheets | Dropdown sources | Capacity |
|---|---|---|---|---|---|---|---|---|---|
| 1 | Start Here | GUIDE | `tblWorkflow` | Operational guide: the input workflow in order, with links to every sheet. | One workflow step | Step | - | - | 37 rows |
| 2 | User Guide | GUIDE | `tblUserGuide` | Business-owner guide: IDs, dropdowns, colours, what to do when something changes. | One guide topic | Topic | - | - | 16 rows |
| 3 | Navigation | GUIDE | `tblNavigation` | Worksheet register and hyperlinked navigation index. | One worksheet | Sheet name | - | - | 41 rows |
| 4 | ID Dictionary | GUIDE | `tblIDDictionary` | Every ID family: prefix, master, creation point, where referenced, assign / select / retrieve / derive. | One entity or key family | Entity | - | - | 20 rows |
| 5 | Assumptions | SUPPORT | `tblAssumptions` | Controls: scenario, as-of date, forecast start, reporting month, horizon, fiscal-year start. | One control | Control ID | Category Master, Forecast Calendar | Cat_Scenario, Rng_ForecastMonth | 7 rows |
| 6 | Category Master | SUPPORT | `tblCategoryMaster` | Allowed values of the six user-selectable categories (replaces List Codes). Fixed-policy lists are inline dropdowns; derived categories are formulas. | One allowed value of one category | Category + Allowed Value | - | - | 22 rows |
| 7 | Unit Conversion Master | SUPPORT | `tblUnitConversion` | Units, dimension, base unit and conversion factor (replaces List Units). Source of dropdowns and conversions. | One unit | Unit | - | - | 16 rows |
| 8 | Forecast Calendar | CALC | `tblForecastCalendar` | 36 forecast periods derived from the forecast start month, horizon and fiscal-year start (replaces List Months). | One forecast period | Forecast Month | Assumptions | - | 36 rows |
| 9 | Supplier Master | DATA | `tblSuppliers` | Suppliers. | One supplier | Supplier ID | - | - | 5 rows |
| 10 | Ingredients Master | DATA | `tblMaterials` | Materials: type, purchase unit, package content, usable yield, default supplier. Base unit and conversion are derived. | One material | Material ID | Category Master, Unit Conversion Master, Supplier Master | Cat_DataStatus, Rng_ActiveSupplierID, Rng_Unit | 14 rows |
| 11 | Supplier Price Master | DATA | `tblPriceRecords` | Effective-dated supplier price records. Blank price = missing; 0 = confirmed zero. | One price record | Price Record Key (derived) | Category Master, Supplier Master, Ingredients Master | Cat_Scenario, Rng_ActiveMaterialID, Rng_ActiveSupplierID | 14 rows |
| 12 | Price Applicability Calc | CALC | `tblPriceApplicability` | Flags which price record applies (date, scenario, active, supplier). | One price record | Price Record Key | Assumptions, Ingredients Master, Supplier Price Master | - | 14 rows |
| 13 | Material Unit Cost | CALC | `tblMaterialUnitCost` | Applicable price and cost per purchase / base / usable base unit. | One material | Material ID | Ingredients Master, Price Applicability Calc | - | 14 rows |
| 14 | Recipe Register | DATA | `tblRecipeRegister` | Recipe versions: type, batch output, version, effective dates, scenario. One row per version; a new version keeps the Recipe ID. | One recipe version | Recipe Version Key (derived) | Category Master, Unit Conversion Master | Cat_Scenario, Rng_Unit | 8 rows |
| 15 | Recipe Composition | DATA | `tblRecipeComposition` | Recipe input lines: parent recipe VERSION key, input type, input ID (type-dependent, active records only), quantity, unit. | One recipe input line | Recipe Line Key (derived) | Unit Conversion Master, Ingredients Master, Recipe Register | Rng_ActiveComponentRecipeID, Rng_ActiveIngredientID, Rng_ActiveRecipeVersionKey, Rng_Unit | 22 rows |
| 16 | Recipe Line Cost | CALC | `tblRecipeLineCost` | Costs each composition line (ingredient or component). | One recipe input line | Recipe Line Key | Assumptions, Material Unit Cost, Recipe Register, Recipe Composition, Recipe Unit Cost | - | 22 rows |
| 17 | Recipe Unit Cost | CALC | `tblRecipeUnitCost` | Cost per batch and per output unit of every recipe version, with the version selection (applicable / not applicable / ambiguous) for the as-of date. | One recipe version | Recipe Version Key | Assumptions, Recipe Register, Recipe Line Cost | - | 8 rows |
| 18 | Physical Product Master | DATA | `tblPhysicalProducts` | Physical products: finished recipe, production policy, standard yield. | One physical product | Physical Product ID | Category Master, Recipe Register | Cat_InventoryPolicy, Cat_ProductionMethod, Rng_ActiveFinishedRecipeID | 6 rows |
| 19 | Selling SKU Master | DATA | `tblSellingSKUs` | Selling SKUs: what the customer buys. SKU type is derived from the composition. | One selling SKU | Selling SKU ID | Unit Conversion Master, SKU Composition | Rng_Unit | 6 rows |
| 20 | SKU Composition | DATA | `tblSKUComposition` | Physical products inside each selling SKU (four-piece box = 2 + 2). | One SKU contents line | SKU Line Key (derived) | Physical Product Master, Selling SKU Master | Rng_ActiveProductID, Rng_ActiveSKUID | 10 rows |
| 21 | Packaging Composition | DATA | `tblPackagingComposition` | Packaging materials: target type, target ID (type-dependent dropdown), material, quantity. Stage and driver are derived. | One packaging line | Packaging Line Key (derived) | Unit Conversion Master, Ingredients Master, Physical Product Master, Selling SKU Master | Rng_ActivePackagingID, Rng_ActiveProductID, Rng_ActiveSKUID, Rng_Unit | 8 rows |
| 22 | Sales Channel Master | DATA | `tblChannels` | Sales channels. | One channel | Channel ID | - | - | 5 rows |
| 23 | Activity Master | DATA | `tblActivities` | Events and activities. | One event / activity | Activity ID | Category Master | Cat_ActivityType | 5 rows |
| 24 | Supply Pool Master | DATA | `tblSupplyPools` | Supply pools (one per selling day, or a labelled monthly approximation). | One supply pool | Supply Pool ID | Category Master, Activity Master | Cat_PoolGranularity, Rng_ActiveActivityID | 8 rows |
| 25 | Labour Master | DATA | `tblLabourRoles` | Labour roles: base wage, employer burden; loaded wage is derived (illustrative assumptions). | One labour role | Labour ID | - | - | 3 rows |
| 26 | Monthly Production Drivers | DATA | `tblMonthlyPools` | Monthly planned hours, fixed overhead pool, normal capacity by labour role (illustrative assumptions). | One month, scenario | Month-Scenario Key (derived) | Category Master, Forecast Calendar, Labour Master | Cat_Scenario, Rng_ActiveLabourID, Rng_ForecastMonth | 3 rows |
| 27 | Standard Product Drivers | DATA | `tblProductDrivers` | Standard labour hours and variable overhead per gross unit (illustrative assumptions). | One physical product | Physical Product ID | Physical Product Master | Rng_ActiveProductID | 6 rows |
| 28 | Production Plan | DATA | `tblProductionPlan` | Gross production and abnormal loss by month, event, product. | One production plan line | Operational Key (derived) | Category Master, Forecast Calendar, Physical Product Master, Activity Master, Supply Pool Master | Cat_Scenario, Rng_ActiveActivityID, Rng_ActivePoolID, Rng_ActiveProductID, Rng_ForecastMonth | 10 rows |
| 29 | Sales Plan | DATA | `tblSalesPlan` | Requested and approved selling quantity by month, event, channel, SKU. | One sales plan line | Month + Event + Channel + SKU | Category Master, Forecast Calendar, Selling SKU Master, Sales Channel Master, Activity Master, Supply Pool Master | Cat_Scenario, Rng_ActiveActivityID, Rng_ActiveChannelID, Rng_ActivePoolID, Rng_ActiveSKUID, Rng_ForecastMonth | 15 rows |
| 30 | Monthly Production Quantity | CALC | `tblMonthlyProductionQty` | Reporting-month gross production, abnormal loss and labour-hour base per product. | One physical product | Product ID | Assumptions, Physical Product Master, Standard Product Drivers, Production Plan | - | 6 rows |
| 31 | Monthly Cost Pools | CALC | `tblMonthlyCostPools` | Reporting-month payroll, overhead pool, absorption base, absorbed and unabsorbed overhead. | One reporting month | Month-Scenario Key | Assumptions, Labour Master, Monthly Production Drivers, Monthly Production Quantity | - | 1 rows |
| 32 | Standard UPC | CALC | `tblStandardUPC` | Standard gross manufacturing unit cost per physical product. | One physical product | Product ID | Recipe Unit Cost, Physical Product Master, Standard Product Drivers, Monthly Cost Pools | - | 6 rows |
| 33 | Forecast UPC | CALC | `tblForecastUPC` | Forecast gross manufacturing unit cost per physical product for the reporting month. | One physical product | Product ID | Recipe Unit Cost, Physical Product Master, Standard Product Drivers, Monthly Production Quantity, Monthly Cost Pools | - | 6 rows |
| 34 | Packaging Cost Calc | CALC | `tblPackagingLineCost` | Packaging line costing for both stages with unit conversion. | One packaging line | Packaging Line Key | Unit Conversion Master, Material Unit Cost, Packaging Composition | - | 8 rows |
| 35 | Sellable Unit Cost | CALC | `tblSellableUnitCost` | Applicable yield, production-stage packaging, standard and forecast sellable UPC. | One physical product | Product ID | Physical Product Master, Monthly Production Quantity, Standard UPC, Forecast UPC, Packaging Cost Calc | - | 6 rows |
| 36 | Sales Quantity Expansion | CALC | `tblCogsComposition` | Approved selling quantity x SKU composition = physical units sold. | One SKU contents line | SKU Line Key | Assumptions, SKU Composition, Sales Plan | - | 10 rows |
| 37 | Product Quantity Calc | CALC | `tblCogsQuantity` | Gross, abnormal, normal defects, sellable, sold, disposed, shortage per product. | One physical product | Product ID | Physical Product Master, Sellable Unit Cost, Sales Quantity Expansion | - | 6 rows |
| 38 | Product COGS Calc | CALC | `tblCogsProductCost` | Sold manufacturing, disposal and abnormal-loss costs per product (UPC retrieved). | One physical product | Product ID | Physical Product Master, Sellable Unit Cost, Product Quantity Calc | - | 6 rows |
| 39 | Sale Packaging Calc | CALC | `tblCogsSkuPackaging` | Sale-stage packaging cost per selling SKU. | One selling SKU | Selling SKU ID | Assumptions, Selling SKU Master, Sales Plan, Packaging Cost Calc | - | 6 rows |
| 40 | Coverage Check | CALC | `tblCoverageCheck` | Confirms that every record of a master has a row on each row-aligned calculation sheet (capacity check). | One master / calculation sheet pair | Calculation Sheet + Source Sheet | Ingredients Master, Supplier Price Master, Price Applicability Calc, Material Unit Cost, Recipe Register, Recipe Composition, Recipe Line Cost, Recipe Unit Cost, Physical Product Master, Selling SKU Master, SKU Composition, Packaging Composition, Monthly Production Quantity, Standard UPC, Forecast UPC, Packaging Cost Calc, Sellable Unit Cost, Sales Quantity Expansion, Product Quantity Calc, Product COGS Calc, Sale Packaging Calc | - | 13 rows |
| 41 | COGS Summary | OUTPUT | `tblCogsSummary` | Company-level COGS reconciliation for the reporting month. | One reconciliation line | Line | Assumptions, Category Master, Forecast Calendar, Sales Plan, Monthly Cost Pools, Packaging Cost Calc, Sellable Unit Cost, Product Quantity Calc, Product COGS Calc, Sale Packaging Calc, Coverage Check | - | 21 rows |

## Defined names

Controls (point at the Assumptions table): `Ctl_AsOf`, `Ctl_FYStart`, `Ctl_Horizon`, `Ctl_RepKey`, `Ctl_RepMonth`, `Ctl_Scenario`, `Ctl_Start`.

Dropdown and category names (all built from table columns; none contains a cell range):

| Name | Definition |
|---|---|
| `Cat_ActivityType` | `INDEX(tblCategoryMaster[[Allowed Value]],MATCH("Activity Type",tblCategoryMaster[[Category]],0)):INDEX(tblCategoryMaster[[Allowed Value]],MATCH("Activity Type",tblCategoryMaster[[Category]],0)+COUNTIF(tblCategoryMaster[[Category]],"Activity Type")-1)` |
| `Cat_DataStatus` | `INDEX(tblCategoryMaster[[Allowed Value]],MATCH("Data Status",tblCategoryMaster[[Category]],0)):INDEX(tblCategoryMaster[[Allowed Value]],MATCH("Data Status",tblCategoryMaster[[Category]],0)+COUNTIF(tblCategoryMaster[[Category]],"Data Status")-1)` |
| `Cat_InventoryPolicy` | `INDEX(tblCategoryMaster[[Allowed Value]],MATCH("Inventory Policy",tblCategoryMaster[[Category]],0)):INDEX(tblCategoryMaster[[Allowed Value]],MATCH("Inventory Policy",tblCategoryMaster[[Category]],0)+COUNTIF(tblCategoryMaster[[Category]],"Inventory Policy")-1)` |
| `Cat_PoolGranularity` | `INDEX(tblCategoryMaster[[Allowed Value]],MATCH("Pool Granularity",tblCategoryMaster[[Category]],0)):INDEX(tblCategoryMaster[[Allowed Value]],MATCH("Pool Granularity",tblCategoryMaster[[Category]],0)+COUNTIF(tblCategoryMaster[[Category]],"Pool Granularity")-1)` |
| `Cat_ProductionMethod` | `INDEX(tblCategoryMaster[[Allowed Value]],MATCH("Production Method",tblCategoryMaster[[Category]],0)):INDEX(tblCategoryMaster[[Allowed Value]],MATCH("Production Method",tblCategoryMaster[[Category]],0)+COUNTIF(tblCategoryMaster[[Category]],"Production Method")-1)` |
| `Cat_Scenario` | `INDEX(tblCategoryMaster[[Allowed Value]],MATCH("Scenario",tblCategoryMaster[[Category]],0)):INDEX(tblCategoryMaster[[Allowed Value]],MATCH("Scenario",tblCategoryMaster[[Category]],0)+COUNTIF(tblCategoryMaster[[Category]],"Scenario")-1)` |
| `Rng_ActiveActivityID` | `INDEX(tblActivities[[Active ID List]],1):INDEX(tblActivities[[Active ID List]],MAX(1,COUNT(tblActivities[[Active Rank]])))` |
| `Rng_ActiveChannelID` | `INDEX(tblChannels[[Active ID List]],1):INDEX(tblChannels[[Active ID List]],MAX(1,COUNT(tblChannels[[Active Rank]])))` |
| `Rng_ActiveComponentRecipeID` | `INDEX(tblRecipeRegister[[Active Component Recipe ID List]],1):INDEX(tblRecipeRegister[[Active Component Recipe ID List]],MAX(1,COUNT(tblRecipeRegister[[Active Component Recipe Rank]])))` |
| `Rng_ActiveFinishedRecipeID` | `INDEX(tblRecipeRegister[[Active Finished Recipe ID List]],1):INDEX(tblRecipeRegister[[Active Finished Recipe ID List]],MAX(1,COUNT(tblRecipeRegister[[Active Finished Recipe Rank]])))` |
| `Rng_ActiveIngredientID` | `INDEX(tblMaterials[[Active Ingredient ID List]],1):INDEX(tblMaterials[[Active Ingredient ID List]],MAX(1,COUNT(tblMaterials[[Active Ingredient Rank]])))` |
| `Rng_ActiveLabourID` | `INDEX(tblLabourRoles[[Active ID List]],1):INDEX(tblLabourRoles[[Active ID List]],MAX(1,COUNT(tblLabourRoles[[Active Rank]])))` |
| `Rng_ActiveMaterialID` | `INDEX(tblMaterials[[Active Material ID List]],1):INDEX(tblMaterials[[Active Material ID List]],MAX(1,COUNT(tblMaterials[[Active Material Rank]])))` |
| `Rng_ActivePackagingID` | `INDEX(tblMaterials[[Active Packaging ID List]],1):INDEX(tblMaterials[[Active Packaging ID List]],MAX(1,COUNT(tblMaterials[[Active Packaging Rank]])))` |
| `Rng_ActivePoolID` | `INDEX(tblSupplyPools[[Active ID List]],1):INDEX(tblSupplyPools[[Active ID List]],MAX(1,COUNT(tblSupplyPools[[Active Rank]])))` |
| `Rng_ActiveProductID` | `INDEX(tblPhysicalProducts[[Active ID List]],1):INDEX(tblPhysicalProducts[[Active ID List]],MAX(1,COUNT(tblPhysicalProducts[[Active Rank]])))` |
| `Rng_ActiveRecipeVersionKey` | `INDEX(tblRecipeRegister[[Active Version ID List]],1):INDEX(tblRecipeRegister[[Active Version ID List]],MAX(1,COUNT(tblRecipeRegister[[Active Version Rank]])))` |
| `Rng_ActiveSKUID` | `INDEX(tblSellingSKUs[[Active ID List]],1):INDEX(tblSellingSKUs[[Active ID List]],MAX(1,COUNT(tblSellingSKUs[[Active Rank]])))` |
| `Rng_ActiveSupplierID` | `INDEX(tblSuppliers[[Active ID List]],1):INDEX(tblSuppliers[[Active ID List]],MAX(1,COUNT(tblSuppliers[[Active Rank]])))` |
| `Rng_ForecastMonth` | `INDEX(tblForecastCalendar[[Forecast Month]],1):INDEX(tblForecastCalendar[[Forecast Month]],MAX(1,MIN(Ctl_Horizon,ROWS(tblForecastCalendar[[Forecast Month]]))))` |
| `Rng_Unit` | `INDEX(tblUnitConversion[[Unit]],1):INDEX(tblUnitConversion[[Unit]],MAX(1,COUNTA(tblUnitConversion[[Unit]])))` |

## Operating rules that come with the register

- Add a record: type it in the first empty row directly under the master's Table. In Excel the Table grows and fills its calculated columns (NOT EVALUATED here; simulated in the verifier).
- A calculation sheet that mirrors a master row by row must be grown by the same number of rows. Until it is, Coverage Check reads `EXTEND THE CALCULATION TABLE` and COGS Summary reads NOT READY, so a new record can never be silently omitted from a cost.
- Keep Unit Conversion Master and Category Master free of blank rows between records and keep each category in one contiguous block (a block split is flagged; a unit after blank rows is not offered in dropdowns).
- Retire a record by setting Active status = Inactive. It leaves the dropdowns but stays on its sheet; existing references are flagged, never dropped.
