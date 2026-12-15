# Atelier Mochi Layout Prototype v6 - Worksheet Register

Status: ILLUSTRATIVE layout acceptance (DEMO data). Bounded corrections to accepted v5. Not the V2 migration; no dashboard; no VBA.

Workbook: `Atelier_Mochi_Layout_Prototype_v6.xlsx` (SHA-256 `fe27c5a93a6855d41481a2c7d22724c271bb01b9915b1c6e444ca80d4fc84858`). 42 worksheets: 16 CALC, 18 DATA, 4 GUIDE, 1 OUTPUT, 3 SUPPORT. 3187 formulas.

## Principles (unchanged)

- One Sheet, One Logical Table. One Row, One Record. One Input, One Source of Truth.
- Stable IDs separate from mutable names. DATA / CALC / OUTPUT / SUPPORT / GUIDE. Blue / green / black. Left-to-right.
- Structured table references. Type-dependent dropdowns. Category Master, Unit Conversion Master, Forecast Calendar. Coverage Check.

## What v6 changed in the register

- **Recipe Register split** into **Recipe Master** (one row per Recipe ID) + **Recipe Version Register** (one row per version) + **Recipe Composition** (unchanged role).
- **Compacted Active Rank / ID List columns removed** from every business master. Dropdowns point at the master ID column directly.
- **CALC capacities unchanged** from v5 and pre-filled for every spare row. Adding a DATA record inside capacity needs no CALC edit. Coverage Check reports `CAPACITY EXCEEDED` on overflow.
- Rank/ID List columns remaining on masters: **0** (must be zero).

## Register

| # | Worksheet | Class | Table name | Purpose | Row granularity | Primary key | Upstream sheets | Dropdown sources | Capacity |
|---|---|---|---|---|---|---|---|---|---|
| 1 | Start Here | GUIDE | `tblWorkflow` | Operational guide: the input workflow in order, with links to every sheet. | One workflow step | Step | - | - | 38 rows |
| 2 | User Guide | GUIDE | `tblUserGuide` | Business-owner guide: IDs, dropdowns, colours, what to do when something changes. | One guide topic | Topic | - | - | 16 rows |
| 3 | Navigation | GUIDE | `tblNavigation` | Worksheet register and hyperlinked navigation index. | One worksheet | Sheet name | - | - | 42 rows |
| 4 | ID Dictionary | GUIDE | `tblIDDictionary` | Every ID family: prefix, master, creation point, where referenced, assign / select / retrieve / derive. | One entity or key family | Entity | - | - | 20 rows |
| 5 | Assumptions | SUPPORT | `tblAssumptions` | Controls: scenario, as-of date, forecast start, reporting month, horizon, fiscal-year start. | One control | Control ID | Category Master, Forecast Calendar | Cat_Scenario, Rng_ForecastMonth | 7 rows |
| 6 | Category Master | SUPPORT | `tblCategoryMaster` | Allowed values of the six user-selectable categories (replaces List Codes). Fixed-policy lists are inline dropdowns; derived categories are formulas. | One allowed value of one category | Category + Allowed Value | - | - | 22 rows |
| 7 | Unit Conversion Master | SUPPORT | `tblUnitConversion` | Units, dimension, base unit and conversion factor (replaces List Units). Source of dropdowns and conversions. | One unit | Unit | - | - | 16 rows |
| 8 | Forecast Calendar | CALC | `tblForecastCalendar` | 36 forecast periods derived from the forecast start month, horizon and fiscal-year start (replaces List Months). | One forecast period | Forecast Month | Assumptions | - | 36 rows |
| 9 | Supplier Master | DATA | `tblSuppliers` | Suppliers. | One supplier | Supplier ID | - | - | 5 rows |
| 10 | Ingredients Master | DATA | `tblMaterials` | Materials: type, purchase unit, package content, usable yield, default supplier. Base unit and conversion are derived. | One material | Material ID | Category Master, Unit Conversion Master, Supplier Master | Cat_DataStatus, Rng_SupplierID, Rng_Unit | 14 rows |
| 11 | Supplier Price Master | DATA | `tblPriceRecords` | Effective-dated supplier price records. Blank price = missing; 0 = confirmed zero. | One price record | Price Record Key (derived) | Category Master, Supplier Master, Ingredients Master | Cat_Scenario, Rng_MaterialID, Rng_SupplierID | 14 rows |
| 12 | Price Applicability Calc | CALC | `tblPriceApplicability` | Flags which price record applies (date, scenario, active, supplier). | One price record | Price Record Key | Assumptions, Ingredients Master, Supplier Price Master | - | 14 rows |
| 13 | Material Unit Cost | CALC | `tblMaterialUnitCost` | Applicable price and cost per purchase / base / usable base unit. | One material | Material ID | Ingredients Master, Price Applicability Calc | - | 14 rows |
| 14 | Recipe Master | DATA | `tblRecipeMaster` | Recipe identity: name, type, output unit, status. One row per Recipe ID; renaming changes this one cell. | One recipe | Recipe ID | Unit Conversion Master | Rng_Unit | 8 rows |
| 15 | Recipe Version Register | DATA | `tblRecipeVersionRegister` | Recipe versions: batch output, effective dates, scenario, status. One row per Recipe ID + Version; name/type/unit retrieved from Recipe Master. | One recipe version | Recipe Version Key (derived) | Category Master, Recipe Master | Cat_Scenario, Rng_RecipeID | 8 rows |
| 16 | Recipe Composition | DATA | `tblRecipeComposition` | Recipe input lines: parent recipe VERSION key, input type, input ID (type-dependent, active records only), quantity, unit. | One recipe input line | Recipe Line Key (derived) | Unit Conversion Master, Ingredients Master, Recipe Master, Recipe Version Register | Rng_MaterialID, Rng_RecipeID, Rng_RecipeVersionKey, Rng_Unit | 22 rows |
| 17 | Recipe Line Cost | CALC | `tblRecipeLineCost` | Costs each composition line (ingredient or component). | One recipe input line | Recipe Line Key | Assumptions, Material Unit Cost, Recipe Version Register, Recipe Composition, Recipe Unit Cost | - | 22 rows |
| 18 | Recipe Unit Cost | CALC | `tblRecipeUnitCost` | Cost per batch and per output unit of every recipe version, with the version selection (applicable / not applicable / ambiguous) for the as-of date. | One recipe version | Recipe Version Key | Assumptions, Recipe Master, Recipe Version Register, Recipe Line Cost | - | 8 rows |
| 19 | Physical Product Master | DATA | `tblPhysicalProducts` | Physical products: finished recipe, production policy, standard yield. | One physical product | Physical Product ID | Category Master, Recipe Master | Cat_InventoryPolicy, Cat_ProductionMethod, Rng_RecipeID | 6 rows |
| 20 | Selling SKU Master | DATA | `tblSellingSKUs` | Selling SKUs: what the customer buys. SKU type is derived from the composition. | One selling SKU | Selling SKU ID | Unit Conversion Master, SKU Composition | Rng_Unit | 6 rows |
| 21 | SKU Composition | DATA | `tblSKUComposition` | Physical products inside each selling SKU (four-piece box = 2 + 2). | One SKU contents line | SKU Line Key (derived) | Physical Product Master, Selling SKU Master | Rng_ProductID, Rng_SKUID | 10 rows |
| 22 | Packaging Composition | DATA | `tblPackagingComposition` | Packaging materials: target type, target ID (type-dependent dropdown), material, quantity. Stage and driver are derived. | One packaging line | Packaging Line Key (derived) | Unit Conversion Master, Ingredients Master, Physical Product Master, Selling SKU Master | Rng_MaterialID, Rng_ProductID, Rng_SKUID, Rng_Unit | 8 rows |
| 23 | Sales Channel Master | DATA | `tblChannels` | Sales channels. | One channel | Channel ID | - | - | 5 rows |
| 24 | Activity Master | DATA | `tblActivities` | Events and activities. | One event / activity | Activity ID | Category Master | Cat_ActivityType | 5 rows |
| 25 | Supply Pool Master | DATA | `tblSupplyPools` | Supply pools (one per selling day, or a labelled monthly approximation). | One supply pool | Supply Pool ID | Category Master, Activity Master | Cat_PoolGranularity, Rng_ActivityID | 8 rows |
| 26 | Labour Master | DATA | `tblLabourRoles` | Labour roles: base wage, employer burden; loaded wage is derived (illustrative assumptions). | One labour role | Labour ID | - | - | 3 rows |
| 27 | Monthly Production Drivers | DATA | `tblMonthlyPools` | Monthly planned hours, fixed overhead pool, normal capacity by labour role (illustrative assumptions). | One month, scenario | Month-Scenario Key (derived) | Category Master, Forecast Calendar, Labour Master | Cat_Scenario, Rng_ForecastMonth, Rng_LabourID | 3 rows |
| 28 | Standard Product Drivers | DATA | `tblProductDrivers` | Standard labour hours and variable overhead per gross unit (illustrative assumptions). | One physical product | Physical Product ID | Physical Product Master | Rng_ProductID | 6 rows |
| 29 | Production Plan | DATA | `tblProductionPlan` | Gross production and abnormal loss by month, event, product. | One production plan line | Operational Key (derived) | Category Master, Forecast Calendar, Physical Product Master, Activity Master, Supply Pool Master | Cat_Scenario, Rng_ActivityID, Rng_ForecastMonth, Rng_PoolID, Rng_ProductID | 10 rows |
| 30 | Sales Plan | DATA | `tblSalesPlan` | Requested and approved selling quantity by month, event, channel, SKU. | One sales plan line | Month + Event + Channel + SKU | Category Master, Forecast Calendar, Selling SKU Master, Sales Channel Master, Activity Master, Supply Pool Master | Cat_Scenario, Rng_ActivityID, Rng_ChannelID, Rng_ForecastMonth, Rng_PoolID, Rng_SKUID | 15 rows |
| 31 | Monthly Production Quantity | CALC | `tblMonthlyProductionQty` | Reporting-month gross production, abnormal loss and labour-hour base per product. | One physical product | Product ID | Assumptions, Physical Product Master, Standard Product Drivers, Production Plan | - | 6 rows |
| 32 | Monthly Cost Pools | CALC | `tblMonthlyCostPools` | Reporting-month payroll, overhead pool, absorption base, absorbed and unabsorbed overhead. | One reporting month | Month-Scenario Key | Assumptions, Labour Master, Monthly Production Drivers, Monthly Production Quantity | - | 1 rows |
| 33 | Standard UPC | CALC | `tblStandardUPC` | Standard gross manufacturing unit cost per physical product. | One physical product | Product ID | Recipe Unit Cost, Physical Product Master, Standard Product Drivers, Monthly Cost Pools | - | 6 rows |
| 34 | Forecast UPC | CALC | `tblForecastUPC` | Forecast gross manufacturing unit cost per physical product for the reporting month. | One physical product | Product ID | Recipe Unit Cost, Physical Product Master, Standard Product Drivers, Monthly Production Quantity, Monthly Cost Pools | - | 6 rows |
| 35 | Packaging Cost Calc | CALC | `tblPackagingLineCost` | Packaging line costing for both stages with unit conversion. | One packaging line | Packaging Line Key | Unit Conversion Master, Material Unit Cost, Packaging Composition | - | 8 rows |
| 36 | Sellable Unit Cost | CALC | `tblSellableUnitCost` | Applicable yield, production-stage packaging, standard and forecast sellable UPC. | One physical product | Product ID | Physical Product Master, Monthly Production Quantity, Standard UPC, Forecast UPC, Packaging Cost Calc | - | 6 rows |
| 37 | Sales Quantity Expansion | CALC | `tblCogsComposition` | Approved selling quantity x SKU composition = physical units sold. | One SKU contents line | SKU Line Key | Assumptions, SKU Composition, Sales Plan | - | 10 rows |
| 38 | Product Quantity Calc | CALC | `tblCogsQuantity` | Gross, abnormal, normal defects, sellable, sold, disposed, shortage per product. | One physical product | Product ID | Physical Product Master, Sellable Unit Cost, Sales Quantity Expansion | - | 6 rows |
| 39 | Product COGS Calc | CALC | `tblCogsProductCost` | Sold manufacturing, disposal and abnormal-loss costs per product (UPC retrieved). | One physical product | Product ID | Physical Product Master, Sellable Unit Cost, Product Quantity Calc | - | 6 rows |
| 40 | Sale Packaging Calc | CALC | `tblCogsSkuPackaging` | Sale-stage packaging cost per selling SKU. | One selling SKU | Selling SKU ID | Assumptions, Selling SKU Master, Sales Plan, Packaging Cost Calc | - | 6 rows |
| 41 | Coverage Check | CALC | `tblCoverageCheck` | Overflow detection: every master record must be covered by a calculation row within the approved capacity; CAPACITY EXCEEDED blocks COGS. | One master / calculation sheet pair | Calculation Sheet + Source Sheet | Ingredients Master, Supplier Price Master, Price Applicability Calc, Material Unit Cost, Recipe Version Register, Recipe Composition, Recipe Line Cost, Recipe Unit Cost, Physical Product Master, Selling SKU Master, SKU Composition, Packaging Composition, Monthly Production Quantity, Standard UPC, Forecast UPC, Packaging Cost Calc, Sellable Unit Cost, Sales Quantity Expansion, Product Quantity Calc, Product COGS Calc, Sale Packaging Calc | - | 13 rows |
| 42 | COGS Summary | OUTPUT | `tblCogsSummary` | Company-level COGS reconciliation for the reporting month. | One reconciliation line | Line | Assumptions, Category Master, Forecast Calendar, Sales Plan, Monthly Cost Pools, Packaging Cost Calc, Sellable Unit Cost, Product Quantity Calc, Product COGS Calc, Sale Packaging Calc, Coverage Check | - | 21 rows |

## Defined names (direct master columns)

| Name | Definition |
|---|---|
| `Cat_ActivityType` | `INDEX(tblCategoryMaster[[Allowed Value]],MATCH("Activity Type",tblCategoryMaster[[Category]],0)):INDEX(tblCategoryMaster[[Allowed Value]],MATCH("Activity Type",tblCategoryMaster[[Category]],0)+COUNTIF(tblCategoryMaster[[Category]],"Activity Type")-1)` |
| `Cat_DataStatus` | `INDEX(tblCategoryMaster[[Allowed Value]],MATCH("Data Status",tblCategoryMaster[[Category]],0)):INDEX(tblCategoryMaster[[Allowed Value]],MATCH("Data Status",tblCategoryMaster[[Category]],0)+COUNTIF(tblCategoryMaster[[Category]],"Data Status")-1)` |
| `Cat_InventoryPolicy` | `INDEX(tblCategoryMaster[[Allowed Value]],MATCH("Inventory Policy",tblCategoryMaster[[Category]],0)):INDEX(tblCategoryMaster[[Allowed Value]],MATCH("Inventory Policy",tblCategoryMaster[[Category]],0)+COUNTIF(tblCategoryMaster[[Category]],"Inventory Policy")-1)` |
| `Cat_PoolGranularity` | `INDEX(tblCategoryMaster[[Allowed Value]],MATCH("Pool Granularity",tblCategoryMaster[[Category]],0)):INDEX(tblCategoryMaster[[Allowed Value]],MATCH("Pool Granularity",tblCategoryMaster[[Category]],0)+COUNTIF(tblCategoryMaster[[Category]],"Pool Granularity")-1)` |
| `Cat_ProductionMethod` | `INDEX(tblCategoryMaster[[Allowed Value]],MATCH("Production Method",tblCategoryMaster[[Category]],0)):INDEX(tblCategoryMaster[[Allowed Value]],MATCH("Production Method",tblCategoryMaster[[Category]],0)+COUNTIF(tblCategoryMaster[[Category]],"Production Method")-1)` |
| `Cat_Scenario` | `INDEX(tblCategoryMaster[[Allowed Value]],MATCH("Scenario",tblCategoryMaster[[Category]],0)):INDEX(tblCategoryMaster[[Allowed Value]],MATCH("Scenario",tblCategoryMaster[[Category]],0)+COUNTIF(tblCategoryMaster[[Category]],"Scenario")-1)` |
| `Rng_ActivityID` | `INDEX(tblActivities[[Activity ID]],1):INDEX(tblActivities[[Activity ID]],MAX(1,COUNTA(tblActivities[[Activity ID]])))` |
| `Rng_ChannelID` | `INDEX(tblChannels[[Channel ID]],1):INDEX(tblChannels[[Channel ID]],MAX(1,COUNTA(tblChannels[[Channel ID]])))` |
| `Rng_ForecastMonth` | `INDEX(tblForecastCalendar[[Forecast Month]],1):INDEX(tblForecastCalendar[[Forecast Month]],MAX(1,MIN(Ctl_Horizon,ROWS(tblForecastCalendar[[Forecast Month]]))))` |
| `Rng_LabourID` | `INDEX(tblLabourRoles[[Labour ID]],1):INDEX(tblLabourRoles[[Labour ID]],MAX(1,COUNTA(tblLabourRoles[[Labour ID]])))` |
| `Rng_MaterialID` | `INDEX(tblMaterials[[Material ID]],1):INDEX(tblMaterials[[Material ID]],MAX(1,COUNTA(tblMaterials[[Material ID]])))` |
| `Rng_PoolID` | `INDEX(tblSupplyPools[[Supply Pool ID]],1):INDEX(tblSupplyPools[[Supply Pool ID]],MAX(1,COUNTA(tblSupplyPools[[Supply Pool ID]])))` |
| `Rng_ProductID` | `INDEX(tblPhysicalProducts[[Physical Product ID]],1):INDEX(tblPhysicalProducts[[Physical Product ID]],MAX(1,COUNTA(tblPhysicalProducts[[Physical Product ID]])))` |
| `Rng_RecipeID` | `INDEX(tblRecipeMaster[[Recipe ID]],1):INDEX(tblRecipeMaster[[Recipe ID]],MAX(1,COUNTA(tblRecipeMaster[[Recipe ID]])))` |
| `Rng_RecipeVersionKey` | `INDEX(tblRecipeVersionRegister[[Recipe Version Key]],1):INDEX(tblRecipeVersionRegister[[Recipe Version Key]],MAX(1,COUNTA(tblRecipeVersionRegister[[Recipe Version Key]])))` |
| `Rng_SKUID` | `INDEX(tblSellingSKUs[[Selling SKU ID]],1):INDEX(tblSellingSKUs[[Selling SKU ID]],MAX(1,COUNTA(tblSellingSKUs[[Selling SKU ID]])))` |
| `Rng_SupplierID` | `INDEX(tblSuppliers[[Supplier ID]],1):INDEX(tblSuppliers[[Supplier ID]],MAX(1,COUNTA(tblSuppliers[[Supplier ID]])))` |
| `Rng_Unit` | `INDEX(tblUnitConversion[[Unit]],1):INDEX(tblUnitConversion[[Unit]],MAX(1,COUNTA(tblUnitConversion[[Unit]])))` |
