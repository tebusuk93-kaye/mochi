# Atelier Mochi Layout Prototype v4 - Column-Level Classification

Workbook: `Atelier_Mochi_Layout_Prototype_v4.xlsx` (SHA-256 `935e84a7438393dda385183bcfa58ba1fc2a3805dd4c79b69cb531e5d5010de3`).

Every column of every table is assigned exactly one of seven classes. The verifier checks the classification against the real cells (input and dropdown columns hold no formulas; calculation, derived and validation columns are all formulas; retrieval columns reference another sheet; dropdown columns carry a list validation).

| Class | Meaning | Colour |
|---|---|---|
| Manual business input | Free value typed by the owner | blue |
| Controlled dropdown input | Value chosen from a Master ID column, category, unit or month | blue |
| Cross-sheet retrieval | Looked up by ID from another sheet (names, rates, upstream results) | green |
| Local calculation | Formula over cells of the same sheet | black |
| Automatically derived classification | Key, type, stage, driver, status derived from other columns | black / green |
| Validation result | Row validation flag (OK or a named problem) | black |
| Static structural data | Labels and descriptors that are part of the structure | none |

## Totals

| Class | Columns |
|---|---|
| Manual business input | 53 |
| Controlled dropdown input | 59 |
| Cross-sheet retrieval | 145 |
| Local calculation | 81 |
| Automatically derived classification | 17 |
| Validation result | 31 |
| Static structural data | 32 |
| **All** | **418** |

## Columns by sheet

### Start Here (GUIDE, `tblWorkflow`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Step | Static structural data | number |  |
| Sheet (click to open) | Static structural data | link |  |
| What you do | Static structural data | text |  |
| Dropdowns used | Static structural data | text |  |
| Retrieved automatically (green) | Static structural data | text |  |
| Result or check | Static structural data | text |  |

### User Guide (GUIDE, `tblUserGuide`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Topic | Static structural data | text |  |
| What to know | Static structural data | text |  |

### Navigation (GUIDE, `tblNavigation`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Worksheet (click to open) | Static structural data | link |  |
| Class | Static structural data | DATA / CALC / OUTPUT / SUPPORT / GUIDE |  |
| Table name | Static structural data | text |  |
| Purpose | Static structural data | text |  |
| Row granularity | Static structural data | text |  |
| Primary key | Static structural data | text |  |
| Upstream sheets (derived from formulas and dropdowns) | Static structural data | text |  |
| Logical tables on sheet | Static structural data | count |  |
| Table capacity | Static structural data | rows |  |

### ID Dictionary (GUIDE, `tblIDDictionary`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Entity | Static structural data | text |  |
| ID Prefix | Static structural data | text |  |
| Naming Convention | Static structural data | text |  |
| Example | Static structural data | text |  |
| Authoritative Master | Static structural data | sheet |  |
| When Created | Static structural data | text |  |
| Where Referenced | Static structural data | text |  |
| Assigned / Selected / Derived | Static structural data | text |  |
| Uniqueness and Stability | Static structural data | text |  |

### Assumptions (SUPPORT, `tblAssumptions`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Control ID | Static structural data | stable ID |  |
| Setting | Static structural data | text |  |
| Value | Manual business input | see unit |  |
| Unit | Static structural data | text |  |
| Meaning | Static structural data | text |  |

### Category Master (SUPPORT, `tblCategoryMaster`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Category | Manual business input | text |  |
| Allowed Value | Manual business input | text |  |
| Description | Manual business input | text |  |
| Validation | Validation result | status |  |

### Unit Conversion Master (SUPPORT, `tblUnitConversion`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Unit | Manual business input | text |  |
| Measurement Dimension | Controlled dropdown input | enum | Cat_MeasurementDimension |
| Base Unit | Manual business input | unit of the dimension (blank for Package) |  |
| Conversion Factor | Manual business input | base units per unit (blank for Package) |  |
| Validation | Validation result | status |  |

### Forecast Calendar (CALC, `tblForecastCalendar`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Period Number | Local calculation | 1..36 |  |
| Forecast Month | Local calculation | first of month |  |
| Fiscal Year | Local calculation | year |  |
| Active Period | Local calculation | Yes / No |  |

### Supplier Master (DATA, `tblSuppliers`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Supplier Name | Manual business input | text (may change) |  |
| Supplier ID | Manual business input | stable ID (never changes) |  |
| Active status | Controlled dropdown input | enum | Cat_Status |
| Validation | Validation result | status |  |

### Ingredients Master (DATA, `tblMaterials`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Material Name | Manual business input | text (may change) |  |
| Material ID | Manual business input | stable ID (never changes) |  |
| Material Type | Controlled dropdown input | enum | Cat_MaterialType |
| Purchase Unit | Controlled dropdown input | unit | Rng_Unit |
| Package Content Quantity | Manual business input | only for package units | decimal |
| Package Content Unit | Controlled dropdown input | only for package units | Rng_Unit |
| Base Unit | Automatically derived classification | unit |  |
| Base Units per Purchase Unit | Automatically derived classification | base units / purchase unit |  |
| Usable Yield | Manual business input | % of base unit usable | decimal |
| Default Supplier ID | Controlled dropdown input | select ID | Rng_SupplierID |
| Default Supplier Name | Cross-sheet retrieval | text |  |
| Active status | Controlled dropdown input | enum | Cat_Status |
| Data Status | Controlled dropdown input | enum | Cat_DataStatus |
| Validation | Validation result | status |  |

### Supplier Price Master (DATA, `tblPriceRecords`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Material ID | Controlled dropdown input | select ID | Rng_MaterialID |
| Material Name | Cross-sheet retrieval | text |  |
| Supplier ID | Controlled dropdown input | select ID | Rng_SupplierID |
| Supplier Name | Cross-sheet retrieval | text |  |
| Purchase Quantity | Manual business input | purchase units | decimal |
| Purchase Unit | Cross-sheet retrieval | unit |  |
| Purchase Price | Manual business input | CAD (excl. recoverable tax) | decimal |
| Scenario | Controlled dropdown input | enum | Cat_Scenario |
| Effective From | Manual business input | date | date |
| Effective To | Manual business input | date | date |
| Active status | Controlled dropdown input | enum | Cat_Status |
| Price Record Key | Automatically derived classification | material / supplier / scenario / from |  |
| Validation | Validation result | status |  |

### Price Applicability Calc (CALC, `tblPriceApplicability`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Price Record Key | Cross-sheet retrieval | key |  |
| Material ID | Cross-sheet retrieval | ID |  |
| Supplier ID | Cross-sheet retrieval | ID |  |
| Purchase Quantity | Cross-sheet retrieval | purchase units |  |
| Purchase Price | Cross-sheet retrieval | CAD (blank = missing) |  |
| Scenario | Cross-sheet retrieval | enum |  |
| Effective From | Cross-sheet retrieval | date |  |
| Effective To | Cross-sheet retrieval | date |  |
| Active Status | Cross-sheet retrieval | enum |  |
| Default Supplier ID of Material | Cross-sheet retrieval | ID |  |
| Date OK | Local calculation | 1/0 |  |
| Scenario OK | Local calculation | 1/0 |  |
| Active OK | Local calculation | 1/0 |  |
| Supplier OK | Local calculation | 1/0 |  |
| Applicable | Local calculation | 1/0 |  |
| Applicable Material ID | Local calculation | ID or blank |  |

### Material Unit Cost (CALC, `tblMaterialUnitCost`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Material Name | Cross-sheet retrieval | text |  |
| Material ID | Cross-sheet retrieval | ID |  |
| Material Master Check | Cross-sheet retrieval | status |  |
| Purchase Unit | Cross-sheet retrieval | unit |  |
| Base Unit | Cross-sheet retrieval | unit |  |
| Base Units per Purchase Unit | Cross-sheet retrieval | base / purchase |  |
| Usable Yield | Cross-sheet retrieval | % |  |
| Applicable Price Records | Local calculation | count |  |
| Applicable Row Position | Local calculation | index |  |
| Purchase Quantity | Local calculation | purchase units |  |
| Purchase Price | Local calculation | CAD |  |
| Price status | Local calculation | status |  |
| Cost per purchase unit | Local calculation | CAD / purchase unit |  |
| Cost per base unit | Local calculation | CAD / base unit |  |
| Cost per usable base unit | Local calculation | CAD / usable base unit |  |
| Validation | Validation result | status |  |

### Recipe Register (DATA, `tblRecipeRegister`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Recipe Name | Manual business input | text (may change) |  |
| Recipe ID | Manual business input | stable ID (never changes) |  |
| Recipe Type | Controlled dropdown input | enum | Cat_RecipeType |
| Batch Output Quantity | Manual business input | output units / batch | decimal |
| Output Unit | Controlled dropdown input | unit | Rng_Unit |
| Recipe Version | Manual business input | text |  |
| Effective From | Manual business input | date | date |
| Effective To | Manual business input | date | date |
| Scenario | Controlled dropdown input | enum | Cat_Scenario |
| Active status | Controlled dropdown input | enum | Cat_Status |
| Validation | Validation result | status |  |

### Recipe Composition (DATA, `tblRecipeComposition`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Parent Recipe ID | Controlled dropdown input | select ID | Rng_RecipeID |
| Parent Recipe Name | Cross-sheet retrieval | text |  |
| Input Type | Controlled dropdown input | enum | Cat_InputType |
| Input ID | Controlled dropdown input | select ID (list depends on Input Type) | IF($D11="Ingredient",Rng_MaterialID,Rng_RecipeID) |
| Input Name | Cross-sheet retrieval | text |  |
| Input Base or Output Unit | Cross-sheet retrieval | unit |  |
| Master Type of Input | Cross-sheet retrieval | enum |  |
| Input Active Status | Cross-sheet retrieval | enum |  |
| Quantity | Manual business input | in unit chosen | decimal |
| Unit | Controlled dropdown input | unit | Rng_Unit |
| Base Unit of Chosen Unit | Cross-sheet retrieval | unit |  |
| Base Unit of Input Unit | Cross-sheet retrieval | unit |  |
| Factor of Chosen Unit | Cross-sheet retrieval | to base unit |  |
| Factor of Input Unit | Cross-sheet retrieval | to base unit |  |
| Conversion Factor | Local calculation | chosen unit -> input unit |  |
| Quantity in Base or Output Unit | Local calculation | base / output units |  |
| Active status | Controlled dropdown input | enum | Cat_Status |
| Recipe Line Key | Automatically derived classification | parent / input |  |
| Validation | Validation result | status |  |

### Recipe Line Cost (CALC, `tblRecipeLineCost`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Recipe Line Key | Cross-sheet retrieval | key |  |
| Parent Recipe ID | Cross-sheet retrieval | ID |  |
| Input ID | Cross-sheet retrieval | ID |  |
| Input Type | Cross-sheet retrieval | text |  |
| Quantity in Base or Output Unit | Cross-sheet retrieval | base / output units |  |
| Line Status | Cross-sheet retrieval | enum |  |
| Line Master Check | Cross-sheet retrieval | status |  |
| Parent Status | Cross-sheet retrieval | enum |  |
| Parent Effective From | Cross-sheet retrieval | date |  |
| Parent Effective To | Cross-sheet retrieval | date |  |
| Parent Scenario | Cross-sheet retrieval | enum |  |
| Applicable | Local calculation | 1/0 |  |
| Line Blocked | Local calculation | 1/0 |  |
| Material Cost per Usable Base Unit | Cross-sheet retrieval | CAD / base unit |  |
| Ingredient Line Cost | Local calculation | CAD / batch |  |
| Component Cost per Output Unit | Cross-sheet retrieval | CAD / output unit |  |
| Component Line Cost | Local calculation | CAD / batch |  |
| Line Total | Local calculation | CAD / batch |  |
| Validation | Validation result | status |  |

### Recipe Unit Cost (CALC, `tblRecipeUnitCost`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Recipe Name | Cross-sheet retrieval | text |  |
| Recipe ID | Cross-sheet retrieval | ID |  |
| Recipe Master Check | Cross-sheet retrieval | status |  |
| Recipe Type | Cross-sheet retrieval | enum |  |
| Batch Output Quantity | Cross-sheet retrieval | output units / batch |  |
| Output Unit | Cross-sheet retrieval | unit |  |
| Applicable Lines | Local calculation | count |  |
| Invalid Ingredient Lines | Local calculation | count |  |
| Invalid Lines (all) | Local calculation | count |  |
| Component Lines | Local calculation | count |  |
| Ingredient Cost per Batch | Local calculation | CAD / batch |  |
| Component Cost per Batch | Local calculation | CAD / batch |  |
| Ingredient-only Cost per Output Unit | Local calculation | CAD / output unit |  |
| Total Cost per Batch | Local calculation | CAD / batch |  |
| Cost per Output Unit | Local calculation | CAD / output unit |  |
| Validation | Validation result | status |  |

### Physical Product Master (DATA, `tblPhysicalProducts`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Physical Product Name | Manual business input | text (may change) |  |
| Physical Product ID | Manual business input | stable ID (never changes) |  |
| Finished Recipe ID | Controlled dropdown input | select ID | Rng_RecipeID |
| Finished Recipe Name | Cross-sheet retrieval | text |  |
| Physical Unit | Cross-sheet retrieval | unit |  |
| Production Method | Controlled dropdown input | enum | Cat_ProductionMethod |
| Inventory Policy | Controlled dropdown input | enum | Cat_InventoryPolicy |
| Standard Production Yield | Manual business input | % good of gross | decimal |
| Active status | Controlled dropdown input | enum | Cat_Status |
| Validation | Validation result | status |  |

### Selling SKU Master (DATA, `tblSellingSKUs`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Selling SKU Name | Manual business input | text (may change) |  |
| Selling SKU ID | Manual business input | stable ID (never changes) |  |
| Selling Unit | Controlled dropdown input | unit | Rng_Unit |
| Physical Units per Selling Unit | Local calculation | physical units |  |
| SKU Type | Automatically derived classification | derived |  |
| Active status | Controlled dropdown input | enum | Cat_Status |
| Validation | Validation result | status |  |

### SKU Composition (DATA, `tblSKUComposition`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Selling SKU ID | Controlled dropdown input | select ID | Rng_SKUID |
| Selling SKU Name | Cross-sheet retrieval | text |  |
| Physical Product ID | Controlled dropdown input | select ID | Rng_ProductID |
| Physical Product Name | Cross-sheet retrieval | text |  |
| Physical Quantity per Selling Unit | Manual business input | physical units / selling unit | decimal |
| Physical Unit | Cross-sheet retrieval | unit |  |
| Active status | Controlled dropdown input | enum | Cat_Status |
| SKU Line Key | Automatically derived classification | SKU / product |  |
| Validation | Validation result | status |  |

### Packaging Composition (DATA, `tblPackagingComposition`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Target Type | Controlled dropdown input | enum | Cat_TargetType |
| Target ID | Controlled dropdown input | select ID (list depends on Target Type) | IF($B10="Physical Product",Rng_ProductID,Rng_SKUID) |
| Target Name | Cross-sheet retrieval | text |  |
| Packaging Material ID | Controlled dropdown input | select ID | Rng_MaterialID |
| Packaging Material Name | Cross-sheet retrieval | text |  |
| Master Type of Material | Cross-sheet retrieval | enum |  |
| Quantity per Applicable Unit | Manual business input | in unit chosen | decimal |
| Quantity Unit | Controlled dropdown input | unit | Rng_Unit |
| Application Stage | Automatically derived classification | derived from Target Type |  |
| Consumption Driver | Automatically derived classification | derived from Target Type |  |
| Active status | Controlled dropdown input | enum | Cat_Status |
| Packaging Line Key | Automatically derived classification | type / target / material |  |
| Validation | Validation result | status |  |

### Sales Channel Master (DATA, `tblChannels`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Channel Name | Manual business input | text (may change) |  |
| Channel ID | Manual business input | stable ID (never changes) |  |
| Active status | Controlled dropdown input | enum | Cat_Status |
| Validation | Validation result | status |  |

### Activity Master (DATA, `tblActivities`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Event or Activity Name | Manual business input | text (may change) |  |
| Activity ID | Manual business input | stable ID (never changes) |  |
| Activity Type | Controlled dropdown input | enum | Cat_ActivityType |
| Start Date | Manual business input | date | date |
| End Date | Manual business input | date | date |
| Active status | Controlled dropdown input | enum | Cat_Status |
| Validation | Validation result | status |  |

### Supply Pool Master (DATA, `tblSupplyPools`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Supply Pool Name | Manual business input | text (may change) |  |
| Supply Pool ID | Manual business input | stable ID (never changes) |  |
| Activity ID | Controlled dropdown input | select ID | Rng_ActivityID |
| Activity Name | Cross-sheet retrieval | text |  |
| Period Granularity | Controlled dropdown input | enum | Cat_PoolGranularity |
| Pool Date or Month | Manual business input | date | date |
| Active status | Controlled dropdown input | enum | Cat_Status |
| Validation | Validation result | status |  |

### Labour Master (DATA, `tblLabourRoles`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Labour Role Name | Manual business input | text (may change) |  |
| Labour ID | Manual business input | stable ID (never changes) |  |
| Base Wage | Manual business input | CAD / paid hour | decimal |
| Employer Burden | Manual business input | % of base wage | decimal |
| Loaded Wage | Automatically derived classification | CAD / paid hour |  |
| Active status | Controlled dropdown input | enum | Cat_Status |
| Validation | Validation result | status |  |

### Monthly Production Drivers (DATA, `tblMonthlyPools`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Forecast Month | Controlled dropdown input | month | Rng_ForecastMonth |
| Scenario | Controlled dropdown input | enum | Cat_Scenario |
| Labour ID | Controlled dropdown input | select ID | Rng_LabourID |
| Labour Role Name | Cross-sheet retrieval | text |  |
| Planned Paid Production Hours | Manual business input | hours / month | decimal |
| Fixed Manufacturing Overhead Pool | Manual business input | CAD / month | decimal |
| Normal Capacity | Manual business input | gross units / month | decimal |
| Month-Scenario Key | Automatically derived classification | scenario\|yyyy-mm |  |
| Validation | Validation result | status |  |

### Standard Product Drivers (DATA, `tblProductDrivers`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Physical Product ID | Controlled dropdown input | select ID | Rng_ProductID |
| Physical Product Name | Cross-sheet retrieval | text |  |
| Standard Labour Hours per Gross Unit | Manual business input | paid hours / gross unit | decimal |
| Standard Variable Overhead per Gross Unit | Manual business input | CAD / gross unit | decimal |
| Validation | Validation result | status |  |

### Production Plan (DATA, `tblProductionPlan`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Forecast Month | Controlled dropdown input | month | Rng_ForecastMonth |
| Activity ID | Controlled dropdown input | select ID | Rng_ActivityID |
| Event or Activity Name | Cross-sheet retrieval | text |  |
| Supply Pool ID (only if the event has several) | Controlled dropdown input | select ID | Rng_PoolID |
| Physical Product ID | Controlled dropdown input | select ID | Rng_ProductID |
| Physical Product Name | Cross-sheet retrieval | text |  |
| Planned Gross Production | Manual business input | physical units (gross) | decimal |
| Abnormal Loss | Manual business input | gross units beyond normal defects | decimal |
| Scenario | Controlled dropdown input | enum | Cat_Scenario |
| Active status | Controlled dropdown input | enum | Cat_Status |
| Month Key | Automatically derived classification | first of month |  |
| Pools for this Event | Local calculation | count |  |
| Pool ID if only One | Local calculation | ID |  |
| Supply Pool ID Used | Automatically derived classification | ID |  |
| Supply Pool Used Name | Cross-sheet retrieval | text |  |
| Operational Key | Automatically derived classification | scenario\|month\|pool\|product |  |
| Validation | Validation result | status |  |

### Sales Plan (DATA, `tblSalesPlan`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Forecast Month | Controlled dropdown input | month | Rng_ForecastMonth |
| Activity ID | Controlled dropdown input | select ID | Rng_ActivityID |
| Event or Activity Name | Cross-sheet retrieval | text |  |
| Channel ID | Controlled dropdown input | select ID | Rng_ChannelID |
| Channel Name | Cross-sheet retrieval | text |  |
| Selling SKU ID | Controlled dropdown input | select ID | Rng_SKUID |
| Selling SKU Name | Cross-sheet retrieval | text |  |
| Requested Selling Quantity | Manual business input | selling units (customer demand) | decimal |
| Approved Forecast Selling Quantity | Manual business input | selling units (management plan) | custom |
| Selling Unit | Cross-sheet retrieval | unit |  |
| Supply Pool ID (only if the event has several) | Controlled dropdown input | select ID | Rng_PoolID |
| Scenario | Controlled dropdown input | enum | Cat_Scenario |
| Active status | Controlled dropdown input | enum | Cat_Status |
| Month Key | Automatically derived classification | first of month |  |
| Pools for this Event | Local calculation | count |  |
| Pool ID if only One | Local calculation | ID |  |
| Supply Pool ID Used | Automatically derived classification | ID |  |
| Supply Pool Used Name | Cross-sheet retrieval | text |  |
| Validation | Validation result | status |  |

### Monthly Production Quantity (CALC, `tblMonthlyProductionQty`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Product Name | Cross-sheet retrieval | text |  |
| Product ID | Cross-sheet retrieval | ID |  |
| Standard Labour Hours | Cross-sheet retrieval | paid hours / gross unit |  |
| Planned Gross Production | Local calculation | gross units |  |
| Abnormal Loss | Local calculation | gross units |  |
| Labour Hours x Gross Units | Local calculation | paid hours |  |

### Monthly Cost Pools (CALC, `tblMonthlyCostPools`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Reporting Month Key | Cross-sheet retrieval | first of month |  |
| Scenario | Cross-sheet retrieval | enum |  |
| Month-Scenario Key | Automatically derived classification | text key |  |
| Monthly Drivers Check | Cross-sheet retrieval | status |  |
| Labour ID | Cross-sheet retrieval | ID |  |
| Labour Role Name | Cross-sheet retrieval | text |  |
| Labour Master Check | Cross-sheet retrieval | status |  |
| Loaded Hourly Wage | Cross-sheet retrieval | CAD / paid hour |  |
| Planned Paid Production Hours | Cross-sheet retrieval | hours / month |  |
| Fixed Manufacturing Overhead Pool | Cross-sheet retrieval | CAD / month |  |
| Normal Capacity | Cross-sheet retrieval | gross units / month |  |
| Planned Payroll | Local calculation | CAD |  |
| Total Planned Gross Production | Local calculation | gross units |  |
| Sum of Labour Hours x Gross Units | Local calculation | paid hours |  |
| Fixed Overhead Absorption Base | Local calculation | gross units |  |
| Fixed Overhead Absorbed into Production | Local calculation | CAD |  |
| Unabsorbed Fixed Overhead (expensed in COGS) | Local calculation | CAD |  |
| Validation | Validation result | status |  |

### Standard UPC (CALC, `tblStandardUPC`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Product Name | Cross-sheet retrieval | text |  |
| Product ID | Cross-sheet retrieval | ID |  |
| Recipe ID | Cross-sheet retrieval | ID |  |
| Standard Labour Hours | Cross-sheet retrieval | paid hours / gross unit |  |
| Loaded Hourly Wage | Cross-sheet retrieval | CAD / paid hour |  |
| Fixed Overhead Pool | Cross-sheet retrieval | CAD / month |  |
| Normal Capacity | Cross-sheet retrieval | gross units / month |  |
| Direct materials | Cross-sheet retrieval | CAD / gross unit |  |
| Direct labour | Local calculation | CAD / gross unit |  |
| Variable | Cross-sheet retrieval | CAD / gross unit |  |
| Fixed | Local calculation | CAD / gross unit |  |
| Gross manufacturing unit cost (standard) | Local calculation | CAD / gross unit |  |
| Validation | Validation result | status |  |

### Forecast UPC (CALC, `tblForecastUPC`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Product Name | Cross-sheet retrieval | text |  |
| Product ID | Cross-sheet retrieval | ID |  |
| Recipe ID | Cross-sheet retrieval | ID |  |
| Standard Labour Hours | Cross-sheet retrieval | paid hours / gross unit |  |
| Planned Gross Production | Cross-sheet retrieval | gross units |  |
| Planned Payroll | Cross-sheet retrieval | CAD |  |
| Sum of Hours x Gross Units | Cross-sheet retrieval | paid hours |  |
| Fixed Overhead Pool | Cross-sheet retrieval | CAD / month |  |
| Fixed Overhead Absorption Base | Cross-sheet retrieval | gross units |  |
| Direct materials | Cross-sheet retrieval | CAD / gross unit |  |
| Direct labour | Local calculation | CAD / gross unit |  |
| Variable | Cross-sheet retrieval | CAD / gross unit |  |
| Fixed | Local calculation | CAD / gross unit |  |
| Gross manufacturing unit cost (forecast) | Local calculation | CAD / gross unit |  |
| Validation | Validation result | status |  |

### Packaging Cost Calc (CALC, `tblPackagingLineCost`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Packaging Line Key | Cross-sheet retrieval | key |  |
| Target ID | Cross-sheet retrieval | ID |  |
| Material ID | Cross-sheet retrieval | ID |  |
| Quantity per Applicable Unit | Cross-sheet retrieval | in unit chosen |  |
| Quantity Unit | Cross-sheet retrieval | unit |  |
| Application Stage | Cross-sheet retrieval | enum |  |
| Active Status | Cross-sheet retrieval | enum |  |
| Packaging Line Check | Cross-sheet retrieval | status |  |
| Material Base Unit | Cross-sheet retrieval | unit |  |
| Base Unit of Chosen Unit | Cross-sheet retrieval | unit |  |
| Factor of Chosen Unit | Cross-sheet retrieval | to base unit |  |
| Factor of Material Base Unit | Cross-sheet retrieval | to base unit |  |
| Conversion Factor | Local calculation | chosen unit -> base |  |
| Quantity in Base Unit | Local calculation | base units |  |
| Material Cost per Usable Base Unit | Cross-sheet retrieval | CAD / base unit |  |
| Packaging Cost per Applicable Unit | Local calculation | CAD / applicable unit |  |
| Validation | Validation result | status |  |

### Sellable Unit Cost (CALC, `tblSellableUnitCost`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Product Name | Cross-sheet retrieval | text |  |
| Product ID | Cross-sheet retrieval | ID |  |
| Product Master Check | Cross-sheet retrieval | status |  |
| Applicable Production Yield | Cross-sheet retrieval | % good of gross |  |
| Production-stage packaging | Local calculation | CAD / sellable unit |  |
| Gross manufacturing unit cost (standard) | Cross-sheet retrieval | CAD / gross unit |  |
| Standard sellable UPC | Local calculation | CAD / sellable unit |  |
| Planned Gross Production | Cross-sheet retrieval | gross units |  |
| Abnormal Loss | Cross-sheet retrieval | gross units |  |
| Good Gross Base | Local calculation | gross units |  |
| Planned Sellable Quantity | Local calculation | sellable units |  |
| Gross manufacturing unit cost (forecast) | Cross-sheet retrieval | CAD / gross unit |  |
| Cost Allocated to Sellable Units | Local calculation | CAD |  |
| Manufacturing Cost per Sellable Unit | Local calculation | CAD / sellable unit |  |
| Forecast Sellable UPC | Local calculation | CAD / sellable unit |  |
| Validation | Validation result | status |  |

### Sales Quantity Expansion (CALC, `tblCogsComposition`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| SKU Line Key | Cross-sheet retrieval | key |  |
| Selling SKU ID | Cross-sheet retrieval | ID |  |
| Physical Product ID | Cross-sheet retrieval | ID |  |
| Physical Quantity per Selling Unit | Cross-sheet retrieval | physical units / selling unit |  |
| Active Status | Cross-sheet retrieval | enum |  |
| Composition Line Check | Cross-sheet retrieval | status |  |
| Approved Selling Quantity in Month | Local calculation | selling units |  |
| Physical Units Sold through this Line | Local calculation | physical units |  |

### Product Quantity Calc (CALC, `tblCogsQuantity`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Product Name | Cross-sheet retrieval | text |  |
| Product ID | Cross-sheet retrieval | ID |  |
| Planned Gross Production | Cross-sheet retrieval | gross units |  |
| Abnormal Loss | Cross-sheet retrieval | gross units |  |
| Planned Sellable Quantity | Cross-sheet retrieval | sellable units |  |
| Normal Defects | Local calculation | gross units |  |
| Approved sold quantity (from SKU composition) | Local calculation | physical units |  |
| Unsold Sellable Units Disposed | Local calculation | physical units |  |
| Shortage (sold above sellable) | Local calculation | physical units |  |
| Validation | Validation result | status |  |

### Product COGS Calc (CALC, `tblCogsProductCost`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Product Name | Cross-sheet retrieval | text |  |
| Product ID | Cross-sheet retrieval | ID |  |
| Gross UPC (forecast) | Cross-sheet retrieval | CAD / gross unit |  |
| Manufacturing Cost per Sellable Unit | Cross-sheet retrieval | CAD / sellable unit |  |
| Production-stage Packaging per Sellable Unit | Cross-sheet retrieval | CAD / sellable unit |  |
| Gross Production | Cross-sheet retrieval | gross units |  |
| Abnormal Loss | Cross-sheet retrieval | gross units |  |
| Normal Defects | Cross-sheet retrieval | gross units |  |
| Sold | Cross-sheet retrieval | physical units |  |
| Disposed | Cross-sheet retrieval | physical units |  |
| Manufacturing Cost Absorbed | Local calculation | CAD |  |
| Abnormal Loss Cost (expensed) | Local calculation | CAD |  |
| Sold Manufacturing Cost | Local calculation | CAD |  |
| Sold Production-stage Packaging | Local calculation | CAD |  |
| Disposal Manufacturing Cost | Local calculation | CAD |  |
| Disposal Production-stage Packaging | Local calculation | CAD |  |
| Normal Defect Cost (memo, already absorbed) | Local calculation | CAD |  |
| Validation | Validation result | status |  |

### Sale Packaging Calc (CALC, `tblCogsSkuPackaging`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Selling SKU Name | Cross-sheet retrieval | text |  |
| Selling SKU ID | Cross-sheet retrieval | ID |  |
| Approved Selling Quantity in Month | Local calculation | selling units |  |
| Sale-stage Packaging per Selling Unit | Local calculation | CAD / selling unit |  |
| Sale-stage Packaging Cost | Local calculation | CAD |  |
| Validation | Validation result | status |  |

### COGS Summary (OUTPUT, `tblCogsSummary`)

| Column | Class | Unit / type | Dropdown source |
|---|---|---|---|
| Line | Static structural data | text |  |
| Basis | Static structural data | text |  |
| Amount (CAD) | Local calculation | CAD |  |
| Validation | Validation result | status |  |

