# V3 Worksheet and Migration Register

The DEMO workbook has 116 sheets (4 GUIDE, 41 DATA, 54 CALC, 17 OUTPUT). Production has the same sheets except DEMO Regression. No sheet is hidden.

The mapping was drafted and committed before implementation (`mapping_register_pre_implementation.csv`). This final register checks every target against the built workbook. The field-level register (1069 rows) is in `v3-migration-register.csv`.

## Corrections required for V3

| Item | Implementation |
|---|---|
| (a) Dropdowns | Every ID dropdown is a defined name bound to a table column, for example `Rng_mat = tblIngredientsMaster[Material ID]`. The full column is offered, so IDs after blank rows remain available. Masters hold no compacted lists. Category dropdowns select one contiguous block of Category Master. |
| (b) Historical references | Materials, recipes, labour roles, products and SKUs carry Status, Inactive From and a calculated Available for New Selection. Use before Inactive From is valid and labelled HISTORICAL. Use on or after it is rejected. An Inactive record with no date stays valid for existing references. |
| (c) Coverage | Coverage Check compares each in-scope record with its calculation row on ID, scenario, month, supply pool and entity. Sales and production demand must find an operational key with the same month, pool and product. |
| (d) Failure propagation | Every critical DATA and CALC failure feeds Model Checks and the readiness gates. Failed operations block all financial outputs; failed finance blocks the financial outputs. Fixture assertions sit on the DEMO-only DEMO Regression sheet. Months without sales are valid. |

## Defect fixes carried forward from V2

| Source | Defect | V3 treatment |
|---|---|---|
| v1.5.4 #1 | April fixture check inside readiness; INVALID not detected alongside FAIL | Fixture assertions are outside readiness. Every non-OK status raises a failure flag, and a non-numeric check result counts as a failure. |
| v1.5.4 #2 | Fixture shift hours altered; multi-month rows active in the baseline | Shifts are 3 and 2 hours (payroll 110). April and four-flavour rows are inactive seeds. |
| v1.5.4 #3 | Production accepted missing burden, yield, tax and minimum cash, and required active sales | All are required and must be confirmed. Blank differs from 0. A forecast with no sales can be READY. |
| v1.5.4 #4 | Formula colours | Colours are assigned by cell role and audited in the exported file. |
| v1.5.3 | Monthly COGS reconciliation and totals past the horizon | Reconciliation runs in every month. Totals and closing balances stop at the last month in the horizon. |
| V2 | Stale capacity inputs and calculation windows shorter than their inputs | Capacity is fixed once in the generator and every path uses it. |
| V2 | N() turned missing inputs into 0 | Required inputs are validated before use. |
| V2 | Inactive demo rows left in Production; PU-012 to PU-015 active in the fixture | Production has no records. Those purchases are inactive in the baseline. |

## Design decisions

- Effective dates apply by whole month. A record applies from the month containing Effective From through the month containing Effective To. Overlaps for the same item and scenario are rejected.
- Selection Code is the row number for a Base record and 1,000 times the row number for a scenario override, so one SUMIFS finds the applicable record and gives the override priority.
- For each plan family, active rows of the selected scenario replace the whole Base plan. Operating costs tagged with a non-Base scenario are added to the Base costs.
- Packaging stage is derived from the consumption driver. This keeps PK-004 (a cup consumed per physical unit sold).
- Each product belongs to one cost pool, held on the product.
- Payment Terms Master replaces separate lag overrides. Global sales and purchase tax rates moved to Tax Treatment Master.
- Recurring costs have explicit start and end months. The fixture costs run January to March.
- V2 loan LN-001 (12 months, interest only then principal) is expressed as a 13-month term with one grace month, which repays 10 per month from March.
- Fixed overhead rate is cost divided by the greater of normal capacity and actual driver. Shared payroll is allocated by gross output.
- Income tax accrues on cumulative pre-tax profit over the horizon.
- Shared fixed costs in profitability views are allocated by revenue share.
- INDEX/MATCH replaces XLOOKUP because the test engine does not support XLOOKUP.

## Worksheet register

| # | Worksheet | Class | Purpose | Granularity | Key | Rows | Upstream | Downstream |
|---|---|---|---|---|---|---|---|---|
| 1 | Start Here | GUIDE | The order in which to fill in and review the model. | One step | Step | 33 | - | - |
| 2 | User Guide | GUIDE | How the model works. | One topic | Topic | 17 | - | - |
| 3 | Navigation | GUIDE | Index of every worksheet. | One worksheet | Worksheet | 116 | - | - |
| 4 | ID Dictionary | GUIDE | Identifier families. IDs are unique within a family and never change. | One entity | Entity | 37 | - | - |
| 5 | Assumptions | DATA | Global assumptions and scenario selection. Blank means missing; 0 means confirmed zero. | One assumption | Assumption ID | 18 | - | Assumption Overrides, Resolved Assumptions, Model Checks |
| 6 | Assumption Overrides | DATA | Scenario-specific replacements for overridable global assumptions. | One assumption x scenario | Assumption ID + Scenario ID | 30 | Assumptions, Category Master | Resolved Assumptions, Model Checks |
| 7 | Category Master | DATA | Owner-editable lists. Keep each category in one contiguous block. | One allowed value | Category + Allowed Value | 80 | - | Assumption Overrides, Resolved Assumptions, Model Checks |
| 8 | Unit Conversion Master | DATA | Units and their conversion to a base unit. Units convert only within the same base unit. | One unit | Unit | 30 | - | Material Unit Cost, Recipe Line Calc, Model Checks |
| 9 | Resolved Assumptions | CALC | Effective value of every assumption for the selected scenario, with completeness checks. | One assumption or derived control | Assumption ID | 24 | Assumptions, Assumption Overrides, Category Master | Forecast Calendar, Scenario Resolution, Price Applicability Calc, Material Unit Cost, Wage Applicability Calc, Standard Labour Calc, Recipe Version Calc, Recipe Line Calc, Operating Cost Calc, Standard UPC, Standard SKU Cost, Channel Price Calc, Revenue Calc, Production Calc, Product Quantity Calc, Purchase Calc, Material Disposal Calc, Payroll Calc, Asset Calc, Session Calc, Overhead Calc, OPEX Calc, Recurring OPEX Calc, Loan Calc, Loan Schedule Calc, Owner Financing Calc, Tax Calc, Coverage Check, Monthly Readiness, Model Checks, P&L Annual, Cash Flow Annual, Balance Sheet Annual, Company Profitability, SKU Profitability, Channel Profitability, Activity Profitability, Product Profitability, Funding Analysis, Scenario Summary, Model Readiness |
| 10 | Forecast Calendar | CALC | Forecast months derived from the start month, horizon and fiscal year end. | One forecast month | Month Index | 36 | Resolved Assumptions | Monthly COGS, Monthly OPEX, Financing Calc, Working Capital Calc, Pre-Tax Profit Calc, Tax Calc, Financial Position Calc, Monthly Readiness, P&L Monthly, P&L Annual, Cash Flow Monthly, Cash Flow Annual, Balance Sheet Monthly, Balance Sheet Annual, Company Profitability, Funding Analysis, Financial Ratios |
| 11 | Scenario Resolution | CALC | For each plan, the selected scenario's own rows replace Base when it has any active rows. | One plan family | Plan Family | 10 | Resolved Assumptions, Operational Keys, Sales Plan, Production Plan, Shift Plan, Purchase Plan, Material Disposal Plan, OPEX Plan, CAPEX Plan, Loan Terms, Owner Financing | Revenue Calc, Production Calc, Product Quantity Calc, Purchase Calc, Material Disposal Calc, Payroll Calc, Asset Calc, OPEX Calc, Loan Calc, Owner Financing Calc, Coverage Check |
| 12 | Payment Terms Master | DATA | Settlement timing and processing fees for customers, processors and suppliers. | One payment term | Payment Terms ID | 20 | - | Supplier Master, Sales Channel Master, Customer Master, Sales Plan, Purchase Plan, Revenue Calc, Purchase Calc, Model Checks |
| 13 | Tax Treatment Master | DATA | Sales and purchase tax rates. Enter 0 for an exempt treatment. | One tax treatment | Tax Treatment ID | 10 | - | Ingredients Master, Selling SKU Master, Channel Price Master, Sales Plan, Revenue Calc, Purchase Calc, Model Checks |
| 14 | Supplier Master | DATA | Suppliers and their default payment terms. | One supplier | Supplier ID | 20 | Payment Terms Master | Ingredients Master, Supplier Price Master, Purchase Plan, Purchase Calc, Model Checks |
| 15 | Sales Channel Master | DATA | Sales channels and their default settlement terms. | One channel | Channel ID | 10 | Payment Terms Master | Customer Master, Channel Price Master, Sales Plan, OPEX Plan, Revenue Calc, Model Checks, P&L Monthly, Channel Profitability |
| 16 | Customer Master | DATA | Customers. Customer terms, when given, replace the channel terms. | One customer | Customer ID | 30 | Payment Terms Master, Sales Channel Master | Sales Plan, Revenue Calc, Model Checks |
| 17 | Ingredients Master | DATA | Ingredients, packaging and consumables. | One material | Material ID | 40 | Tax Treatment Master, Supplier Master | Supplier Price Master, Recipe Composition, Packaging Composition, Purchase Plan, Material Disposal Plan, Opening Inventory, Price Applicability Calc, Material Unit Cost, Purchase Calc, Coverage Check, Model Checks |
| 18 | Supplier Price Master | DATA | Effective-dated supplier prices. Blank price is missing; 0 is a confirmed zero price. | One price record | Price Record ID | 80 | Supplier Master, Ingredients Master | Price Applicability Calc, Coverage Check, Model Checks |
| 19 | Recipe Master | DATA | Stable identity of each component or finished recipe. | One recipe | Recipe ID | 30 | - | Recipe Version Register, Recipe Composition, Recipe Labour Mapping, Physical Product Master, Recipe Version Calc, Recipe Line Calc, Component Cost Calc, Model Checks |
| 20 | Recipe Version Register | DATA | Effective-dated versions of each recipe. | One recipe version | Recipe Version ID | 40 | Recipe Master | Recipe Composition, Recipe Version Calc, Recipe Line Calc, Coverage Check, Model Checks |
| 21 | Recipe Composition | DATA | Inputs consumed by one batch of a recipe version. | One recipe line | Recipe Line ID | 100 | Ingredients Master, Recipe Master, Recipe Version Register | Recipe Line Calc, Material Requirements, Coverage Check, Model Checks |
| 22 | Labour Master | DATA | Stable identity of each labour role. | One labour role | Labour Role ID | 20 | - | Wage History, Standard Labour Activities, Shift Plan, Payroll Calc, Model Checks |
| 23 | Wage History | DATA | Effective-dated hourly wages. | One wage record | Wage Record ID | 30 | Labour Master | Wage Applicability Calc, Coverage Check, Model Checks |
| 24 | Standard Labour Activities | DATA | Standard tasks used for standard costing only. | One standard task | Standard Activity ID | 30 | Labour Master | Recipe Labour Mapping, Standard Labour Calc, Model Checks |
| 25 | Recipe Labour Mapping | DATA | Standard tasks required by one batch of a recipe. | One recipe x task | Map ID | 40 | Recipe Master, Standard Labour Activities | Standard Labour Calc, Coverage Check, Model Checks |
| 26 | Cost Pool Master | DATA | Manufacturing overhead pools and their normal monthly capacity. | One cost pool | Cost Pool ID | 12 | - | Operating Cost Master, Physical Product Master, Production Session Master, CAPEX Plan, Operating Cost Calc, Standard Overhead Rates, Coverage Check, Model Checks |
| 27 | Operating Cost Master | DATA | Overhead and operating expenses. Recurring costs apply between the effective dates. | One operating cost | Operating Cost ID | 30 | Cost Pool Master | OPEX Plan, Operating Cost Calc, Coverage Check, Model Checks |
| 28 | Physical Product Master | DATA | Items produced or prepared. | One physical product | Physical Product ID | 30 | Recipe Master, Cost Pool Master | SKU Composition, Packaging Composition, Operational Keys, Production Plan, Shift Plan, Standard UPC, Production Calc, Coverage Check, Model Checks, Product Profitability |
| 29 | Selling SKU Master | DATA | What the customer buys. | One selling SKU | Selling SKU ID | 30 | Tax Treatment Master | SKU Composition, Channel Price Master, Packaging Composition, Sales Plan, Standard SKU Cost, Revenue Calc, Coverage Check, Model Checks, SKU Profitability |
| 30 | SKU Composition | DATA | Physical products inside each selling SKU (up to 4 lines per SKU). | One SKU contents line | Composition ID | 60 | Physical Product Master, Selling SKU Master | SKU Composition Calc, Coverage Check, Model Checks |
| 31 | Channel Price Master | DATA | Effective-dated selling prices by SKU and channel. | One channel price record | Channel Price ID | 60 | Tax Treatment Master, Sales Channel Master, Selling SKU Master | Channel Price Calc, Coverage Check, Model Checks |
| 32 | Packaging Composition | DATA | Packaging consumed in production or at sale. The stage follows from the driver. | One packaging line | Packaging Composition ID | 50 | Ingredients Master, Physical Product Master, Selling SKU Master | Packaging Line Calc, Packaging Requirements, Coverage Check, Model Checks |
| 33 | Activity Master | DATA | Events and ongoing activities. | One activity | Activity ID | 40 | - | Supply Pool Master, Sales Plan, Production Plan, Shift Plan, OPEX Plan, Revenue Calc, Model Checks, Activity Profitability |
| 34 | Supply Pool Master | DATA | Supply pools: one selling day, or a labelled monthly approximation. | One supply pool | Supply Pool ID | 36 | Activity Master | Operational Keys, Sales Plan, Production Plan, Shift Plan, Revenue Calc, Production Calc, Model Checks |
| 35 | Production Session Master | DATA | Production sessions. Session counts and kitchen hours drive session-based overhead. | One production session | Production Session ID | 400 | Cost Pool Master | Production Plan, Shift Plan, Production Calc, Session Calc, Coverage Check, Model Checks |
| 36 | Operational Keys | DATA | Register of every month, supply pool and product combination used by sales or production. | One scenario x month x pool x product | Operational Key ID | 800 | Physical Product Master, Supply Pool Master | Scenario Resolution, Product Quantity Calc, Coverage Check, Model Checks |
| 37 | Sales Plan | DATA | Requested and approved sales. | One sales line | Sales Plan ID | 800 | Payment Terms Master, Tax Treatment Master, Sales Channel Master, Customer Master, Selling SKU Master, Activity Master, Supply Pool Master | Scenario Resolution, Revenue Calc, Coverage Check, Model Checks |
| 38 | Production Plan | DATA | Gross production by supply pool and session. Leave gross blank for made-to-order products. | One production line | Production Plan ID | 400 | Physical Product Master, Activity Master, Supply Pool Master, Production Session Master | Scenario Resolution, Production Calc, Coverage Check, Model Checks |
| 39 | Shift Plan | DATA | Paid shifts. A shift with a session and no product is shared by all products of that session. | One shift | Shift Plan ID | 400 | Labour Master, Physical Product Master, Activity Master, Supply Pool Master, Production Session Master | Scenario Resolution, Payroll Calc, Coverage Check, Model Checks |
| 40 | Purchase Plan | DATA | Planned material purchases in purchase units. | One purchase | Purchase Plan ID | 400 | Payment Terms Master, Supplier Master, Ingredients Master | Scenario Resolution, Purchase Calc, Coverage Check, Model Checks |
| 41 | Material Disposal Plan | DATA | Expired or discarded raw materials and packaging. | One disposal | Disposal ID | 50 | Ingredients Master | Scenario Resolution, Material Disposal Calc, Coverage Check, Model Checks |
| 42 | OPEX Plan | DATA | Month-specific expenses and replacements of recurring expenses. | One expense plan line | OPEX Plan ID | 200 | Sales Channel Master, Operating Cost Master, Activity Master | Scenario Resolution, OPEX Calc, Coverage Check, Model Checks |
| 43 | CAPEX Plan | DATA | New and existing fixed assets. | One asset | Asset ID | 24 | Cost Pool Master | Scenario Resolution, Asset Calc, Coverage Check, Model Checks |
| 44 | Loan Terms | DATA | New and existing loans. | One loan | Loan ID | 20 | - | Scenario Resolution, Loan Schedule, Loan Calc, Coverage Check, Model Checks |
| 45 | Loan Schedule | DATA | Contractual principal repayments for loans using the Custom method. | One scheduled repayment | Schedule ID | 240 | Loan Terms | Loan Schedule Calc, Model Checks |
| 46 | Owner Financing | DATA | Owner contributions and distributions. | One owner transaction | Owner Financing ID | 40 | - | Scenario Resolution, Owner Financing Calc, Coverage Check, Model Checks |
| 47 | Opening Inventory | DATA | Material stock on hand at the start of the forecast. | One material | Material ID | 50 | Ingredients Master | Inventory Calc, Opening Balance Calc, Model Checks |
| 48 | Opening Balances | DATA | Opening balances. Enter 0 where there is none. Accounts with detail are derived from that detail. | One opening account | Account ID | 12 | - | Opening Balance Calc |
| 49 | Price Applicability Calc | CALC | Price records eligible for the selected scenario, with their effective window. | One price record | Price Record ID | 80 | Resolved Assumptions, Ingredients Master, Supplier Price Master, Material Unit Cost | Material Unit Cost, Purchase Calc, Coverage Check, Model Checks |
| 50 | Material Unit Cost | CALC | Standard cost per usable unit of each material at the as-of date. | One material | Material ID | 40 | Unit Conversion Master, Resolved Assumptions, Ingredients Master, Price Applicability Calc | Price Applicability Calc, Recipe Line Calc, Packaging Line Calc, Purchase Calc, Material Disposal Calc, Material Requirements, Inventory Calc, Coverage Check, Model Checks |
| 51 | Wage Applicability Calc | CALC | Wage records eligible for the selected scenario. | One wage record | Wage Record ID | 30 | Resolved Assumptions, Wage History | Standard Labour Calc, Payroll Calc, Coverage Check, Model Checks |
| 52 | Standard Labour Calc | CALC | Standard labour cost of each task mapped to a recipe. | One recipe x task | Map ID | 40 | Resolved Assumptions, Standard Labour Activities, Recipe Labour Mapping, Wage Applicability Calc | Component Cost Calc, Recipe Unit Cost, Coverage Check, Model Checks |
| 53 | Recipe Version Calc | CALC | Recipe versions eligible for the selected scenario. | One recipe version | Recipe Version ID | 40 | Resolved Assumptions, Recipe Master, Recipe Version Register | Recipe Line Calc, Component Cost Calc, Recipe Unit Cost, Standard UPC, Production Calc, Product Quantity Calc, Recipe Demand Calc, Material Requirements, Forecast UPC, Coverage Check, Model Checks |
| 54 | Recipe Line Calc | CALC | Normalizes each recipe line to base units and costs it at standard rates. | One recipe line | Recipe Line ID | 100 | Unit Conversion Master, Resolved Assumptions, Recipe Master, Recipe Version Register, Recipe Composition, Material Unit Cost, Recipe Version Calc, Component Cost Calc | Component Cost Calc, Recipe Unit Cost, Recipe Demand Calc, Material Requirements, Coverage Check |
| 55 | Component Cost Calc | CALC | Standard batch and unit cost of each component recipe version. | One recipe version | Recipe Version ID | 40 | Recipe Master, Standard Labour Calc, Recipe Version Calc, Recipe Line Calc | Recipe Line Calc, Model Checks, DEMO Regression |
| 56 | Recipe Unit Cost | CALC | Standard material and labour cost of each finished recipe version. | One recipe version | Recipe Version ID | 40 | Standard Labour Calc, Recipe Version Calc, Recipe Line Calc | Standard UPC, Production Calc, Model Checks, DEMO Regression |
| 57 | Operating Cost Calc | CALC | Operating costs in scope, with effective windows and standard rates. | One operating cost | Operating Cost ID | 30 | Resolved Assumptions, Cost Pool Master, Operating Cost Master | Standard Overhead Rates, Overhead Calc, OPEX Calc, Recurring OPEX Calc, Coverage Check, Model Checks |
| 58 | Standard Overhead Rates | CALC | Standard overhead per driver unit for each cost pool. | One cost pool | Cost Pool ID | 12 | Cost Pool Master, Operating Cost Calc | Standard UPC, Overhead Calc, Coverage Check, Model Checks |
| 59 | Packaging Line Calc | CALC | Stage and standard cost of each packaging line. | One packaging line | Packaging Composition ID | 50 | Packaging Composition, Material Unit Cost | Standard UPC, Standard SKU Cost, Revenue Calc, Packaging Requirements, Coverage Check, Model Checks |
| 60 | Standard UPC | CALC | Standard unit production cost of each physical product at normal capacity. | One physical product | Physical Product ID | 30 | Resolved Assumptions, Physical Product Master, Recipe Version Calc, Recipe Unit Cost, Standard Overhead Rates, Packaging Line Calc | SKU Composition Calc, Production Calc, Product Quantity Calc, Forecast UPC, Coverage Check, Model Checks, Product Profitability |
| 61 | SKU Composition Calc | CALC | Assigns each active composition line a slot and costs it at standard rates. | One SKU contents line | Composition ID | 60 | SKU Composition, Standard UPC | Standard SKU Cost, Sales Quantity Expansion, Coverage Check |
| 62 | Standard SKU Cost | CALC | Standard cost of each selling SKU. | One selling SKU | Selling SKU ID | 30 | Resolved Assumptions, Selling SKU Master, Packaging Line Calc, SKU Composition Calc | Revenue Calc, Coverage Check, Model Checks, SKU Profitability |
| 63 | Channel Price Calc | CALC | Channel prices eligible for the selected scenario. | One channel price record | Channel Price ID | 60 | Resolved Assumptions, Channel Price Master | Revenue Calc, Coverage Check, Model Checks |
| 64 | Revenue Calc | CALC | Prices each sales line and derives revenue, tax, fees and collection timing. | One sales line | Sales Plan ID | 800 | Resolved Assumptions, Scenario Resolution, Payment Terms Master, Tax Treatment Master, Sales Channel Master, Customer Master, Selling SKU Master, Activity Master, Supply Pool Master, Sales Plan, Packaging Line Calc, Standard SKU Cost, Channel Price Calc | Sales Quantity Expansion, Packaging Requirements, Sales Margin Calc, Monthly COGS, Monthly OPEX, Working Capital Calc, Tax Calc, Coverage Check, Monthly Readiness, Model Checks, P&L Monthly |
| 65 | Sales Quantity Expansion | CALC | Converts each sales line into the physical products it consumes. | One sales line x composition slot | Sales Plan ID + Slot | 3200 | SKU Composition Calc, Revenue Calc, Product Quantity Calc | Production Calc, Product Quantity Calc, Sales COGS Calc, Coverage Check, Monthly Readiness, Model Checks |
| 66 | Production Calc | CALC | Resolves yield, recipe version and output of each production line. | One production line | Production Plan ID | 400 | Resolved Assumptions, Scenario Resolution, Physical Product Master, Supply Pool Master, Production Session Master, Production Plan, Recipe Version Calc, Recipe Unit Cost, Standard UPC, Sales Quantity Expansion, Product Quantity Calc | Product Quantity Calc, Recipe Demand Calc, Payroll Calc, Labour Allocation Calc, Session Calc, Overhead Calc, Coverage Check, Monthly Readiness, Model Checks |
| 67 | Product Quantity Calc | CALC | Reconciles supply and demand inside each supply pool. | One scenario x month x pool x product | Operational Key ID | 800 | Resolved Assumptions, Scenario Resolution, Operational Keys, Recipe Version Calc, Standard UPC, Sales Quantity Expansion, Production Calc | Sales Quantity Expansion, Production Calc, Packaging Requirements, Forecast UPC, Product COGS Calc, Coverage Check, Monthly Readiness, Model Checks, Product Profitability |
| 68 | Purchase Calc | CALC | Values each purchase and derives tax and payment timing. | One purchase | Purchase Plan ID | 400 | Resolved Assumptions, Scenario Resolution, Payment Terms Master, Tax Treatment Master, Supplier Master, Ingredients Master, Purchase Plan, Price Applicability Calc, Material Unit Cost | Inventory Calc, Working Capital Calc, Tax Calc, Coverage Check, Monthly Readiness, Model Checks |
| 69 | Material Disposal Calc | CALC | Material disposals in scope. | One disposal | Disposal ID | 50 | Resolved Assumptions, Scenario Resolution, Material Disposal Plan, Material Unit Cost | Inventory Calc, Coverage Check, Monthly Readiness, Model Checks |
| 70 | Recipe Demand Calc | CALC | Monthly output required from each recipe version and its forecast material cost. | One recipe version x month | Recipe Version ID + Month Index | 1440 | Recipe Version Calc, Recipe Line Calc, Production Calc, Material Requirements | Material Requirements, Forecast UPC, Monthly Readiness, Model Checks |
| 71 | Material Requirements | CALC | Monthly material consumption of each recipe line, valued at the inventory issue rate. | One recipe line x month | Recipe Line ID + Month Index | 3600 | Recipe Composition, Material Unit Cost, Recipe Version Calc, Recipe Line Calc, Recipe Demand Calc, Inventory Calc | Recipe Demand Calc, Inventory Calc, Monthly COGS, Monthly Readiness, Model Checks |
| 72 | Packaging Requirements | CALC | Monthly packaging consumption of each packaging line, valued at the inventory issue rate. | One packaging line x month | Packaging Composition ID + Month Index | 1800 | Packaging Composition, Packaging Line Calc, Revenue Calc, Product Quantity Calc, Inventory Calc | Inventory Calc, Forecast UPC, Sales COGS Calc, Sales Margin Calc, Monthly COGS, Monthly Readiness, Model Checks |
| 73 | Inventory Calc | CALC | Monthly weighted-average roll-forward of each material in usable base units. | One material x month | Material ID + Month Index | 1440 | Opening Inventory, Material Unit Cost, Purchase Calc, Material Disposal Calc, Material Requirements, Packaging Requirements | Material Requirements, Packaging Requirements, Monthly COGS, Working Capital Calc, Monthly Readiness, Model Checks |
| 74 | Payroll Calc | CALC | Cost of each paid shift, counted once. | One shift | Shift Plan ID | 400 | Resolved Assumptions, Scenario Resolution, Labour Master, Shift Plan, Wage Applicability Calc, Production Calc | Labour Allocation Calc, Monthly COGS, Monthly OPEX, Coverage Check, Monthly Readiness, Model Checks |
| 75 | Labour Allocation Calc | CALC | Share of session and product payroll carried by each production line. | One production line | Production Plan ID | 400 | Production Calc, Payroll Calc | Forecast UPC |
| 76 | Asset Calc | CALC | Depreciation parameters of each asset. | One asset | Asset ID | 24 | Resolved Assumptions, Scenario Resolution, CAPEX Plan | Depreciation Calc, Opening Balance Calc, Coverage Check, Model Checks |
| 77 | Depreciation Calc | CALC | Monthly straight-line depreciation and asset balances. Existing assets depreciate over the remaining life entered. | One asset x month | Asset ID + Month Index | 864 | Asset Calc | Overhead Calc, Monthly COGS, Monthly OPEX, Pre-Tax Profit Calc, Financial Position Calc |
| 78 | Session Calc | CALC | Sessions and kitchen hours by cost pool. | One production session | Production Session ID | 400 | Resolved Assumptions, Production Session Master, Production Calc | Overhead Calc, Coverage Check |
| 79 | Overhead Calc | CALC | Variable and fixed overhead by cost pool and month, absorbed at normal capacity. | One cost pool x month | Cost Pool ID + Month Index | 432 | Resolved Assumptions, Operating Cost Calc, Standard Overhead Rates, Production Calc, Depreciation Calc, Session Calc | Forecast UPC, Monthly COGS, Monthly Readiness, Model Checks |
| 80 | Forecast UPC | CALC | Forecast manufacturing cost of each operational key. | One scenario x month x pool x product | Operational Key ID | 800 | Recipe Version Calc, Standard UPC, Product Quantity Calc, Recipe Demand Calc, Packaging Requirements, Labour Allocation Calc, Overhead Calc | Product COGS Calc, Sales COGS Calc, Monthly COGS, Coverage Check, Product Profitability, DEMO Regression |
| 81 | Product COGS Calc | CALC | Splits forecast manufacturing cost between units sold and units disposed. | One scenario x month x pool x product | Operational Key ID | 800 | Product Quantity Calc, Forecast UPC | Monthly COGS, Coverage Check, Product Profitability |
| 82 | Sales COGS Calc | CALC | Forecast cost of the products consumed by each sales line. | One sales line x composition slot | Sales Plan ID + Slot | 3200 | Sales Quantity Expansion, Packaging Requirements, Forecast UPC | Sales Margin Calc |
| 83 | Sales Margin Calc | CALC | Revenue, cost and margin of each sales line. | One sales line | Sales Plan ID | 800 | Revenue Calc, Packaging Requirements, Sales COGS Calc | Monthly COGS, Coverage Check, Model Checks, SKU Profitability, Channel Profitability, Activity Profitability |
| 84 | Monthly COGS | CALC | Monthly manufacturing cost reconciliation and cost of goods sold. | One forecast month | Month Index | 36 | Forecast Calendar, Revenue Calc, Material Requirements, Packaging Requirements, Inventory Calc, Payroll Calc, Depreciation Calc, Overhead Calc, Forecast UPC, Product COGS Calc, Sales Margin Calc, Monthly Readiness | Pre-Tax Profit Calc, Financial Position Calc, Monthly Readiness, Model Checks, P&L Monthly, Company Profitability, SKU Profitability, Channel Profitability, Activity Profitability, DEMO Regression |
| 85 | OPEX Calc | CALC | Resolves each planned expense. | One expense plan line | OPEX Plan ID | 200 | Resolved Assumptions, Scenario Resolution, OPEX Plan, Operating Cost Calc | Recurring OPEX Calc, Monthly OPEX, Coverage Check, Monthly Readiness, Model Checks, Channel Profitability, Activity Profitability |
| 86 | Recurring OPEX Calc | CALC | Recurring operating expenses by month. | One operating cost x month | Operating Cost ID + Month Index | 1080 | Resolved Assumptions, Operating Cost Calc, OPEX Calc | Monthly OPEX |
| 87 | Monthly OPEX | CALC | Monthly operating expenses. | One forecast month | Month Index | 36 | Forecast Calendar, Revenue Calc, Payroll Calc, Depreciation Calc, OPEX Calc, Recurring OPEX Calc | Pre-Tax Profit Calc, P&L Monthly, Company Profitability, SKU Profitability, Channel Profitability, Activity Profitability |
| 88 | Loan Calc | CALC | Repayment parameters of each loan. | One loan | Loan ID | 20 | Resolved Assumptions, Scenario Resolution, Loan Terms, Loan Schedule Calc | Loan Schedule Calc, Debt Calc, Opening Balance Calc, Coverage Check, Model Checks |
| 89 | Loan Schedule Calc | CALC | Scheduled custom repayments for loans in scope. | One scheduled repayment | Schedule ID | 240 | Resolved Assumptions, Loan Schedule, Loan Calc | Loan Calc, Debt Calc, Monthly Readiness, Model Checks |
| 90 | Debt Calc | CALC | Monthly principal, interest and fees for each loan. | One loan x month | Loan ID + Month Index | 720 | Loan Calc, Loan Schedule Calc | Financing Calc, Monthly Readiness, Model Checks |
| 91 | Owner Financing Calc | CALC | Owner transactions in scope. | One owner transaction | Owner Financing ID | 40 | Resolved Assumptions, Scenario Resolution, Owner Financing | Financing Calc, Coverage Check, Monthly Readiness, Model Checks |
| 92 | Financing Calc | CALC | Monthly debt and owner financing totals. | One forecast month | Month Index | 36 | Forecast Calendar, Debt Calc, Owner Financing Calc | Pre-Tax Profit Calc, Financial Position Calc, Funding Analysis, Financial Ratios, Scenario Summary |
| 93 | Opening Balance Calc | CALC | Resolved opening balances and settlement timing. | One opening account | Account ID | 12 | Opening Inventory, Opening Balances, Asset Calc, Loan Calc | Working Capital Calc, Tax Calc, Financial Position Calc, Model Checks |
| 94 | Working Capital Calc | CALC | Monthly receivables, payables and inventory. | One forecast month | Month Index | 36 | Forecast Calendar, Revenue Calc, Purchase Calc, Inventory Calc, Opening Balance Calc | Financial Position Calc |
| 95 | Pre-Tax Profit Calc | CALC | Monthly profit before income tax. | One forecast month | Month Index | 36 | Forecast Calendar, Depreciation Calc, Monthly COGS, Monthly OPEX, Financing Calc | Tax Calc, Financial Position Calc, P&L Monthly, Company Profitability, Financial Ratios, Scenario Summary, DEMO Regression |
| 96 | Tax Calc | CALC | Monthly sales tax and income tax. Income tax accrues on cumulative pre-tax profit. | One forecast month | Month Index | 36 | Resolved Assumptions, Forecast Calendar, Revenue Calc, Purchase Calc, Opening Balance Calc, Pre-Tax Profit Calc | Financial Position Calc, P&L Monthly |
| 97 | Financial Position Calc | CALC | Integrates cash flow and balance sheet from the schedules. | One forecast month | Month Index | 36 | Forecast Calendar, Depreciation Calc, Monthly COGS, Financing Calc, Opening Balance Calc, Working Capital Calc, Pre-Tax Profit Calc, Tax Calc | Monthly Readiness, Model Checks, P&L Monthly, Cash Flow Monthly, Balance Sheet Monthly, Funding Analysis, Financial Ratios, Scenario Summary, DEMO Regression |
| 98 | Coverage Check | CALC | Confirms that every in-scope record reaches its calculation with the same identity and granularity. | One coverage relationship | Coverage ID | 43 | Resolved Assumptions, Scenario Resolution, Ingredients Master, Supplier Price Master, Recipe Version Register, Recipe Composition, Wage History, Recipe Labour Mapping, Cost Pool Master, Operating Cost Master, Physical Product Master, Selling SKU Master, SKU Composition, Channel Price Master, Packaging Composition, Production Session Master, Operational Keys, Sales Plan, Production Plan, Shift Plan, Purchase Plan, Material Disposal Plan, OPEX Plan, CAPEX Plan, Loan Terms, Owner Financing, Price Applicability Calc, Material Unit Cost, Wage Applicability Calc, Standard Labour Calc, Recipe Version Calc, Recipe Line Calc, Operating Cost Calc, Standard Overhead Rates, Packaging Line Calc, Standard UPC, SKU Composition Calc, Standard SKU Cost, Channel Price Calc, Revenue Calc, Sales Quantity Expansion, Production Calc, Product Quantity Calc, Purchase Calc, Material Disposal Calc, Payroll Calc, Asset Calc, Session Calc, Forecast UPC, Product COGS Calc, Sales Margin Calc, OPEX Calc, Loan Calc, Owner Financing Calc | Model Checks |
| 99 | Monthly Readiness | CALC | Failures by month and the readiness gates used by every output. | One forecast month | Month Index | 36 | Resolved Assumptions, Forecast Calendar, Revenue Calc, Sales Quantity Expansion, Production Calc, Product Quantity Calc, Purchase Calc, Material Disposal Calc, Recipe Demand Calc, Material Requirements, Packaging Requirements, Inventory Calc, Payroll Calc, Overhead Calc, Monthly COGS, OPEX Calc, Loan Schedule Calc, Debt Calc, Owner Financing Calc, Financial Position Calc, Model Checks | Monthly COGS, P&L Monthly, P&L Annual, Cash Flow Monthly, Cash Flow Annual, Balance Sheet Monthly, Company Profitability, SKU Profitability, Channel Profitability, Activity Profitability, Product Profitability, Funding Analysis, Financial Ratios, Scenario Summary, Model Readiness |
| 100 | Model Checks | OUTPUT | Live integrity checks. No fixture expectations are tested here. | One check | Check ID | 45 | Assumptions, Assumption Overrides, Category Master, Unit Conversion Master, Resolved Assumptions, Payment Terms Master, Tax Treatment Master, Supplier Master, Sales Channel Master, Customer Master, Ingredients Master, Supplier Price Master, Recipe Master, Recipe Version Register, Recipe Composition, Labour Master, Wage History, Standard Labour Activities, Recipe Labour Mapping, Cost Pool Master, Operating Cost Master, Physical Product Master, Selling SKU Master, SKU Composition, Channel Price Master, Packaging Composition, Activity Master, Supply Pool Master, Production Session Master, Operational Keys, Sales Plan, Production Plan, Shift Plan, Purchase Plan, Material Disposal Plan, OPEX Plan, CAPEX Plan, Loan Terms, Loan Schedule, Owner Financing, Opening Inventory, Price Applicability Calc, Material Unit Cost, Wage Applicability Calc, Standard Labour Calc, Recipe Version Calc, Component Cost Calc, Recipe Unit Cost, Operating Cost Calc, Standard Overhead Rates, Packaging Line Calc, Standard UPC, Standard SKU Cost, Channel Price Calc, Revenue Calc, Sales Quantity Expansion, Production Calc, Product Quantity Calc, Purchase Calc, Material Disposal Calc, Recipe Demand Calc, Material Requirements, Packaging Requirements, Inventory Calc, Payroll Calc, Asset Calc, Overhead Calc, Sales Margin Calc, Monthly COGS, OPEX Calc, Loan Calc, Loan Schedule Calc, Debt Calc, Owner Financing Calc, Opening Balance Calc, Financial Position Calc, Coverage Check, SKU Profitability, Channel Profitability, Activity Profitability, Funding Analysis | Monthly Readiness, Model Readiness |
| 101 | P&L Monthly | OUTPUT | Monthly p&l for the selected scenario. | One line item; months across | Line Item | 45 | Forecast Calendar, Sales Channel Master, Revenue Calc, Monthly COGS, Monthly OPEX, Pre-Tax Profit Calc, Tax Calc, Financial Position Calc, Monthly Readiness | P&L Annual |
| 102 | P&L Annual | OUTPUT | Annual p&l. Flows are summed; balances use the period end. | One line item; fiscal years across | Line Item | 46 | Resolved Assumptions, Forecast Calendar, Monthly Readiness, P&L Monthly | - |
| 103 | Cash Flow Monthly | OUTPUT | Monthly cash flow for the selected scenario. | One line item; months across | Line Item | 23 | Forecast Calendar, Financial Position Calc, Monthly Readiness | Cash Flow Annual |
| 104 | Cash Flow Annual | OUTPUT | Annual cash flow. Flows are summed; balances use the period end. | One line item; fiscal years across | Line Item | 24 | Resolved Assumptions, Forecast Calendar, Monthly Readiness, Cash Flow Monthly | - |
| 105 | Balance Sheet Monthly | OUTPUT | Monthly balance sheet for the selected scenario. | One line item; months across | Line Item | 25 | Forecast Calendar, Financial Position Calc, Monthly Readiness | Balance Sheet Annual |
| 106 | Balance Sheet Annual | OUTPUT | Annual balance sheet. Flows are summed; balances use the period end. | One line item; fiscal years across | Line Item | 26 | Resolved Assumptions, Forecast Calendar, Balance Sheet Monthly | - |
| 107 | Company Profitability | OUTPUT | Monthly contribution margin and break-even. Payroll and fixed overhead are treated as fixed. | One forecast month | Month Index | 36 | Resolved Assumptions, Forecast Calendar, Monthly COGS, Monthly OPEX, Pre-Tax Profit Calc, Monthly Readiness | - |
| 108 | SKU Profitability | OUTPUT | Profitability for the analysis window on Assumptions. Shared fixed costs are allocated by revenue share. | One selling SKU | Selling SKU ID | 30 | Resolved Assumptions, Selling SKU Master, Standard SKU Cost, Sales Margin Calc, Monthly COGS, Monthly OPEX, Monthly Readiness | Model Checks |
| 109 | Channel Profitability | OUTPUT | Profitability for the analysis window on Assumptions. Shared fixed costs are allocated by revenue share. | One channel | Channel ID | 10 | Resolved Assumptions, Sales Channel Master, Sales Margin Calc, Monthly COGS, OPEX Calc, Monthly OPEX, Monthly Readiness | Model Checks |
| 110 | Activity Profitability | OUTPUT | Profitability for the analysis window on Assumptions. Shared fixed costs are allocated by revenue share. | One activity | Activity ID | 40 | Resolved Assumptions, Activity Master, Sales Margin Calc, Monthly COGS, OPEX Calc, Monthly OPEX, Monthly Readiness | Model Checks |
| 111 | Product Profitability | OUTPUT | Physical product volumes and costs for the analysis window. Revenue is held at SKU level. | One physical product | Physical Product ID | 30 | Resolved Assumptions, Physical Product Master, Standard UPC, Product Quantity Calc, Forecast UPC, Product COGS Calc, Monthly Readiness | - |
| 112 | Funding Analysis | OUTPUT | Funding gap against the minimum desired cash. The gap is analysis only and adds no funding. | One forecast month | Month Index | 36 | Resolved Assumptions, Forecast Calendar, Financing Calc, Financial Position Calc, Monthly Readiness | Model Checks, Scenario Summary, Model Readiness |
| 113 | Financial Ratios | OUTPUT | Monthly ratios. A zero or negative denominator gives N/A. | One ratio; months across | Ratio | 16 | Forecast Calendar, Financing Calc, Pre-Tax Profit Calc, Financial Position Calc, Monthly Readiness | - |
| 114 | Scenario Summary | OUTPUT | Full-horizon results of the selected scenario. Change the scenario on Assumptions. | One measure | Measure | 12 | Resolved Assumptions, Financing Calc, Pre-Tax Profit Calc, Financial Position Calc, Monthly Readiness, Funding Analysis | - |
| 115 | Model Readiness | OUTPUT | Overall readiness of the model. | One measure | Measure | 10 | Resolved Assumptions, Monthly Readiness, Model Checks, Funding Analysis | - |
| 116 | DEMO Regression | OUTPUT | DEMO only. Compares results with the original fixture. It never affects readiness. | One assertion | Assertion ID | 17 | Component Cost Calc, Recipe Unit Cost, Forecast UPC, Monthly COGS, Pre-Tax Profit Calc, Financial Position Calc | - |

## Migration summary by V2 logical table

| V2 sheet | V2 logical table | V3 sheet | Status | Note |
|---|---|---|---|---|
| 00_Guide | Guide text | Start Here | SPLIT |  |
| 01_Assumptions | Assumptions | Assumptions | MIGRATED | Global tax rates duplicated the Tax Treatment table; each rate now lives once. Y/N confirmation flags are replaced by the Status of each assumption. |
| 01_Assumptions | Validity flags (D33:D36) | Resolved Assumptions | MIGRATED |  |
| 01_Assumptions | Calendar G39:H75 and CalMirror BR39 on every sheet | Forecast Calendar | CONSOLIDATED |  |
| (new in v6) | Category lists | Category Master | NEW (v6) |  |
| (new in v6) | Unit conversions | Unit Conversion Master | NEW (v6) |  |
| (new) | Scenario overrides of global assumptions | Assumption Overrides | NEW |  |
| 02_Materials | Materials Entity | Ingredients Master | MIGRATED |  |
| 02_Materials | Supplier Price Records | Supplier Price Master | MIGRATED |  |
| 02_Materials | Purchase Price Month Expansion | Purchase Calc | REPLACED |  |
| 03_Recipes | Recipe Headers | Recipe Version Register | SPLIT |  |
| 03_Recipes | Recipe Lines | Recipe Composition | MIGRATED |  |
| 04_Products | Physical Products | Physical Product Master | MIGRATED |  |
| 04_Products | Selling SKU Master | Selling SKU Master | MIGRATED |  |
| 04_Products | Channel Price Table | Channel Price Master | MIGRATED |  |
| 04_Products | SKU Composition | SKU Composition | MIGRATED |  |
| 04_Products | Packaging Composition | Packaging Composition | MIGRATED |  |
| 05_Labour | Labour Roles | Labour Master | MIGRATED |  |
| 05_Labour | Wage History | Wage History | MIGRATED |  |
| 05_Labour | Standard Activities | Standard Labour Activities | MIGRATED |  |
| 05_Labour | Recipe Activity Mapping | Recipe Labour Mapping | MIGRATED |  |
| 06_Operating Costs | Operating Cost Master | Operating Cost Master | MIGRATED |  |
| 06_Operating Costs | Product Cost Pool Map | Physical Product Master | CONSOLIDATED | Each product belongs to exactly one cost pool, so the pool is an attribute of the product. |
| 06_Operating Costs | Cost Pool Register | Cost Pool Master | MIGRATED |  |
| 07_Trading Terms | Channels / Customers / Tax (mixed records) | Sales Channel Master | SPLIT |  |
| 07_Trading Terms | Channel Settlement Terms | Payment Terms Master | CONSOLIDATED |  |
| 07_Trading Terms | Supplier Payment Terms | Supplier Master | MIGRATED |  |
| 07_Trading Terms | Tax Treatments | Tax Treatment Master | MIGRATED |  |
| 07_Trading Terms | Forecast Month Index Helper | Forecast Calendar | CONSOLIDATED |  |
| 07_Trading Terms | Opening AR/AP policy note | Opening Balances | MIGRATED |  |
| 08_Activities | Activity Master | Activity Master | MIGRATED |  |
| 08_Activities | Supply Pools | Supply Pool Master | MIGRATED |  |
| (spec 7.11) | Session Details | Production Session Master | NEW |  |
| 09_Sales Plan | Sales Plan | Sales Plan | MIGRATED |  |
| 10_Production Plan | Production Plan | Production Plan | MIGRATED |  |
| 11_Shift Plan | Shift Plan | Shift Plan | MIGRATED |  |
| 12_Purchase Plan | Purchase Plan | Purchase Plan | MIGRATED |  |
| (spec 8.27A) | Material disposal | Material Disposal Plan | NEW |  |
| 13_OPEX Plan | OPEX Plan | OPEX Plan | MIGRATED |  |
| 14_CAPEX Plan | CAPEX Plan | CAPEX Plan | MIGRATED |  |
| 15_Operational Keys | Operational Key Register | Operational Keys | MIGRATED |  |
| 15F_Financing Plan | Loan Terms | Loan Terms | MIGRATED |  |
| 15F_Financing Plan | Custom Loan Schedule | Loan Schedule | MIGRATED |  |
| 15F_Financing Plan | Owner Financing | Owner Financing | MIGRATED |  |
| 16_Opening Balances | Opening material inventory | Opening Inventory | MIGRATED |  |
| 16_Opening Balances | Opening Accounts | Opening Balances | MIGRATED |  |
| 17_Quantity Calc | Table A Demand Expansion | Sales Quantity Expansion | MIGRATED |  |
| 17_Quantity Calc | Table B Operational Reconciliation | Product Quantity Calc | MIGRATED |  |
| 17_Quantity Calc | Table C Demand Key Coverage and snapshot | Coverage Check | MIGRATED |  |
| 18_Revenue Calc | Revenue lines | Revenue Calc | MIGRATED |  |
| 18_Revenue Calc | Revenue Totals | Monthly COGS | MIGRATED |  |
| 19A_Material Unit Cost | Table A Price Applicability | Price Applicability Calc | MIGRATED |  |
| 19A_Material Unit Cost | Table B Material Unit Cost | Material Unit Cost | MIGRATED |  |
| 19B_Component Cost | Table A Component Lines | Recipe Line Calc | CONSOLIDATED |  |
| 19B_Component Cost | Table B Component Summary | Component Cost Calc | MIGRATED |  |
| 19_DM Calc | Table A Finished Recipe Lines | Recipe Line Calc | CONSOLIDATED |  |
| 19_DM Calc | Table B Finished Recipe Summary | Recipe Unit Cost | MIGRATED |  |
| 20_DL Calc | Table A Wage Applicability | Wage Applicability Calc | MIGRATED |  |
| 20_DL Calc | Table B Standard Labour Activity Rows | Standard Labour Calc | MIGRATED |  |
| 20_DL Calc | Table C Component Labour Summary | Component Cost Calc | CONSOLIDATED |  |
| 20_DL Calc | Table D Component Labour into Finished | Recipe Line Calc | CONSOLIDATED |  |
| 20_DL Calc | Table E Finished DL Roll-up | Recipe Unit Cost | CONSOLIDATED |  |
| 20_DL Calc | Table F Planned Payroll | Payroll Calc | MIGRATED |  |
| 20_DL Calc | Table G0 Session participation | Labour Allocation Calc | MIGRATED |  |
| 20_DL Calc | Table G Forecast DL by Operational Key | Forecast UPC | CONSOLIDATED |  |
| 20_DL Calc | Payroll totals and Selling/Admin by month | Monthly OPEX | MIGRATED |  |
| 21_OH Calc | Table A Operating Cost Rates | Operating Cost Calc | MIGRATED |  |
| 21_OH Calc | Table B Standard Pool Rates | Standard Overhead Rates | MIGRATED |  |
| 21_OH Calc | Table C Forecast OH by month x pool | Overhead Calc | MIGRATED |  |
| 21_OH Calc | Table D Operational Key OH Allocation | Forecast UPC | CONSOLIDATED |  |
| 22_UPC Calc | Table A Packaging Composition Calc | Packaging Line Calc | MIGRATED |  |
| 22_UPC Calc | Table B Standard Physical Product UPC | Standard UPC | MIGRATED |  |
| 22_UPC Calc | Table D Standard Selling SKU Cost | Standard SKU Cost | MIGRATED |  |
| 22_UPC Calc | Stage 1 Acceptance Snapshot | DEMO Regression | MOVED |  |
| 22_UPC Calc | Table E Forecast Manufacturing Cost | Forecast UPC | MIGRATED |  |
| 23_COGS Calc | Table A Sold / disposal by key | Product COGS Calc | MIGRATED |  |
| 23_COGS Calc | Tables B, B2, C COGS reconciliation | Monthly COGS | CONSOLIDATED |  |
| 23_COGS Calc | Table D Sales-Level COGS Bridge | Sales COGS Calc | MIGRATED |  |
| 23_COGS Calc | Bridge recon and April fixture check | DEMO Regression | SPLIT |  |
| 24_OPEX Calc | Table A OPEX Plan Transactions | OPEX Calc | MIGRATED |  |
| 24_OPEX Calc | Table B Monthly OPEX Summary | Monthly OPEX | MIGRATED |  |
| 25_CAPEX Calc | Asset monthly schedule | Depreciation Calc | MIGRATED |  |
| 25_CAPEX Calc | Monthly CAPEX Summary | Financial Position Calc | CONSOLIDATED |  |
| 26_Debt Calc | Loan monthly schedule | Debt Calc | MIGRATED |  |
| 26_Debt Calc | Monthly Debt Summary and Owner Financing | Financing Calc | CONSOLIDATED |  |
| 27_WC Calc | Table A Recipe Line Explosion | Material Requirements | MIGRATED |  |
| 27_WC Calc | Table B Component Material Explosion | Material Requirements | CONSOLIDATED |  |
| 27_WC Calc | Table C Packaging x Month | Packaging Requirements | MIGRATED |  |
| 27_WC Calc | Table D0 Purchase Transaction Calc | Purchase Calc | MIGRATED |  |
| 27_WC Calc | Table D Inventory x Month x Material | Inventory Calc | MIGRATED |  |
| 27_WC Calc | Table E Packaging Cost by Stage | Packaging Requirements | CONSOLIDATED |  |
| 27_WC Calc | Table F Production Pack Rate | Forecast UPC | CONSOLIDATED |  |
| 27_WC Calc | Inventory readiness totals | Monthly COGS | CONSOLIDATED |  |
| 27_WC Calc | Table F Customer AR | Revenue Calc | CONSOLIDATED |  |
| 27_WC Calc | Table G Supplier AP | Purchase Calc | CONSOLIDATED |  |
| 27_WC Calc | Table H Monthly WC Summary | Working Capital Calc | MIGRATED |  |
| 28_Tax Calc | Tax schedule | Tax Calc | MIGRATED |  |
| 29_P&L | Income statement | P&L Monthly | SPLIT |  |
| 30_Cash Flow | Cash flow statement | Cash Flow Monthly | SPLIT |  |
| 31_Balance Sheet | Balance sheet | Balance Sheet Monthly | SPLIT |  |
| 31_Balance Sheet | Opening BS Validation | Opening Balance Calc | MIGRATED |  |
| 32_Profitability | Table A Company Profitability | Company Profitability | MIGRATED |  |
| 32_Profitability | Table B Channel Profitability | Channel Profitability | MIGRATED |  |
| 32_Profitability | Table C Activity Profitability | Activity Profitability | MIGRATED |  |
| 32_Profitability | Table D SKU Profitability | SKU Profitability | MIGRATED |  |
| 33_Financial Ratios | Ratio list | Financial Ratios | MIGRATED |  |
| 34_Funding Analysis | Funding schedule | Funding Analysis | MIGRATED |  |
| 35S_Scenario Engine | Disabled simultaneous engine | - | RETIRED |  |
| 35_Scenarios | Scenario plan presence | Scenario Resolution | MIGRATED |  |
| 36_Model Checks | Stage 1-5B checks | Model Checks | MIGRATED |  |
| 36_Model Checks | Readiness Layers | Model Readiness | SPLIT |  |

## Retired V2 fields

| V2 sheet | Field | Reason |
|---|---|---|
| 01_Assumptions | Data Type | Implied by Unit and the validation rule of each assumption |
| 01_Assumptions | Scenario ID | Base values only, overrides live on Assumption Overrides, Status, Notes, ASM-001 Reporting Currency, ASM-002 Active Scenario, ASM-003 Data Classification, ASM-004 Inventory Costing Method, ASM-005 Default Employer Burden, ASM-006 Default Production Yield |
| 01_Assumptions | Calendar Driven | Structural, calendar is formula-driven |
| 01_Assumptions | CalMirror copies | Removed, sheets read Forecast Calendar directly |
| 06_Operating Costs | Data Status | A blank amount is rejected as missing; 0 is a confirmed zero |
| 06_Operating Costs | Map ID | One-to-one attribute, map IDs recorded in the ID dictionary, Physical Product ID, Cost Pool ID |
| 06_Operating Costs | Active Status | Replaced by the required Cost Pool ID on the product |
| 07_Trading Terms | Record Type | Each record type has its own sheet |
| 08_Activities | Scenario ID | Pools are shared structural periods, plans carry the scenario |
| 14_CAPEX Plan | Depreciation Method | Only straight-line monthly is supported (D-policy) |
| 15F_Financing Plan | Interest Timing | Interest accrues and is paid in the month of accrual, Financing Fees, Financing Fee Treatment, Scenario ID |
| 15F_Financing Plan | Scheduled Interest | Interest is always computed from the contractual rate, Notes |
| 16_Opening Balances | As-Of Month | Always the opening of forecast month 1 |
| 16_Opening Balances | Scenario ID | Opening actuals are shared by all scenarios, Notes |
| 16_Opening Balances | Scenario ID | Opening actuals are shared by all scenarios |
| 16_Opening Balances | Status | Every listed account is required, Notes |
| 17_Quantity Calc | Sales Active | Blank rows are inactive |
| 17_Quantity Calc | Comp Active | Only active lines receive slots, Approved Physical Qty, Requested Physical Qty, Validation |
| 17_Quantity Calc | Key Active | Blank rows are inactive |
| 17_Quantity Calc | In Register | Implicit |
| 17_Quantity Calc | Scenario In Scope | Implicit |
| 18_Revenue Calc | Active Status | Blank rows are inactive, Approved Qty |
| 18_Revenue Calc | Comparison Line Revenue | Simultaneous comparison deferred (D-109-REV) |
| 18_Revenue Calc | Comparison Validation | Simultaneous comparison deferred |
| 19A_Material Unit Cost | Active Status | Blank rows are inactive |
| 20_DL Calc | Active Status | Blank rows are inactive |
| 20_DL Calc | Shift Active | Blank rows are inactive, Employees |
| 20_DL Calc | PP Active | Blank rows are inactive |
| 21_OH Calc | Active Status | Blank rows are inactive, Standard Allocation Rate, Validation |
| 21_OH Calc | Pool Active Status | Blank rows are inactive, Std VOH Rate, Std FOH Rate, Validation |
| 21_OH Calc | Pool Active | Blank rows are inactive, VOH Rate |
| 22_UPC Calc | Active Status | Blank rows are inactive, Material Unit Cost |
| 23_COGS Calc | Comparison Status | Simultaneous comparison deferred |
| 23_COGS Calc | REGRESSION ONLY April financial present | Fixture presence is tested only by the external regression suite |
| 24_OPEX Calc | Active | Blank rows are inactive, Driver Qty, Rate Override, Fixed Amount Override |
| 25_CAPEX Calc | Active? | Blank rows are inactive |
| 25_CAPEX Calc | Opening Gross | Derived from cumulative acquisition, Acquisition, Closing Gross |
| 25_CAPEX Calc | Opening AD | Derived cumulatively |
| 27_WC Calc | Line Active | Blank rows are inactive |
| 27_WC Calc | Active Flag | Blank rows are inactive |
| 27_WC Calc | Settlement Status | Derived from Payment Index, Validation |
| 32_Profitability | Unallocated Mfg | Shown in Company Profitability |
| 33_Financial Ratios | Debt Maturity Completeness | Current portion now uses the full contractual schedule |
| 35S_Scenario Engine | Engine Status | Simultaneous comparison deferred to the web application (D-109-REV) |
| 36_Model Checks | Tolerance | Fixed 0.01 tolerance inside each reconciliation |
| 36_Model Checks | CHK-COMP-LABOUR | Fixture-specific check removed from readiness |
| 36_Model Checks | CHK-FONT-META | Verified externally on the exported file |
