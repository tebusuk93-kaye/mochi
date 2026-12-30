# V3 Worksheet and Migration Register

The DEMO workbook has 130 sheets (4 GUIDE, 46 DATA, 61 CALC, 19 OUTPUT). Production has the same sheets except DEMO Regression. No sheet is hidden.

The mapping was drafted and committed before implementation (`mapping_register_pre_implementation.csv`). The audit in `audit.py` then reviewed every RETIRED and CONSOLIDATED row, separated fields that a semicolon in a reason had merged, split grouped fields and added V2 fields that were missing. Each V2 field now has one row, and every target is checked against the built workbook. The field-level register has 1359 rows (922 MIGRATED, 184 CONSOLIDATED, 100 SPLIT, 92 REPLACED, 35 NEW, 19 RETIRED, 7 NEW (v6)) and is in `v3-migration-register.csv`.

## Restored and added functionality

| Area | What V3 now supports | Basis | Test |
|---|---|---|---|
| Operational keys | Keys are derived from the union of in-scope production and sales demand, after scenario inheritance. Demand without supply gets a key. | Layout v2 ID dictionary rule 3; S2-D | N36, N37 |
| Overflow | Entries on any row below a DATA table, down to row 1,048,576, are detected. | Spec 2.7 | N09 |
| Daily dates | Prices, wages, recipe versions and tax changes apply by day. Sales, production, shifts, purchases, OPEX and CAPEX accept a date. | V2 19A and 20 compared dates; spec 3 | N38, N45 |
| Settlement in days | Payment terms can settle a number of days after the transaction date. | D-119; spec 07 | N38, N45 |
| Payroll and expenses | Payroll lag with a per-shift override, expense payment terms, prepayments, and accrued payroll and expenses. | Spec 06 and 27E | N39 |
| Deposits | Customer deposits are held as deferred revenue. | Spec 07 and 27E | N39 |
| Opening invoices and write-offs | Invoice-level opening receivables and payables; receivable write-offs. | Spec 16 and 27B-D | N45 |
| Tax | Tax on OPEX, overhead and CAPEX; dated rate changes; registration status; fiscal-year income tax with adjustments, loss carryforward and a usage limit. The V2 monthly basis remains available. | Spec 06, 07, 14, 28; V2 28 | N38-N41 |
| Financing | Interest timing, scheduled interest, opening accrued interest, payment intervals, and both fee treatments. | Spec 15, 16, 26; D-112; V2 15F fields | N34, N42, N45 |
| Investment analysis | Payback, NPV and IRR on entered incremental cash flows. | Spec 34 | N44 |
| Standard overhead | Session and hour-based variable overhead at normal drivers, and manufacturing depreciation. | D-117 | N43 |
| Per-version labour | Standard labour can be mapped to one recipe version. | V2 keyed labour to each recipe header | N43 |
| Scenario overrides | One operating cost, including overhead, can replace one Base cost. Opening inventory and opening balances vary by scenario. Supply pools accept a scenario. | D-109; V2 08 and 16 | N36, N43 |
| Processing fees | Fee base gross or net of tax; fees paid in the month or deducted at settlement. | Spec 27C | N39 |
| Shared costs | Shared fixed costs can be allocated by revenue or left unallocated, shown explicitly. | Spec 32 | N44 |
| Readiness | Each month is gated on its own failures. Overall readiness fails on any critical failure. | V2 36 Monthly FS Readiness | N36 |
| Restored fields | Data Type, Data Status on prices, recipes and costs, Depreciation Method, opening As-Of Month and Status, Opening Gross and Opening Accumulated Depreciation, Interest Paid, Settlement Status, Receipt Unit Cost, Replaced Recurring OPEX, Bridge Sale Packaging, FOH in sold cost, reference channel price, company profitability columns, ratio numerators and denominators, Debt Maturity Completeness, Maturity Exposure, monthly sell-through, check Tolerance, direct-cost reconciliation. | V2 fields | N01, N42, N44, N45 |

## Corrections required for V3

| Item | Implementation |
|---|---|
| (a) Dropdowns | Every ID dropdown is a defined name bound to a table column, for example `Rng_mat = tblIngredientsMaster[Material ID]`. The full column is offered, so IDs after blank rows remain available. Masters hold no compacted lists. Category dropdowns select one contiguous block of Category Master. |
| (b) Historical references | Materials, recipes, labour roles, products and SKUs carry Status, Inactive From and a calculated Available for New Selection. Use before Inactive From is valid and labelled HISTORICAL. Use on or after it is rejected. An Inactive record with no date stays valid for existing references. |
| (c) Coverage | Coverage Check compares each in-scope record with its calculation row on ID, scenario, month, supply pool and entity. Every sales and production row must reach a derived operational key with the same month, pool and product. |
| (d) Failure propagation | Every critical DATA and CALC failure feeds Model Checks and the readiness gates. A failure in one month blocks that month and any annual total containing it. Failures with no month in the horizon, and global failures, block every month. Any critical failure makes overall readiness NOT READY. Fixture assertions sit on the DEMO-only DEMO Regression sheet. Months without sales are valid. |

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

- Effective dates for prices, wages, recipe versions and tax changes apply by day, inclusive. A transaction uses its own date, else the date of a daily supply pool, else the first of the month. Overlaps for the same item and scenario are rejected.
- Selection Code is the row number for a Base record and 1,000 times the row number for a scenario override, so one SUMIFS finds the applicable record and gives the override priority.
- For each plan family, active rows of the selected scenario replace the whole Base plan. An operating cost tagged with a non-Base scenario is added to the Base costs, or replaces the Base cost named in Replaces Cost ID during its window.
- Packaging stage is derived from the consumption driver. This keeps PK-004 (a cup consumed per physical unit sold).
- Each product belongs to one cost pool, held on the product.
- Payment Terms Master replaces separate lag overrides. Global sales and purchase tax rates moved to Tax Treatment Master.
- Recurring costs have explicit start and end months. The fixture costs run January to March.
- V2 loan LN-001 (12 months, interest only then principal) is expressed as a 13-month term with one grace month, which repays 10 per month from March.
- Fixed overhead rate is cost divided by the greater of normal capacity and actual driver. Shared payroll is allocated by gross output.
- On the fiscal-year basis, income tax accrues on year-to-date taxable income after losses, and reverses within the year when later losses arise. DEMO uses this basis at a 0% rate.
- Columns headed "(retrieved)" bring a value from another sheet so that the calculation to their right is local. Analysis Base Calc holds the composite amounts shown on the output sheets.
- INDEX/MATCH replaces XLOOKUP because the test engine does not support XLOOKUP.

## Worksheet register

| # | Worksheet | Class | Purpose | Granularity | Key | Rows | Upstream | Downstream |
|---|---|---|---|---|---|---|---|---|
| 1 | Start Here | GUIDE | The order in which to fill in and review the model. | One step | Step | 32 | - | - |
| 2 | User Guide | GUIDE | How the model works. | One topic | Topic | 24 | - | - |
| 3 | Navigation | GUIDE | Index of every worksheet. | One worksheet | Worksheet | 130 | - | - |
| 4 | ID Dictionary | GUIDE | Identifier families. IDs are unique within a family and never change. | One entity | Entity | 42 | - | - |
| 5 | Assumptions | DATA | Global assumptions and scenario selection. Blank means missing; 0 means confirmed zero. | One assumption | Assumption ID | 25 | - | Assumption Overrides, Resolved Assumptions, Model Checks |
| 6 | Assumption Overrides | DATA | Scenario-specific replacements for overridable global assumptions. | One assumption x scenario | Assumption ID + Scenario ID | 30 | Assumptions, Category Master | Resolved Assumptions, Model Checks |
| 7 | Category Master | DATA | Owner-editable lists. Keep each category in one contiguous block. | One allowed value | Category + Allowed Value | 80 | - | Assumption Overrides, Resolved Assumptions, Supply Pool Master, Opening Inventory, Opening Balance Overrides, Model Checks |
| 8 | Unit Conversion Master | DATA | Units and their conversion to a base unit. Units convert only within the same base unit. | One unit | Unit | 30 | - | Material Unit Cost, Recipe Line Calc, Model Checks |
| 9 | Resolved Assumptions | CALC | Effective value of every assumption for the selected scenario, with completeness checks. | One assumption or derived control | Assumption ID | 32 | Assumptions, Assumption Overrides, Category Master, Opening Inventory | Forecast Calendar, Scenario Resolution, Tax Rate Change Calc, Price Applicability Calc, Material Unit Cost, Wage Applicability Calc, Standard Labour Calc, Recipe Version Calc, Recipe Line Calc, Operating Cost Calc, Standard UPC, Standard SKU Cost, Channel Price Calc, Revenue Calc, Production Calc, Product Quantity Calc, Purchase Calc, Material Disposal Calc, Opening Inventory Calc, Payroll Calc, Asset Calc, Session Calc, Recurring Cost Calc, OPEX Calc, Write-off Calc, Loan Calc, Loan Schedule Calc, Owner Financing Calc, Opening Invoice Calc, Opening Balance Calc, Tax Adjustment Calc, Investment Cash Flow Calc, Tax Calc, Coverage Check, Monthly Readiness, Model Checks, P&L Annual, Cash Flow Annual, Balance Sheet Annual, Company Profitability, SKU Profitability, Channel Profitability, Activity Profitability, Product Profitability, Funding Analysis, Investment Analysis, Scenario Summary, Model Readiness |
| 10 | Forecast Calendar | CALC | Forecast months derived from the start month, horizon and fiscal year end. | One forecast month | Month Index | 36 | Resolved Assumptions | Recurring Cost Calc, Monthly COGS, Monthly OPEX, Financing Calc, Working Capital Calc, Pre-Tax Profit Calc, Tax Calc, Financial Position Calc, Analysis Base Calc, Monthly Readiness, P&L Monthly, P&L Annual, Cash Flow Monthly, Cash Flow Annual, Balance Sheet Monthly, Balance Sheet Annual, Company Profitability, Funding Analysis, Investment Analysis, Financial Ratios, Ratio Components |
| 11 | Scenario Resolution | CALC | For each plan, the selected scenario's own rows replace Base when it has any active rows. | One plan family | Plan Family | 13 | Resolved Assumptions, Sales Plan, Production Plan, Shift Plan, Purchase Plan, Material Disposal Plan, OPEX Plan, CAPEX Plan, Loan Terms, Owner Financing, Income Tax Adjustments, Investment Cash Flows, Opening Invoices, Receivable Write-offs | Revenue Calc, Production Calc, Purchase Calc, Material Disposal Calc, Payroll Calc, Asset Calc, OPEX Calc, Write-off Calc, Loan Calc, Owner Financing Calc, Opening Invoice Calc, Tax Adjustment Calc, Investment Cash Flow Calc, Coverage Check |
| 12 | Payment Terms Master | DATA | Settlement timing and processing fees for customers, processors and suppliers. | One payment term | Payment Terms ID | 20 | - | Supplier Master, Sales Channel Master, Customer Master, Operating Cost Master, Sales Plan, Purchase Plan, OPEX Plan, CAPEX Plan, Operating Cost Calc, Revenue Calc, Purchase Calc, Asset Calc, OPEX Calc, Model Checks |
| 13 | Tax Treatment Master | DATA | Sales and purchase tax rates. Enter 0 for an exempt treatment. | One tax treatment | Tax Treatment ID | 10 | - | Tax Rate Changes, Ingredients Master, Operating Cost Master, Selling SKU Master, Channel Price Master, Sales Plan, Purchase Plan, OPEX Plan, CAPEX Plan, Operating Cost Calc, Channel Price Calc, Revenue Calc, Purchase Calc, Asset Calc, OPEX Calc, Model Checks |
| 14 | Tax Rate Changes | DATA | Effective-dated replacement rates. Enter INCOME as the target to change the income tax rate. | One dated rate change | Rate Change ID | 30 | Tax Treatment Master | Tax Rate Change Calc, Coverage Check, Model Checks |
| 15 | Supplier Master | DATA | Suppliers and their default payment terms. | One supplier | Supplier ID | 20 | Payment Terms Master | Ingredients Master, Supplier Price Master, Purchase Plan, Purchase Calc, Model Checks |
| 16 | Sales Channel Master | DATA | Sales channels and their default settlement terms. | One channel | Channel ID | 10 | Payment Terms Master | Customer Master, Channel Price Master, Sales Plan, OPEX Plan, Revenue Calc, Model Checks, P&L Monthly, Channel Profitability |
| 17 | Customer Master | DATA | Customers. Customer terms, when given, replace the channel terms. | One customer | Customer ID | 30 | Payment Terms Master, Sales Channel Master | Sales Plan, Revenue Calc, Model Checks |
| 18 | Ingredients Master | DATA | Ingredients, packaging and consumables. | One material | Material ID | 40 | Tax Treatment Master, Supplier Master | Supplier Price Master, Recipe Composition, Packaging Composition, Purchase Plan, Material Disposal Plan, Opening Inventory, Price Applicability Calc, Material Unit Cost, Purchase Calc, Coverage Check, Model Checks |
| 19 | Supplier Price Master | DATA | Effective-dated supplier prices. Blank price is missing; 0 is a confirmed zero price. | One price record | Price Record ID | 80 | Supplier Master, Ingredients Master | Price Applicability Calc, Coverage Check, Model Checks |
| 20 | Recipe Master | DATA | Stable identity of each component or finished recipe. | One recipe | Recipe ID | 30 | - | Recipe Version Register, Recipe Composition, Recipe Labour Mapping, Physical Product Master, Recipe Version Calc, Recipe Line Calc, Component Cost Calc, Model Checks |
| 21 | Recipe Version Register | DATA | Effective-dated versions of each recipe. | One recipe version | Recipe Version ID | 40 | Recipe Master | Recipe Composition, Recipe Labour Mapping, Standard Labour Calc, Recipe Version Calc, Recipe Line Calc, Coverage Check, Model Checks |
| 22 | Recipe Composition | DATA | Inputs consumed by one batch of a recipe version. | One recipe line | Recipe Line ID | 100 | Ingredients Master, Recipe Master, Recipe Version Register | Recipe Line Calc, Material Requirements, Coverage Check, Model Checks |
| 23 | Labour Master | DATA | Stable identity of each labour role. | One labour role | Labour Role ID | 20 | - | Wage History, Standard Labour Activities, Shift Plan, Payroll Calc, Model Checks |
| 24 | Wage History | DATA | Effective-dated hourly wages. | One wage record | Wage Record ID | 30 | Labour Master | Wage Applicability Calc, Coverage Check, Model Checks |
| 25 | Standard Labour Activities | DATA | Standard tasks used for standard costing only. | One standard task | Standard Activity ID | 30 | Labour Master | Recipe Labour Mapping, Standard Labour Calc, Model Checks |
| 26 | Recipe Labour Mapping | DATA | Standard tasks for one batch. Rows with a Recipe Version ID replace the recipe-wide rows for that version. | One recipe or version x task | Map ID | 40 | Recipe Master, Recipe Version Register, Standard Labour Activities | Standard Labour Calc, Coverage Check, Model Checks |
| 27 | Cost Pool Master | DATA | Manufacturing overhead pools and their normal monthly capacity. | One cost pool | Cost Pool ID | 12 | - | Operating Cost Master, Physical Product Master, Production Session Master, CAPEX Plan, Operating Cost Calc, Standard Overhead Rates, Coverage Check, Model Checks |
| 28 | Operating Cost Master | DATA | Overhead and operating expenses. Recurring costs apply between the effective dates. | One operating cost | Operating Cost ID | 30 | Payment Terms Master, Tax Treatment Master, Cost Pool Master | OPEX Plan, Operating Cost Calc, Coverage Check, Model Checks |
| 29 | Physical Product Master | DATA | Items produced or prepared. | One physical product | Physical Product ID | 30 | Recipe Master, Cost Pool Master | SKU Composition, Packaging Composition, Production Plan, Shift Plan, Standard UPC, Production Calc, Coverage Check, Model Checks, Product Profitability |
| 30 | Selling SKU Master | DATA | What the customer buys. | One selling SKU | Selling SKU ID | 30 | Tax Treatment Master | SKU Composition, Channel Price Master, Packaging Composition, Sales Plan, Standard SKU Cost, Channel Price Calc, Revenue Calc, Coverage Check, Model Checks, SKU Profitability |
| 31 | SKU Composition | DATA | Physical products inside each selling SKU (up to 4 lines per SKU). | One SKU contents line | Composition ID | 60 | Physical Product Master, Selling SKU Master | SKU Composition Calc, Coverage Check, Model Checks |
| 32 | Channel Price Master | DATA | Effective-dated selling prices by SKU and channel. | One channel price record | Channel Price ID | 60 | Tax Treatment Master, Sales Channel Master, Selling SKU Master | Channel Price Calc, Coverage Check, Model Checks |
| 33 | Packaging Composition | DATA | Packaging consumed in production or at sale. The stage follows from the driver. | One packaging line | Packaging Composition ID | 50 | Ingredients Master, Physical Product Master, Selling SKU Master | Packaging Line Calc, Packaging Requirements, Coverage Check, Model Checks |
| 34 | Activity Master | DATA | Events and ongoing activities. | One activity | Activity ID | 40 | - | Supply Pool Master, Sales Plan, Production Plan, Shift Plan, OPEX Plan, Revenue Calc, Model Checks, Activity Profitability |
| 35 | Supply Pool Master | DATA | Supply pools: one selling day, or a labelled monthly approximation. | One supply pool | Supply Pool ID | 36 | Category Master, Activity Master | Sales Plan, Production Plan, Shift Plan, Revenue Calc, Production Calc, Payroll Calc, Model Checks |
| 36 | Production Session Master | DATA | Production sessions. Session counts and kitchen hours drive session-based overhead. | One production session | Production Session ID | 400 | Cost Pool Master | Production Plan, Shift Plan, Production Calc, Session Calc, Coverage Check, Model Checks |
| 37 | Sales Plan | DATA | Requested and approved sales. | One sales line | Sales Plan ID | 800 | Payment Terms Master, Tax Treatment Master, Sales Channel Master, Customer Master, Selling SKU Master, Activity Master, Supply Pool Master | Scenario Resolution, Revenue Calc, Coverage Check, Model Checks |
| 38 | Production Plan | DATA | Gross production by supply pool and session. Leave gross blank for made-to-order products. | One production line | Production Plan ID | 400 | Physical Product Master, Activity Master, Supply Pool Master, Production Session Master | Scenario Resolution, Production Calc, Coverage Check, Model Checks |
| 39 | Shift Plan | DATA | Paid shifts. A shift with a session and no product is shared by all products of that session. | One shift | Shift Plan ID | 400 | Labour Master, Physical Product Master, Activity Master, Supply Pool Master, Production Session Master | Scenario Resolution, Payroll Calc, Coverage Check, Model Checks |
| 40 | Purchase Plan | DATA | Planned material purchases in purchase units. | One purchase | Purchase Plan ID | 400 | Payment Terms Master, Tax Treatment Master, Supplier Master, Ingredients Master | Scenario Resolution, Purchase Calc, Coverage Check, Model Checks |
| 41 | Material Disposal Plan | DATA | Expired or discarded raw materials and packaging. | One disposal | Disposal ID | 50 | Ingredients Master | Scenario Resolution, Material Disposal Calc, Coverage Check, Model Checks |
| 42 | OPEX Plan | DATA | Month-specific expenses and replacements of recurring expenses. | One expense plan line | OPEX Plan ID | 200 | Payment Terms Master, Tax Treatment Master, Sales Channel Master, Operating Cost Master, Activity Master | Scenario Resolution, OPEX Calc, Coverage Check, Model Checks |
| 43 | CAPEX Plan | DATA | New and existing fixed assets. | One asset | Asset ID | 24 | Payment Terms Master, Tax Treatment Master, Cost Pool Master | Scenario Resolution, Asset Calc, Coverage Check, Model Checks |
| 44 | Loan Terms | DATA | New and existing loans. | One loan | Loan ID | 20 | - | Scenario Resolution, Loan Schedule, Loan Calc, Coverage Check, Model Checks |
| 45 | Loan Schedule | DATA | Contractual principal repayments for loans using the Custom method. | One scheduled repayment | Schedule ID | 240 | Loan Terms | Loan Schedule Calc, Model Checks |
| 46 | Owner Financing | DATA | Owner contributions and distributions. | One owner transaction | Owner Financing ID | 40 | - | Scenario Resolution, Owner Financing Calc, Coverage Check, Model Checks |
| 47 | Income Tax Adjustments | DATA | Additions to (positive) or deductions from (negative) pre-tax profit to reach taxable income. | One tax adjustment | Tax Adjustment ID | 60 | - | Scenario Resolution, Tax Adjustment Calc, Coverage Check, Model Checks |
| 48 | Investment Cash Flows | DATA | Optional. Incremental cash flows of one investment case; outflows are negative. Does not affect the statements. | One incremental cash flow | Cash Flow ID | 40 | - | Scenario Resolution, Investment Cash Flow Calc, Coverage Check, Model Checks |
| 49 | Opening Invoices | DATA | Optional invoice detail for opening receivables and payables. When used, the matching Opening Balances amount must be 0. | One opening invoice | Opening Invoice ID | 60 | - | Scenario Resolution, Opening Invoice Calc, Coverage Check, Model Checks |
| 50 | Receivable Write-offs | DATA | Customer receivables expected to be written off. The write-off is an operating expense and cancels the collection planned for Original Collection Month. | One write-off | Write-off ID | 40 | - | Scenario Resolution, Write-off Calc, Coverage Check, Model Checks |
| 51 | Opening Inventory | DATA | Material stock on hand at the start of the forecast. A scenario's own rows replace all Base rows. | One material x scenario | Material ID + Scenario ID | 50 | Category Master, Ingredients Master | Resolved Assumptions, Opening Inventory Calc, Coverage Check, Model Checks |
| 52 | Opening Balances | DATA | Opening balances. Enter 0 where there is none. Accounts with detail are derived from that detail. | One opening account | Account ID | 17 | - | Opening Balance Overrides, Opening Balance Calc |
| 53 | Opening Balance Overrides | DATA | Scenario-specific replacements for opening balances entered on Opening Balances. | One opening account x scenario | Override ID | 30 | Category Master, Opening Balances | Opening Balance Calc, Model Checks |
| 54 | Tax Rate Change Calc | CALC | Effective windows of dated tax rate changes. | One dated rate change | Rate Change ID | 30 | Resolved Assumptions, Tax Rate Changes | Operating Cost Calc, Channel Price Calc, Revenue Calc, Purchase Calc, Asset Calc, Recurring Cost Calc, OPEX Calc, Tax Calc, Coverage Check, Model Checks |
| 55 | Price Applicability Calc | CALC | Price records eligible for the selected scenario, with their effective window. | One price record | Price Record ID | 80 | Resolved Assumptions, Ingredients Master, Supplier Price Master, Material Unit Cost | Material Unit Cost, Purchase Calc, Coverage Check, Model Checks |
| 56 | Material Unit Cost | CALC | Standard cost per usable unit of each material at the as-of date. | One material | Material ID | 40 | Unit Conversion Master, Resolved Assumptions, Ingredients Master, Price Applicability Calc | Price Applicability Calc, Recipe Line Calc, Packaging Line Calc, Purchase Calc, Material Disposal Calc, Material Requirements, Inventory Calc, Coverage Check, Model Checks |
| 57 | Wage Applicability Calc | CALC | Wage records eligible for the selected scenario. | One wage record | Wage Record ID | 30 | Resolved Assumptions, Wage History | Standard Labour Calc, Payroll Calc, Coverage Check, Model Checks |
| 58 | Standard Labour Calc | CALC | Standard labour cost of each task mapped to a recipe. | One recipe or version x task | Map ID | 40 | Resolved Assumptions, Recipe Version Register, Standard Labour Activities, Recipe Labour Mapping, Wage Applicability Calc | Recipe Version Calc, Component Cost Calc, Recipe Unit Cost, Coverage Check, Model Checks |
| 59 | Recipe Version Calc | CALC | Recipe versions eligible for the selected scenario. | One recipe version | Recipe Version ID | 40 | Resolved Assumptions, Recipe Master, Recipe Version Register, Standard Labour Calc | Recipe Line Calc, Component Cost Calc, Recipe Unit Cost, Standard UPC, Production Calc, Recipe Demand Calc, Material Requirements, Forecast UPC, Coverage Check, Model Checks |
| 60 | Recipe Line Calc | CALC | Normalizes each recipe line to base units and costs it at standard rates. | One recipe line | Recipe Line ID | 100 | Unit Conversion Master, Resolved Assumptions, Recipe Master, Recipe Version Register, Recipe Composition, Material Unit Cost, Recipe Version Calc, Component Cost Calc | Component Cost Calc, Recipe Unit Cost, Recipe Demand Calc, Material Requirements, Coverage Check |
| 61 | Component Cost Calc | CALC | Standard batch and unit cost of each component recipe version. | One recipe version | Recipe Version ID | 40 | Recipe Master, Standard Labour Calc, Recipe Version Calc, Recipe Line Calc | Recipe Line Calc, Model Checks, DEMO Regression |
| 62 | Recipe Unit Cost | CALC | Standard material and labour cost of each finished recipe version. | One recipe version | Recipe Version ID | 40 | Standard Labour Calc, Recipe Version Calc, Recipe Line Calc | Standard UPC, Production Calc, Model Checks, DEMO Regression |
| 63 | Operating Cost Calc | CALC | Operating costs in scope, with effective windows and standard rates. | One operating cost | Operating Cost ID | 30 | Resolved Assumptions, Payment Terms Master, Tax Treatment Master, Cost Pool Master, Operating Cost Master, Tax Rate Change Calc | Standard Overhead Rates, Recurring Cost Calc, OPEX Calc, Coverage Check, Model Checks |
| 64 | Standard Overhead Rates | CALC | Standard overhead per driver unit for each cost pool. | One cost pool | Cost Pool ID | 12 | Cost Pool Master, Operating Cost Calc, Asset Calc | Standard UPC, Overhead Calc, Coverage Check, Model Checks |
| 65 | Packaging Line Calc | CALC | Stage and standard cost of each packaging line. | One packaging line | Packaging Composition ID | 50 | Packaging Composition, Material Unit Cost | Standard UPC, Standard SKU Cost, Revenue Calc, Packaging Requirements, Coverage Check, Model Checks |
| 66 | Standard UPC | CALC | Standard unit production cost of each physical product at normal capacity. | One physical product | Physical Product ID | 30 | Resolved Assumptions, Physical Product Master, Recipe Version Calc, Recipe Unit Cost, Standard Overhead Rates, Packaging Line Calc | SKU Composition Calc, Production Calc, Product Quantity Calc, Forecast UPC, Coverage Check, Model Checks, Product Profitability |
| 67 | SKU Composition Calc | CALC | Assigns each active composition line a slot and costs it at standard rates. | One SKU contents line | Composition ID | 60 | SKU Composition, Standard UPC | Standard SKU Cost, Sales Quantity Expansion, Coverage Check |
| 68 | Standard SKU Cost | CALC | Standard cost of each selling SKU. The reference price is the first channel price in force at the as-of date, net of tax. | One selling SKU | Selling SKU ID | 30 | Resolved Assumptions, Selling SKU Master, Packaging Line Calc, SKU Composition Calc, Channel Price Calc | Revenue Calc, Coverage Check, Model Checks, SKU Profitability |
| 69 | Channel Price Calc | CALC | Channel prices eligible for the selected scenario. | One channel price record | Channel Price ID | 60 | Resolved Assumptions, Tax Treatment Master, Selling SKU Master, Channel Price Master, Tax Rate Change Calc | Standard SKU Cost, Revenue Calc, Coverage Check, Model Checks |
| 70 | Revenue Calc | CALC | Prices each sales line and derives revenue, tax, fees and collection timing. | One sales line | Sales Plan ID | 800 | Resolved Assumptions, Scenario Resolution, Payment Terms Master, Tax Treatment Master, Sales Channel Master, Customer Master, Selling SKU Master, Activity Master, Supply Pool Master, Sales Plan, Tax Rate Change Calc, Packaging Line Calc, Standard SKU Cost, Channel Price Calc | Sales Quantity Expansion, Packaging Requirements, Sales Margin Calc, Monthly COGS, Monthly OPEX, Working Capital Calc, Tax Calc, Financial Position Calc, Coverage Check, Monthly Readiness, Model Checks, P&L Monthly |
| 71 | Sales Quantity Expansion | CALC | Converts each sales line into the physical products it consumes. | One sales line x composition slot | Sales Plan ID + Slot | 3200 | SKU Composition Calc, Revenue Calc, Production Calc, Product Quantity Calc | Production Calc, Product Quantity Calc, Sales COGS Calc, Coverage Check, Monthly Readiness, Model Checks |
| 72 | Production Calc | CALC | Resolves yield, recipe version and output of each production line. | One production line | Production Plan ID | 400 | Resolved Assumptions, Scenario Resolution, Physical Product Master, Supply Pool Master, Production Session Master, Production Plan, Recipe Version Calc, Recipe Unit Cost, Standard UPC, Sales Quantity Expansion, Product Quantity Calc | Sales Quantity Expansion, Product Quantity Calc, Recipe Demand Calc, Payroll Calc, Labour Allocation Calc, Session Calc, Overhead Calc, Coverage Check, Monthly Readiness, Model Checks |
| 73 | Product Quantity Calc | CALC | Derives one operational key for each month, supply pool and product with production or sales, and reconciles supply and demand. | One month x pool x product | Operational Key ID | 800 | Resolved Assumptions, Standard UPC, Sales Quantity Expansion, Production Calc | Sales Quantity Expansion, Production Calc, Packaging Requirements, Forecast UPC, Product COGS Calc, Coverage Check, Monthly Readiness, Model Checks, Product Profitability, Funding Analysis |
| 74 | Purchase Calc | CALC | Values each purchase and derives tax and payment timing. | One purchase | Purchase Plan ID | 400 | Resolved Assumptions, Scenario Resolution, Payment Terms Master, Tax Treatment Master, Supplier Master, Ingredients Master, Purchase Plan, Tax Rate Change Calc, Price Applicability Calc, Material Unit Cost | Inventory Calc, Working Capital Calc, Tax Calc, Coverage Check, Monthly Readiness, Model Checks |
| 75 | Material Disposal Calc | CALC | Material disposals in scope. | One disposal | Disposal ID | 50 | Resolved Assumptions, Scenario Resolution, Material Disposal Plan, Material Unit Cost | Inventory Calc, Coverage Check, Monthly Readiness, Model Checks |
| 76 | Recipe Demand Calc | CALC | Monthly output required from each recipe version and its forecast material cost. | One recipe version x month | Recipe Version ID + Month Index | 1440 | Recipe Version Calc, Recipe Line Calc, Production Calc, Material Requirements | Material Requirements, Forecast UPC, Monthly Readiness, Model Checks |
| 77 | Material Requirements | CALC | Monthly material consumption of each recipe line, valued at the inventory issue rate. | One recipe line x month | Recipe Line ID + Month Index | 3600 | Recipe Composition, Material Unit Cost, Recipe Version Calc, Recipe Line Calc, Recipe Demand Calc, Inventory Calc | Recipe Demand Calc, Inventory Calc, Monthly COGS, Monthly Readiness, Model Checks |
| 78 | Packaging Requirements | CALC | Monthly packaging consumption of each packaging line, valued at the inventory issue rate. | One packaging line x month | Packaging Composition ID + Month Index | 1800 | Packaging Composition, Packaging Line Calc, Revenue Calc, Product Quantity Calc, Inventory Calc | Inventory Calc, Forecast UPC, Sales COGS Calc, Sales Margin Calc, Monthly COGS, Monthly Readiness, Model Checks |
| 79 | Opening Inventory Calc | CALC | Opening stock in scope for the selected scenario. | One material x scenario | Material ID + Scenario ID | 50 | Resolved Assumptions, Opening Inventory | Inventory Calc, Opening Balance Calc, Coverage Check, Model Checks |
| 80 | Inventory Calc | CALC | Monthly weighted-average roll-forward of each material in usable base units. | One material x month | Material ID + Month Index | 1440 | Material Unit Cost, Purchase Calc, Material Disposal Calc, Material Requirements, Packaging Requirements, Opening Inventory Calc | Material Requirements, Packaging Requirements, Monthly COGS, Working Capital Calc, Monthly Readiness, Model Checks |
| 81 | Payroll Calc | CALC | Cost of each paid shift, counted once. | One shift | Shift Plan ID | 400 | Resolved Assumptions, Scenario Resolution, Labour Master, Supply Pool Master, Shift Plan, Wage Applicability Calc, Production Calc | Labour Allocation Calc, Monthly COGS, Monthly OPEX, Working Capital Calc, Coverage Check, Monthly Readiness, Model Checks |
| 82 | Labour Allocation Calc | CALC | Share of session and product payroll carried by each production line. | One production line | Production Plan ID | 400 | Production Calc, Payroll Calc | Forecast UPC |
| 83 | Asset Calc | CALC | Depreciation parameters of each asset. | One asset | Asset ID | 24 | Resolved Assumptions, Scenario Resolution, Payment Terms Master, Tax Treatment Master, CAPEX Plan, Tax Rate Change Calc | Standard Overhead Rates, Depreciation Calc, Opening Balance Calc, Working Capital Calc, Tax Calc, Coverage Check, Model Checks |
| 84 | Depreciation Calc | CALC | Monthly straight-line depreciation and asset balances. Existing assets depreciate over the remaining life entered. | One asset x month | Asset ID + Month Index | 864 | Asset Calc | Overhead Calc, Monthly COGS, Monthly OPEX, Pre-Tax Profit Calc, Financial Position Calc |
| 85 | Session Calc | CALC | Sessions and kitchen hours by cost pool. | One production session | Production Session ID | 400 | Resolved Assumptions, Production Session Master, Production Calc | Overhead Calc, Coverage Check |
| 86 | Overhead Calc | CALC | Variable and fixed overhead by cost pool and month, absorbed at normal capacity. | One cost pool x month | Cost Pool ID + Month Index | 432 | Standard Overhead Rates, Production Calc, Depreciation Calc, Session Calc, Recurring Cost Calc | Recurring Cost Calc, Forecast UPC, Monthly COGS, Monthly Readiness, Model Checks |
| 87 | Recurring Cost Calc | CALC | Each recurring overhead and operating cost by month, with tax and payment timing. | One operating cost x month | Operating Cost ID + Month Index | 1080 | Resolved Assumptions, Forecast Calendar, Tax Rate Change Calc, Operating Cost Calc, Overhead Calc, OPEX Calc | Overhead Calc, Monthly OPEX, Working Capital Calc, Tax Calc, Monthly Readiness, Model Checks |
| 88 | Forecast UPC | CALC | Forecast manufacturing cost of each operational key. | One month x pool x product | Operational Key ID | 800 | Recipe Version Calc, Standard UPC, Product Quantity Calc, Recipe Demand Calc, Packaging Requirements, Labour Allocation Calc, Overhead Calc | Product COGS Calc, Sales COGS Calc, Monthly COGS, Coverage Check, Product Profitability, DEMO Regression |
| 89 | Product COGS Calc | CALC | Splits forecast manufacturing cost between units sold and units disposed. | One month x pool x product | Operational Key ID | 800 | Product Quantity Calc, Forecast UPC | Monthly COGS, Coverage Check, Product Profitability |
| 90 | Sales COGS Calc | CALC | Forecast cost of the products consumed by each sales line. | One sales line x composition slot | Sales Plan ID + Slot | 3200 | Sales Quantity Expansion, Packaging Requirements, Forecast UPC | Sales Margin Calc |
| 91 | Sales Margin Calc | CALC | Revenue, cost and margin of each sales line. | One sales line | Sales Plan ID | 800 | Revenue Calc, Packaging Requirements, Sales COGS Calc | Monthly COGS, Analysis Base Calc, Coverage Check, Model Checks, SKU Profitability, Channel Profitability, Activity Profitability |
| 92 | Monthly COGS | CALC | Monthly manufacturing cost reconciliation and cost of goods sold. | One forecast month | Month Index | 36 | Forecast Calendar, Revenue Calc, Material Requirements, Packaging Requirements, Inventory Calc, Payroll Calc, Depreciation Calc, Overhead Calc, Forecast UPC, Product COGS Calc, Sales Margin Calc, Opening Balance Calc, Monthly Readiness | Pre-Tax Profit Calc, Analysis Base Calc, Monthly Readiness, Model Checks, P&L Monthly, Company Profitability, DEMO Regression |
| 93 | OPEX Calc | CALC | Resolves each planned expense. | One expense plan line | OPEX Plan ID | 200 | Resolved Assumptions, Scenario Resolution, Payment Terms Master, Tax Treatment Master, OPEX Plan, Tax Rate Change Calc, Operating Cost Calc | Recurring Cost Calc, Monthly OPEX, Working Capital Calc, Tax Calc, Analysis Base Calc, Coverage Check, Monthly Readiness, Model Checks, Channel Profitability, Activity Profitability |
| 94 | Write-off Calc | CALC | Receivable write-offs in scope. | One write-off | Write-off ID | 40 | Resolved Assumptions, Scenario Resolution, Receivable Write-offs | Monthly OPEX, Working Capital Calc, Coverage Check, Monthly Readiness, Model Checks |
| 95 | Monthly OPEX | CALC | Monthly operating expenses. | One forecast month | Month Index | 36 | Forecast Calendar, Revenue Calc, Payroll Calc, Depreciation Calc, Recurring Cost Calc, OPEX Calc, Write-off Calc, Opening Balance Calc | Working Capital Calc, Pre-Tax Profit Calc, Analysis Base Calc, P&L Monthly, Company Profitability |
| 96 | Loan Calc | CALC | Repayment parameters of each loan. | One loan | Loan ID | 20 | Resolved Assumptions, Scenario Resolution, Loan Terms, Loan Schedule Calc | Loan Schedule Calc, Debt Calc, Opening Balance Calc, Coverage Check, Model Checks |
| 97 | Loan Schedule Calc | CALC | Scheduled custom repayments for loans in scope. | One scheduled repayment | Schedule ID | 240 | Resolved Assumptions, Loan Schedule, Loan Calc | Loan Calc, Debt Calc, Monthly Readiness, Model Checks |
| 98 | Debt Calc | CALC | Monthly principal, interest and fees for each loan. | One loan x month | Loan ID + Month Index | 720 | Loan Calc, Loan Schedule Calc | Financing Calc, Monthly Readiness, Model Checks |
| 99 | Owner Financing Calc | CALC | Owner transactions in scope. | One owner transaction | Owner Financing ID | 40 | Resolved Assumptions, Scenario Resolution, Owner Financing | Financing Calc, Coverage Check, Monthly Readiness, Model Checks |
| 100 | Financing Calc | CALC | Monthly debt and owner financing totals. | One forecast month | Month Index | 36 | Forecast Calendar, Debt Calc, Owner Financing Calc | Pre-Tax Profit Calc, Financial Position Calc, Analysis Base Calc, Funding Analysis, Ratio Components, Scenario Summary |
| 101 | Opening Invoice Calc | CALC | Opening invoices in scope. Settlement may fall after the horizon. | One opening invoice | Opening Invoice ID | 60 | Resolved Assumptions, Scenario Resolution, Opening Invoices | Opening Balance Calc, Working Capital Calc, Coverage Check, Monthly Readiness, Model Checks |
| 102 | Opening Balance Calc | CALC | Resolved opening balances and settlement timing. | One opening account | Account ID | 17 | Resolved Assumptions, Opening Balances, Opening Balance Overrides, Opening Inventory Calc, Asset Calc, Loan Calc, Opening Invoice Calc | Monthly COGS, Monthly OPEX, Working Capital Calc, Tax Calc, Financial Position Calc, Model Checks |
| 103 | Working Capital Calc | CALC | Monthly receivables, payables and inventory. | One forecast month | Month Index | 36 | Forecast Calendar, Revenue Calc, Purchase Calc, Inventory Calc, Payroll Calc, Asset Calc, Recurring Cost Calc, OPEX Calc, Write-off Calc, Monthly OPEX, Opening Invoice Calc, Opening Balance Calc | Financial Position Calc, Monthly Readiness, Model Checks |
| 104 | Pre-Tax Profit Calc | CALC | Monthly profit before income tax. | One forecast month | Month Index | 36 | Forecast Calendar, Depreciation Calc, Monthly COGS, Monthly OPEX, Financing Calc | Tax Calc, Financial Position Calc, Analysis Base Calc, P&L Monthly, Company Profitability, Ratio Components, Scenario Summary, DEMO Regression |
| 105 | Tax Adjustment Calc | CALC | Income tax adjustments in scope. | One tax adjustment | Tax Adjustment ID | 60 | Resolved Assumptions, Scenario Resolution, Income Tax Adjustments | Tax Calc, Coverage Check, Monthly Readiness, Model Checks |
| 106 | Investment Cash Flow Calc | CALC | Incremental investment cash flows in scope. | One incremental cash flow | Cash Flow ID | 40 | Resolved Assumptions, Scenario Resolution, Investment Cash Flows | Coverage Check, Monthly Readiness, Model Checks, Investment Analysis |
| 107 | Tax Calc | CALC | Monthly sales tax and income tax under the selected income tax basis. | One forecast month | Month Index | 36 | Resolved Assumptions, Forecast Calendar, Tax Rate Change Calc, Revenue Calc, Purchase Calc, Asset Calc, Recurring Cost Calc, OPEX Calc, Opening Balance Calc, Pre-Tax Profit Calc, Tax Adjustment Calc | Financial Position Calc, Monthly Readiness, Model Checks, P&L Monthly |
| 108 | Financial Position Calc | CALC | Integrates cash flow and balance sheet from the schedules. | One forecast month | Month Index | 36 | Forecast Calendar, Revenue Calc, Depreciation Calc, Financing Calc, Opening Balance Calc, Working Capital Calc, Pre-Tax Profit Calc, Tax Calc | Analysis Base Calc, Monthly Readiness, Model Checks, P&L Monthly, Cash Flow Monthly, Balance Sheet Monthly, Company Profitability, Funding Analysis, Ratio Components, Scenario Summary, DEMO Regression |
| 109 | Analysis Base Calc | CALC | Monthly amounts used by the profitability, funding and ratio outputs. | One forecast month | Month Index | 36 | Forecast Calendar, Sales Margin Calc, Monthly COGS, OPEX Calc, Monthly OPEX, Financing Calc, Pre-Tax Profit Calc, Financial Position Calc | Company Profitability, SKU Profitability, Channel Profitability, Activity Profitability, Funding Analysis, Financial Ratios, Ratio Components |
| 110 | Coverage Check | CALC | Confirms that every in-scope record reaches its calculation with the same identity and granularity. | One coverage relationship | Coverage ID | 48 | Resolved Assumptions, Scenario Resolution, Tax Rate Changes, Ingredients Master, Supplier Price Master, Recipe Version Register, Recipe Composition, Wage History, Recipe Labour Mapping, Cost Pool Master, Operating Cost Master, Physical Product Master, Selling SKU Master, SKU Composition, Channel Price Master, Packaging Composition, Production Session Master, Sales Plan, Production Plan, Shift Plan, Purchase Plan, Material Disposal Plan, OPEX Plan, CAPEX Plan, Loan Terms, Owner Financing, Income Tax Adjustments, Investment Cash Flows, Opening Invoices, Receivable Write-offs, Opening Inventory, Tax Rate Change Calc, Price Applicability Calc, Material Unit Cost, Wage Applicability Calc, Standard Labour Calc, Recipe Version Calc, Recipe Line Calc, Operating Cost Calc, Standard Overhead Rates, Packaging Line Calc, Standard UPC, SKU Composition Calc, Standard SKU Cost, Channel Price Calc, Revenue Calc, Sales Quantity Expansion, Production Calc, Product Quantity Calc, Purchase Calc, Material Disposal Calc, Opening Inventory Calc, Payroll Calc, Asset Calc, Session Calc, Forecast UPC, Product COGS Calc, Sales Margin Calc, OPEX Calc, Write-off Calc, Loan Calc, Owner Financing Calc, Opening Invoice Calc, Tax Adjustment Calc, Investment Cash Flow Calc | Model Checks |
| 111 | Monthly Readiness | CALC | Readiness of each month. Failures in a month block that month; failures with no month in the horizon block every month. | One forecast month | Month Index | 36 | Resolved Assumptions, Forecast Calendar, Revenue Calc, Sales Quantity Expansion, Production Calc, Product Quantity Calc, Purchase Calc, Material Disposal Calc, Recipe Demand Calc, Material Requirements, Packaging Requirements, Inventory Calc, Payroll Calc, Overhead Calc, Recurring Cost Calc, Monthly COGS, OPEX Calc, Write-off Calc, Loan Schedule Calc, Debt Calc, Owner Financing Calc, Opening Invoice Calc, Working Capital Calc, Tax Adjustment Calc, Investment Cash Flow Calc, Tax Calc, Financial Position Calc, Model Checks | Monthly COGS, P&L Monthly, P&L Annual, Cash Flow Monthly, Cash Flow Annual, Balance Sheet Monthly, Balance Sheet Annual, Company Profitability, SKU Profitability, Channel Profitability, Activity Profitability, Product Profitability, Funding Analysis, Financial Ratios, Ratio Components, Scenario Summary, Model Readiness |
| 112 | Model Checks | OUTPUT | Live integrity checks. No fixture expectations are tested here. | One check | Check ID | 53 | Assumptions, Assumption Overrides, Category Master, Unit Conversion Master, Resolved Assumptions, Payment Terms Master, Tax Treatment Master, Tax Rate Changes, Supplier Master, Sales Channel Master, Customer Master, Ingredients Master, Supplier Price Master, Recipe Master, Recipe Version Register, Recipe Composition, Labour Master, Wage History, Standard Labour Activities, Recipe Labour Mapping, Cost Pool Master, Operating Cost Master, Physical Product Master, Selling SKU Master, SKU Composition, Channel Price Master, Packaging Composition, Activity Master, Supply Pool Master, Production Session Master, Sales Plan, Production Plan, Shift Plan, Purchase Plan, Material Disposal Plan, OPEX Plan, CAPEX Plan, Loan Terms, Loan Schedule, Owner Financing, Income Tax Adjustments, Investment Cash Flows, Opening Invoices, Receivable Write-offs, Opening Inventory, Opening Balance Overrides, Tax Rate Change Calc, Price Applicability Calc, Material Unit Cost, Wage Applicability Calc, Standard Labour Calc, Recipe Version Calc, Component Cost Calc, Recipe Unit Cost, Operating Cost Calc, Standard Overhead Rates, Packaging Line Calc, Standard UPC, Standard SKU Cost, Channel Price Calc, Revenue Calc, Sales Quantity Expansion, Production Calc, Product Quantity Calc, Purchase Calc, Material Disposal Calc, Recipe Demand Calc, Material Requirements, Packaging Requirements, Opening Inventory Calc, Inventory Calc, Payroll Calc, Asset Calc, Overhead Calc, Recurring Cost Calc, Sales Margin Calc, Monthly COGS, OPEX Calc, Write-off Calc, Loan Calc, Loan Schedule Calc, Debt Calc, Owner Financing Calc, Opening Invoice Calc, Opening Balance Calc, Working Capital Calc, Tax Adjustment Calc, Investment Cash Flow Calc, Tax Calc, Financial Position Calc, Coverage Check, SKU Profitability, Channel Profitability, Activity Profitability, Funding Analysis | Monthly Readiness, Model Readiness |
| 113 | P&L Monthly | OUTPUT | Monthly p&l for the selected scenario. | One line item; months across | Line Item | 46 | Forecast Calendar, Sales Channel Master, Revenue Calc, Monthly COGS, Monthly OPEX, Pre-Tax Profit Calc, Tax Calc, Financial Position Calc, Monthly Readiness | P&L Annual |
| 114 | P&L Annual | OUTPUT | Annual p&l. Flows are summed; balances use the period end. | One line item; fiscal years across | Line Item | 50 | Resolved Assumptions, Forecast Calendar, Monthly Readiness, P&L Monthly | - |
| 115 | Cash Flow Monthly | OUTPUT | Monthly cash flow for the selected scenario. | One line item; months across | Line Item | 28 | Forecast Calendar, Financial Position Calc, Monthly Readiness | Cash Flow Annual |
| 116 | Cash Flow Annual | OUTPUT | Annual cash flow. Flows are summed; balances use the period end. | One line item; fiscal years across | Line Item | 32 | Resolved Assumptions, Forecast Calendar, Monthly Readiness, Cash Flow Monthly | - |
| 117 | Balance Sheet Monthly | OUTPUT | Monthly balance sheet for the selected scenario. | One line item; months across | Line Item | 30 | Forecast Calendar, Financial Position Calc, Monthly Readiness | Balance Sheet Annual |
| 118 | Balance Sheet Annual | OUTPUT | Annual balance sheet. Flows are summed; balances use the period end. | One line item; fiscal years across | Line Item | 34 | Resolved Assumptions, Forecast Calendar, Monthly Readiness, Balance Sheet Monthly | - |
| 119 | Company Profitability | OUTPUT | Monthly contribution margin and break-even. Payroll and fixed overhead are treated as fixed. | One forecast month | Month Index | 36 | Resolved Assumptions, Forecast Calendar, Monthly COGS, Monthly OPEX, Pre-Tax Profit Calc, Financial Position Calc, Analysis Base Calc, Monthly Readiness | - |
| 120 | SKU Profitability | OUTPUT | Profitability for the analysis window on Assumptions. Shared fixed costs follow the allocation method on Assumptions. | One selling SKU | Selling SKU ID | 30 | Resolved Assumptions, Selling SKU Master, Standard SKU Cost, Sales Margin Calc, Analysis Base Calc, Monthly Readiness | Model Checks |
| 121 | Channel Profitability | OUTPUT | Profitability for the analysis window on Assumptions. Shared fixed costs follow the allocation method on Assumptions. | One channel | Channel ID | 10 | Resolved Assumptions, Sales Channel Master, Sales Margin Calc, OPEX Calc, Analysis Base Calc, Monthly Readiness | Model Checks |
| 122 | Activity Profitability | OUTPUT | Profitability for the analysis window on Assumptions. Shared fixed costs follow the allocation method on Assumptions. | One activity | Activity ID | 40 | Resolved Assumptions, Activity Master, Sales Margin Calc, OPEX Calc, Analysis Base Calc, Monthly Readiness | Model Checks |
| 123 | Product Profitability | OUTPUT | Physical product volumes and costs for the analysis window. Revenue is held at SKU level. | One physical product | Physical Product ID | 30 | Resolved Assumptions, Physical Product Master, Standard UPC, Product Quantity Calc, Forecast UPC, Product COGS Calc, Monthly Readiness | - |
| 124 | Funding Analysis | OUTPUT | Funding gap against the minimum desired cash. The gap is analysis only and adds no funding. | One forecast month | Month Index | 36 | Resolved Assumptions, Forecast Calendar, Product Quantity Calc, Financing Calc, Financial Position Calc, Analysis Base Calc, Monthly Readiness | Model Checks, Scenario Summary, Model Readiness |
| 125 | Investment Analysis | OUTPUT | Optional appraisal of the incremental cash flows entered. Month 1 is undiscounted. Results appear on the first row. | One forecast month | Month Index | 36 | Resolved Assumptions, Forecast Calendar, Investment Cash Flow Calc | - |
| 126 | Financial Ratios | OUTPUT | Monthly ratios. A zero or negative denominator gives N/A. | One ratio; months across | Ratio | 17 | Forecast Calendar, Analysis Base Calc, Monthly Readiness | - |
| 127 | Ratio Components | OUTPUT | Numerator and denominator behind every ratio on Financial Ratios. | One ratio component; months across | Component | 32 | Forecast Calendar, Financing Calc, Pre-Tax Profit Calc, Financial Position Calc, Analysis Base Calc, Monthly Readiness | - |
| 128 | Scenario Summary | OUTPUT | Full-horizon results of the selected scenario. Change the scenario on Assumptions. | One measure | Measure | 12 | Resolved Assumptions, Financing Calc, Pre-Tax Profit Calc, Financial Position Calc, Monthly Readiness, Funding Analysis | - |
| 129 | Model Readiness | OUTPUT | Overall readiness of the model. | One measure | Measure | 10 | Resolved Assumptions, Monthly Readiness, Model Checks, Funding Analysis | - |
| 130 | DEMO Regression | OUTPUT | DEMO only. Compares results with the original fixture. It never affects readiness. | One assertion | Assertion ID | 17 | Component Cost Calc, Recipe Unit Cost, Forecast UPC, Monthly COGS, Pre-Tax Profit Calc, Financial Position Calc | - |

## Migration summary by V2 logical table

| V2 sheet | V2 logical table | V3 sheets | Fields | Status |
|---|---|---|---|---|
| 00_Guide | Guide text | Start Here, User Guide, Navigation | 6 | 6 SPLIT |
| 01_Assumptions | Assumptions | Assumptions, Assumption Overrides, Tax Treatment Master, Resolved Assumptions, Coverage Check | 35 | 35 MIGRATED |
| 01_Assumptions | Validity flags (D33:D36) | Resolved Assumptions, Forecast Calendar, Model Checks | 4 | 4 MIGRATED |
| 01_Assumptions | Calendar G39:H75 and CalMirror BR39 on every sheet | Forecast Calendar | 4 | 4 CONSOLIDATED |
| (new in v6) | Category lists | Category Master | 3 | 3 NEW (v6) |
| (new in v6) | Unit conversions | Unit Conversion Master | 4 | 4 NEW (v6) |
| (new) | Scenario overrides of global assumptions | Assumption Overrides | 3 | 3 NEW |
| 02_Materials | Materials Entity | Ingredients Master | 11 | 11 MIGRATED |
| 02_Materials | Supplier Price Records | Supplier Price Master, Price Applicability Calc | 17 | 17 MIGRATED |
| 02_Materials | Purchase Price Month Expansion | Purchase Calc | 4 | 4 REPLACED |
| 03_Recipes | Recipe Headers | Recipe Version Register, Recipe Master | 13 | 13 SPLIT |
| 03_Recipes | Recipe Lines | Recipe Composition, Recipe Version Register, Recipe Line Calc | 11 | 11 MIGRATED |
| 04_Products | Physical Products | Physical Product Master | 11 | 11 MIGRATED |
| 04_Products | Selling SKU Master | Selling SKU Master, Standard SKU Cost | 8 | 8 MIGRATED |
| 04_Products | Channel Price Table | Channel Price Master, Channel Price Calc | 16 | 16 MIGRATED |
| 04_Products | SKU Composition | SKU Composition, SKU Composition Calc, Standard SKU Cost | 7 | 7 MIGRATED |
| 04_Products | Packaging Composition | Packaging Composition, Packaging Line Calc | 9 | 9 MIGRATED |
| 05_Labour | Labour Roles | Labour Master | 7 | 7 MIGRATED |
| 05_Labour | Wage History | Wage History, Wage Applicability Calc | 11 | 11 MIGRATED |
| 05_Labour | Standard Activities | Standard Labour Activities, Labour Master | 8 | 8 MIGRATED |
| 05_Labour | Recipe Activity Mapping | Recipe Labour Mapping | 5 | 5 MIGRATED |
| 06_Operating Costs | Operating Cost Master | Operating Cost Master, Cost Pool Master | 13 | 13 MIGRATED |
| 06_Operating Costs | Product Cost Pool Map | Physical Product Master | 5 | 1 RETIRED, 4 CONSOLIDATED |
| 06_Operating Costs | Cost Pool Register | Cost Pool Master | 4 | 4 MIGRATED |
| 07_Trading Terms | Channels / Customers / Tax (mixed records) | Sales Channel Master, Customer Master | 8 | 1 RETIRED, 7 SPLIT |
| 07_Trading Terms | Channel Settlement Terms | Sales Channel Master, Payment Terms Master | 5 | 5 CONSOLIDATED |
| 07_Trading Terms | Supplier Payment Terms | Supplier Master, Payment Terms Master | 5 | 5 MIGRATED |
| 07_Trading Terms | Tax Treatments | Tax Treatment Master | 5 | 5 MIGRATED |
| 07_Trading Terms | Forecast Month Index Helper | Forecast Calendar | 3 | 3 CONSOLIDATED |
| 07_Trading Terms | Opening AR/AP policy note | Opening Balances | 1 | 1 MIGRATED |
| 08_Activities | Activity Master | Activity Master | 5 | 5 MIGRATED |
| 08_Activities | Supply Pools | Supply Pool Master | 8 | 8 MIGRATED |
| (spec 7.11) | Session Details | Production Session Master | 5 | 5 NEW |
| 09_Sales Plan | Sales Plan | Sales Plan | 16 | 16 MIGRATED |
| 10_Production Plan | Production Plan | Production Plan, Production Calc | 12 | 12 MIGRATED |
| 11_Shift Plan | Shift Plan | Shift Plan | 15 | 15 MIGRATED |
| 12_Purchase Plan | Purchase Plan | Purchase Plan, Purchase Calc | 11 | 11 MIGRATED |
| (spec 8.27A) | Material disposal | Material Disposal Plan | 4 | 4 NEW |
| 13_OPEX Plan | OPEX Plan | OPEX Plan | 11 | 11 MIGRATED |
| 14_CAPEX Plan | CAPEX Plan | CAPEX Plan, Asset Calc | 17 | 17 MIGRATED |
| 15_Operational Keys | Operational Key Register | Product Quantity Calc | 9 | 7 REPLACED, 2 RETIRED |
| 15F_Financing Plan | Loan Terms | Loan Terms | 15 | 15 MIGRATED |
| 15F_Financing Plan | Custom Loan Schedule | Loan Schedule | 5 | 5 MIGRATED |
| 15F_Financing Plan | Owner Financing | Owner Financing | 7 | 7 MIGRATED |
| 16_Opening Balances | Opening material inventory | Opening Inventory | 6 | 6 MIGRATED |
| 16_Opening Balances | Opening Accounts | Opening Balances, Opening Balance Overrides, Opening Balance Calc | 7 | 7 MIGRATED |
| 17_Quantity Calc | Table A Demand Expansion | Sales Quantity Expansion, Sales Plan, SKU Composition Calc, SKU Composition | 19 | 19 MIGRATED |
| 17_Quantity Calc | Table B Operational Reconciliation | Product Quantity Calc | 19 | 17 MIGRATED, 2 RETIRED |
| 17_Quantity Calc | Table C Demand Key Coverage and snapshot | Coverage Check, Model Checks, Product Quantity Calc, Sales Quantity Expansion | 11 | 11 MIGRATED |
| 18_Revenue Calc | Revenue lines | Revenue Calc, Sales Plan | 21 | 19 MIGRATED, 2 RETIRED |
| 18_Revenue Calc | Revenue Totals | Monthly COGS, Model Readiness, Model Checks | 5 | 5 MIGRATED |
| 19A_Material Unit Cost | Table A Price Applicability | Price Applicability Calc, Supplier Price Master, Material Unit Cost, Assumptions | 17 | 17 MIGRATED |
| 19A_Material Unit Cost | Table B Material Unit Cost | Material Unit Cost | 11 | 11 MIGRATED |
| 19B_Component Cost | Table A Component Lines | Recipe Line Calc | 13 | 13 CONSOLIDATED |
| 19B_Component Cost | Table B Component Summary | Component Cost Calc | 7 | 7 MIGRATED |
| 19_DM Calc | Table A Finished Recipe Lines | Recipe Line Calc | 12 | 12 CONSOLIDATED |
| 19_DM Calc | Table B Finished Recipe Summary | Recipe Unit Cost, Standard UPC | 6 | 6 MIGRATED |
| 20_DL Calc | Table A Wage Applicability | Wage Applicability Calc, Wage History, Standard Labour Calc, Assumptions | 14 | 14 MIGRATED |
| 20_DL Calc | Table B Standard Labour Activity Rows | Standard Labour Calc, Wage Applicability Calc | 14 | 14 MIGRATED |
| 20_DL Calc | Table C Component Labour Summary | Component Cost Calc | 5 | 5 CONSOLIDATED |
| 20_DL Calc | Table D Component Labour into Finished | Recipe Line Calc | 8 | 8 CONSOLIDATED |
| 20_DL Calc | Table E Finished DL Roll-up | Recipe Unit Cost | 6 | 6 CONSOLIDATED |
| 20_DL Calc | Table F Planned Payroll | Payroll Calc, Shift Plan | 24 | 24 MIGRATED |
| 20_DL Calc | Table G0 Session participation | Labour Allocation Calc, Production Plan | 14 | 14 MIGRATED |
| 20_DL Calc | Table G Forecast DL by Operational Key | Forecast UPC, Labour Allocation Calc | 13 | 12 CONSOLIDATED, 1 RETIRED |
| 20_DL Calc | Payroll totals and Selling/Admin by month | Working Capital Calc, Monthly COGS, Monthly OPEX, Model Checks | 7 | 7 MIGRATED |
| 21_OH Calc | Table A Operating Cost Rates | Operating Cost Calc, Operating Cost Master | 10 | 10 MIGRATED |
| 21_OH Calc | Table B Standard Pool Rates | Standard Overhead Rates, Cost Pool Master | 5 | 5 MIGRATED |
| 21_OH Calc | Table C Forecast OH by month x pool | Overhead Calc, Assumptions, Cost Pool Master | 14 | 14 MIGRATED |
| 21_OH Calc | Table D Operational Key OH Allocation | Forecast UPC | 10 | 9 CONSOLIDATED, 1 RETIRED |
| 22_UPC Calc | Table A Packaging Composition Calc | Packaging Line Calc, Packaging Composition, Material Unit Cost | 12 | 12 MIGRATED |
| 22_UPC Calc | Table B Standard Physical Product UPC | Standard UPC | 13 | 13 MIGRATED |
| 22_UPC Calc | Table D Standard Selling SKU Cost | Standard SKU Cost | 6 | 6 MIGRATED |
| 22_UPC Calc | Stage 1 Acceptance Snapshot | Component Cost Calc, Recipe Unit Cost, Standard UPC, Standard SKU Cost, Material Unit Cost | 9 | 9 REPLACED |
| 22_UPC Calc | Table E Forecast Manufacturing Cost | Forecast UPC | 15 | 15 MIGRATED |
| 23_COGS Calc | Table A Sold / disposal by key | Product COGS Calc, Product Quantity Calc | 10 | 10 MIGRATED |
| 23_COGS Calc | Tables B, B2, C COGS reconciliation | Monthly COGS, Company Profitability, Product Quantity Calc | 32 | 32 CONSOLIDATED |
| 23_COGS Calc | Table D Sales-Level COGS Bridge | Sales COGS Calc, Revenue Calc, Sales Quantity Expansion, Sales Margin Calc, Sales Plan | 24 | 23 MIGRATED, 1 RETIRED |
| 23_COGS Calc | Bridge recon and April fixture check | Model Checks, Model Readiness, Monthly COGS, Company Profitability, P&L Annual, Sales Margin Calc, Sales COGS Calc, Monthly Readiness | 21 | 20 SPLIT, 1 RETIRED |
| 24_OPEX Calc | Table A OPEX Plan Transactions | OPEX Calc, OPEX Plan | 13 | 13 MIGRATED |
| 24_OPEX Calc | Table B Monthly OPEX Summary | Monthly OPEX, Model Checks, Monthly Readiness | 9 | 9 MIGRATED |
| 25_CAPEX Calc | Asset monthly schedule | Depreciation Calc, CAPEX Plan, Asset Calc | 25 | 25 MIGRATED |
| 25_CAPEX Calc | Monthly CAPEX Summary | Monthly COGS, Monthly OPEX, Financial Position Calc, Model Checks | 9 | 9 CONSOLIDATED |
| 26_Debt Calc | Loan monthly schedule | Debt Calc, Loan Calc | 11 | 11 MIGRATED |
| 26_Debt Calc | Monthly Debt Summary and Owner Financing | Financing Calc, Model Checks, Monthly Readiness | 10 | 10 CONSOLIDATED |
| 27_WC Calc | Table A Recipe Line Explosion | Material Requirements, Recipe Demand Calc, Recipe Line Calc, Recipe Composition | 15 | 15 MIGRATED |
| 27_WC Calc | Table B Component Material Explosion | Material Requirements, Recipe Demand Calc, Recipe Line Calc, Recipe Composition | 13 | 13 CONSOLIDATED |
| 27_WC Calc | Table C Packaging x Month | Packaging Requirements, Packaging Line Calc, Packaging Composition | 12 | 12 MIGRATED |
| 27_WC Calc | Table D0 Purchase Transaction Calc | Purchase Calc, Purchase Plan | 17 | 17 MIGRATED |
| 27_WC Calc | Table D Inventory x Month x Material | Assumptions, Inventory Calc | 19 | 19 MIGRATED |
| 27_WC Calc | Table E Packaging Cost by Stage | Packaging Requirements | 9 | 9 CONSOLIDATED |
| 27_WC Calc | Table F Production Pack Rate | Forecast UPC | 3 | 3 CONSOLIDATED |
| 27_WC Calc | Inventory readiness totals | Model Checks, Monthly COGS, P&L Annual | 8 | 8 CONSOLIDATED |
| 27_WC Calc | Table F Customer AR | Revenue Calc | 10 | 10 CONSOLIDATED |
| 27_WC Calc | Table G Supplier AP | Purchase Calc | 9 | 9 CONSOLIDATED |
| 27_WC Calc | Table H Monthly WC Summary | Working Capital Calc, Model Checks, Monthly Readiness | 13 | 13 MIGRATED |
| 28_Tax Calc | Tax schedule | Tax Calc, Tax Treatment Master, Assumptions | 23 | 23 MIGRATED |
| 29_P&L | Income statement | P&L Monthly, P&L Annual | 15 | 15 SPLIT |
| 30_Cash Flow | Cash flow statement | Cash Flow Monthly, Cash Flow Annual | 19 | 19 SPLIT |
| 31_Balance Sheet | Balance sheet | Balance Sheet Monthly, Balance Sheet Annual | 16 | 16 SPLIT |
| 31_Balance Sheet | Opening BS Validation | Opening Balance Calc, Model Checks | 4 | 4 MIGRATED |
| 32_Profitability | Table A Company Profitability | Company Profitability, Scenario Summary, Model Readiness, Model Checks, Assumptions, User Guide, Navigation, Monthly COGS | 32 | 32 MIGRATED |
| 32_Profitability | Table B Channel Profitability | Channel Profitability, Company Profitability, Model Checks | 15 | 15 MIGRATED |
| 32_Profitability | Table C Activity Profitability | Activity Profitability, Model Checks | 14 | 14 MIGRATED |
| 32_Profitability | Table D SKU Profitability | SKU Profitability, Model Checks | 10 | 10 MIGRATED |
| 33_Financial Ratios | Ratio list | Financial Ratios, Ratio Components | 21 | 21 MIGRATED |
| 34_Funding Analysis | Funding schedule | Funding Analysis, Monthly Readiness, Model Readiness | 23 | 23 MIGRATED |
| 35S_Scenario Engine | Disabled simultaneous engine | - | 3 | 3 RETIRED |
| 35_Scenarios | Scenario plan presence | Scenario Resolution, Model Readiness, Scenario Summary, Resolved Assumptions, P&L Monthly, Cash Flow Monthly | 24 | 22 MIGRATED, 2 RETIRED |
| 36_Model Checks | Stage 1-5B checks | Model Checks, Monthly Readiness, Coverage Check | 74 | 72 REPLACED, 2 RETIRED |
| 36_Model Checks | Readiness Layers | Model Readiness, Monthly Readiness | 4 | 4 SPLIT |
| 22_UPC Calc | Table C SKU Composition Cost Expansion | SKU Composition Calc, SKU Composition | 8 | 8 MIGRATED |

## Consolidated fields

| V2 sheet | V2 table | V2 field | V3 sheet | V3 field | Note |
|---|---|---|---|---|---|
| 01_Assumptions | Calendar G39:H75 and CalMirror BR39 on every sheet | Cal Index | Forecast Calendar | Month Index |  |
| 01_Assumptions | Calendar G39:H75 and CalMirror BR39 on every sheet | Month Key | Forecast Calendar | Forecast Month |  |
| 01_Assumptions | Calendar G39:H75 and CalMirror BR39 on every sheet | In Horizon | Forecast Calendar | In Horizon |  |
| 01_Assumptions | Calendar G39:H75 and CalMirror BR39 on every sheet | CalMirror copies | Forecast Calendar | Month Label | The per-sheet copies were helper cells; sheets now read Forecast Calendar directly |
| 06_Operating Costs | Product Cost Pool Map | Physical Product ID | Physical Product Master | Physical Product ID |  |
| 06_Operating Costs | Product Cost Pool Map | Cost Pool ID | Physical Product Master | Cost Pool ID |  |
| 06_Operating Costs | Product Cost Pool Map | Active Status | Physical Product Master | Cost Pool ID | Every product must name a pool; use a No overhead pool where none applies |
| 06_Operating Costs | Product Cost Pool Map | Notes | Physical Product Master | Notes | V2 note on POOL-NONE is expressed by Pool Type on Cost Pool Master |
| 07_Trading Terms | Channel Settlement Terms | Channel ID | Sales Channel Master | Channel ID + Payment Terms ID | The channel points to its terms |
| 07_Trading Terms | Channel Settlement Terms | Settlement Lag Months | Payment Terms Master | Settlement Lag Months |  |
| 07_Trading Terms | Channel Settlement Terms | Payment Method | Payment Terms Master | Settlement Type |  |
| 07_Trading Terms | Channel Settlement Terms | Active Status | Payment Terms Master | Status |  |
| 07_Trading Terms | Channel Settlement Terms | Notes | Payment Terms Master | Notes |  |
| 07_Trading Terms | Forecast Month Index Helper | Month | Forecast Calendar | Month Label |  |
| 07_Trading Terms | Forecast Month Index Helper | Month Index | Forecast Calendar | Month Index |  |
| 07_Trading Terms | Forecast Month Index Helper | Month Start Date | Forecast Calendar | Forecast Month |  |
| 19B_Component Cost | Table A Component Lines | Recipe Line ID | Recipe Line Calc | Recipe Line ID |  |
| 19B_Component Cost | Table A Component Lines | Component Recipe ID | Recipe Line Calc | Recipe Version ID |  |
| 19B_Component Cost | Table A Component Lines | Input Type | Recipe Line Calc | Input Type |  |
| 19B_Component Cost | Table A Component Lines | Input ID | Recipe Line Calc | Input ID |  |
| 19B_Component Cost | Table A Component Lines | Consumption Qty | Recipe Line Calc | Consumption Qty per Batch |  |
| 19B_Component Cost | Table A Component Lines | Consumption Unit | Recipe Line Calc | Consumption Unit |  |
| 19B_Component Cost | Table A Component Lines | Conversion Factor | Recipe Line Calc | Conversion Factor |  |
| 19B_Component Cost | Table A Component Lines | Material Base Unit | Recipe Line Calc | Input Base Unit |  |
| 19B_Component Cost | Table A Component Lines | UnitCompatible | Recipe Line Calc | Conversion Factor | An incompatible unit gives 0 and fails validation |
| 19B_Component Cost | Table A Component Lines | Normalized Qty | Recipe Line Calc | Normalized Qty |  |
| 19B_Component Cost | Table A Component Lines | Applicable Material Cost | Recipe Line Calc | Material Unit Cost |  |
| 19B_Component Cost | Table A Component Lines | Extended Material Cost | Recipe Line Calc | Direct Material Cost |  |
| 19B_Component Cost | Table A Component Lines | Validation | Recipe Line Calc | Validation |  |
| 19_DM Calc | Table A Finished Recipe Lines | Recipe Line ID | Recipe Line Calc | Recipe Line ID |  |
| 19_DM Calc | Table A Finished Recipe Lines | Parent Recipe ID | Recipe Line Calc | Recipe Version ID |  |
| 19_DM Calc | Table A Finished Recipe Lines | Input Type | Recipe Line Calc | Input Type |  |
| 19_DM Calc | Table A Finished Recipe Lines | Input ID | Recipe Line Calc | Input ID |  |
| 19_DM Calc | Table A Finished Recipe Lines | Consumption Qty | Recipe Line Calc | Consumption Qty per Batch |  |
| 19_DM Calc | Table A Finished Recipe Lines | Consumption Unit | Recipe Line Calc | Consumption Unit |  |
| 19_DM Calc | Table A Finished Recipe Lines | Conversion Factor | Recipe Line Calc | Conversion Factor |  |
| 19_DM Calc | Table A Finished Recipe Lines | Base / Output Unit | Recipe Line Calc | Input Base Unit |  |
| 19_DM Calc | Table A Finished Recipe Lines | UnitCompatible | Recipe Line Calc | Conversion Factor | An incompatible unit gives 0 and fails validation |
| 19_DM Calc | Table A Finished Recipe Lines | Applicable Unit/Batch Cost | Recipe Line Calc | Unit Cost |  |
| 19_DM Calc | Table A Finished Recipe Lines | Extended Cost | Recipe Line Calc | Extended Cost |  |
| 19_DM Calc | Table A Finished Recipe Lines | Validation | Recipe Line Calc | Validation |  |
| 20_DL Calc | Table C Component Labour Summary | Component Recipe ID | Component Cost Calc | Recipe Version ID |  |
| 20_DL Calc | Table C Component Labour Summary | Batch Labour | Component Cost Calc | Batch Labour Cost |  |
| 20_DL Calc | Table C Component Labour Summary | Batch Output | Component Cost Calc | Batch Output Qty |  |
| 20_DL Calc | Table C Component Labour Summary | Unit Labour | Component Cost Calc | Labour Cost per Unit |  |
| 20_DL Calc | Table C Component Labour Summary | Validation | Component Cost Calc | Validation |  |
| 20_DL Calc | Table D Component Labour into Finished | Recipe Line ID | Recipe Line Calc | Recipe Line ID |  |
| 20_DL Calc | Table D Component Labour into Finished | Parent Recipe ID | Recipe Line Calc | Recipe Version ID |  |
| 20_DL Calc | Table D Component Labour into Finished | Input Type | Recipe Line Calc | Input Type |  |
| 20_DL Calc | Table D Component Labour into Finished | Input ID | Recipe Line Calc | Input ID |  |
| 20_DL Calc | Table D Component Labour into Finished | Consumption Qty | Recipe Line Calc | Consumption Qty per Batch |  |
| 20_DL Calc | Table D Component Labour into Finished | Consumption Unit | Recipe Line Calc | Consumption Unit |  |
| 20_DL Calc | Table D Component Labour into Finished | Extended Comp Labour | Recipe Line Calc | Extended Component Labour |  |
| 20_DL Calc | Table D Component Labour into Finished | Validation | Recipe Line Calc | Validation |  |
| 20_DL Calc | Table E Finished DL Roll-up | Recipe ID | Recipe Unit Cost | Recipe Version ID |  |
| 20_DL Calc | Table E Finished DL Roll-up | Own Batch Labour | Recipe Unit Cost | Own Batch Labour |  |
| 20_DL Calc | Table E Finished DL Roll-up | Comp Labour Batch | Recipe Unit Cost | Component Batch Labour |  |
| 20_DL Calc | Table E Finished DL Roll-up | Batch Output | Recipe Unit Cost | Batch Output Qty |  |
| 20_DL Calc | Table E Finished DL Roll-up | Total DL per Gross | Recipe Unit Cost | Labour Cost per Unit |  |
| 20_DL Calc | Table E Finished DL Roll-up | Validation | Recipe Unit Cost | Validation |  |
| 20_DL Calc | Table G Forecast DL by Operational Key | Operational Key ID | Forecast UPC | Operational Key ID |  |
| 20_DL Calc | Table G Forecast DL by Operational Key | OpKey Gross | Forecast UPC | Gross Qty |  |
| 20_DL Calc | Table G Forecast DL by Operational Key | Product-Month Gross | Labour Allocation Calc | Product Driver | Held per production line |
| 20_DL Calc | Table G Forecast DL by Operational Key | DL from Unsessioned Product Shifts | Labour Allocation Calc | Product Payroll Allocated | Held per production line |
| 20_DL Calc | Table G Forecast DL by Operational Key | Allocated Forecast DL | Forecast UPC | Direct Labour |  |
| 20_DL Calc | Table G Forecast DL by Operational Key | Validation | Forecast UPC | Validation |  |
| 20_DL Calc | Table G Forecast DL by Operational Key | Forecast Month | Forecast UPC | Month Index |  |
| 20_DL Calc | Table G Forecast DL by Operational Key | Supply Pool | Forecast UPC | Supply Pool ID |  |
| 20_DL Calc | Table G Forecast DL by Operational Key | Physical Product ID | Forecast UPC | Physical Product ID |  |
| 20_DL Calc | Table G Forecast DL by Operational Key | DL from G0 Sessioned | Labour Allocation Calc | Allocated Payroll | Held per production line and summed into Direct Labour |
| 20_DL Calc | Table G Forecast DL by Operational Key | DL from Product Shifts | Labour Allocation Calc | Product Payroll Allocated | Held per production line |
| 20_DL Calc | Table G Forecast DL by Operational Key | DL from Session Shifts | Labour Allocation Calc | Session Payroll Allocated | Held per production line |
| 21_OH Calc | Table D Operational Key OH Allocation | Operational Key ID | Forecast UPC | Operational Key ID |  |
| 21_OH Calc | Table D Operational Key OH Allocation | Cost Pool ID | Forecast UPC | Cost Pool ID |  |
| 21_OH Calc | Table D Operational Key OH Allocation | Gross Qty | Forecast UPC | Gross Qty |  |
| 21_OH Calc | Table D Operational Key OH Allocation | Driver Flag | Forecast UPC | Overhead Driver |  |
| 21_OH Calc | Table D Operational Key OH Allocation | VOH Allocated | Forecast UPC | Variable Overhead |  |
| 21_OH Calc | Table D Operational Key OH Allocation | FOH Allocated | Forecast UPC | Fixed Overhead |  |
| 21_OH Calc | Table D Operational Key OH Allocation | Forecast Month | Forecast UPC | Month Index |  |
| 21_OH Calc | Table D Operational Key OH Allocation | Physical Product ID | Forecast UPC | Physical Product ID |  |
| 21_OH Calc | Table D Operational Key OH Allocation | Validation | Forecast UPC | Validation |  |
| 23_COGS Calc | Tables B, B2, C COGS reconciliation | Sold-product manufacturing cost | Monthly COGS | Sold Manufacturing Cost |  |
| 23_COGS Calc | Tables B, B2, C COGS reconciliation | Disposal | Monthly COGS | Disposal Cost |  |
| 23_COGS Calc | Tables B, B2, C COGS reconciliation | Unallocated fixed manufacturing OH | Monthly COGS | Unallocated Fixed Overhead |  |
| 23_COGS Calc | Tables B, B2, C COGS reconciliation | Unabsorbed manufacturing cost | Monthly COGS | Unabsorbed Manufacturing Cost + Unallocated Payroll | V2 combined both |
| 23_COGS Calc | Tables B, B2, C COGS reconciliation | Sale-stage packaging | Monthly COGS | Sale Packaging |  |
| 23_COGS Calc | Tables B, B2, C COGS reconciliation | Total manufacturing cost incurred | Monthly COGS | Manufacturing Cost Incurred |  |
| 23_COGS Calc | Tables B, B2, C COGS reconciliation | Total COGS | Monthly COGS | Total COGS |  |
| 23_COGS Calc | Tables B, B2, C COGS reconciliation | Mfg identity | Monthly COGS | Reconciliation Difference |  |
| 23_COGS Calc | Tables B, B2, C COGS reconciliation | Source ingredient consume value | Monthly COGS | Direct Materials Consumed |  |
| 23_COGS Calc | Tables B, B2, C COGS reconciliation | Source incurred payroll | Monthly COGS | Manufacturing Payroll |  |
| 23_COGS Calc | Tables B, B2, C COGS reconciliation | Source incurred OH | Monthly COGS | Overhead Incurred |  |
| 23_COGS Calc | Tables B, B2, C COGS reconciliation | Bridge Sold Mfg | Monthly COGS | Bridge Sold Cost |  |
| 23_COGS Calc | Tables B, B2, C COGS reconciliation | Month Bridge Recon | Monthly COGS | Bridge Difference |  |
| 23_COGS Calc | Tables B, B2, C COGS reconciliation | Validation | Monthly COGS | Validation |  |
| 23_COGS Calc | Tables B, B2, C COGS reconciliation | Draft Revenue | Monthly COGS | Draft Revenue |  |
| 23_COGS Calc | Tables B, B2, C COGS reconciliation | Validated Revenue | Monthly COGS | Validated Revenue |  |
| 23_COGS Calc | Tables B, B2, C COGS reconciliation | Gross Profit (validated) | Company Profitability | Gross Profit |  |
| 23_COGS Calc | Tables B, B2, C COGS reconciliation | M2 Unallocated FOH | Monthly COGS | Unallocated Fixed Overhead |  |
| 23_COGS Calc | Tables B, B2, C COGS reconciliation | Qty identity | Product Quantity Calc | Closing Qty | Disposal is sellable less sold, so the identity holds by construction |
| 23_COGS Calc | Tables B, B2, C COGS reconciliation | Source production packaging consume value | Monthly COGS | Production Packaging Consumed |  |
| 23_COGS Calc | Tables B, B2, C COGS reconciliation | Source total incurred mfg | Monthly COGS | Manufacturing Cost Incurred |  |
| 23_COGS Calc | Tables B, B2, C COGS reconciliation | Disposition total | Monthly COGS | Reconciliation Difference | The disposition is the second term of this difference |
| 23_COGS Calc | Tables B, B2, C COGS reconciliation | Independent source vs disposition recon | Monthly COGS | Reconciliation Difference |  |
| 23_COGS Calc | Tables B, B2, C COGS reconciliation | Allocated-path incurred | Monthly COGS | Allocated Manufacturing Cost |  |
| 23_COGS Calc | Tables B, B2, C COGS reconciliation | Source vs allocated-path | Monthly COGS | Validation | ALLOCATION FAIL |
| 23_COGS Calc | Tables B, B2, C COGS reconciliation | Table C Forecast Month | Monthly COGS | Forecast Month |  |
| 23_COGS Calc | Tables B, B2, C COGS reconciliation | Table C Incurred Mfg | Monthly COGS | Manufacturing Cost Incurred |  |
| 23_COGS Calc | Tables B, B2, C COGS reconciliation | Table C Sold Mfg | Monthly COGS | Sold Manufacturing Cost |  |
| 23_COGS Calc | Tables B, B2, C COGS reconciliation | Table C Unalloc FOH | Monthly COGS | Unallocated Fixed Overhead |  |
| 23_COGS Calc | Tables B, B2, C COGS reconciliation | Table C Unabsorbed | Monthly COGS | Unabsorbed Manufacturing Cost + Unallocated Payroll |  |
| 23_COGS Calc | Tables B, B2, C COGS reconciliation | Table C Sale Pack | Monthly COGS | Sale Packaging |  |
| 23_COGS Calc | Tables B, B2, C COGS reconciliation | Bridge Sale Pack | Monthly COGS | Bridge Sale Packaging |  |
| 25_CAPEX Calc | Monthly CAPEX Summary | Mfg Depreciation | Monthly COGS | Manufacturing Depreciation |  |
| 25_CAPEX Calc | Monthly CAPEX Summary | Non-Mfg Depreciation | Monthly OPEX | Non-manufacturing Depreciation |  |
| 25_CAPEX Calc | Monthly CAPEX Summary | Total Depreciation | Financial Position Calc | Depreciation Add-back |  |
| 25_CAPEX Calc | Monthly CAPEX Summary | CAPEX Cash | Financial Position Calc | CAPEX Payments | Shown as a negative cash flow |
| 25_CAPEX Calc | Monthly CAPEX Summary | Net FA Closing | Financial Position Calc | Net Fixed Assets |  |
| 25_CAPEX Calc | Monthly CAPEX Summary | Gross FA | Financial Position Calc | Gross Fixed Assets |  |
| 25_CAPEX Calc | Monthly CAPEX Summary | Accum Dep | Financial Position Calc | Accumulated Depreciation | Shown as a negative amount |
| 25_CAPEX Calc | Monthly CAPEX Summary | Month | Financial Position Calc | Forecast Month |  |
| 25_CAPEX Calc | Monthly CAPEX Summary | Validation | Model Checks | CHK-AC |  |
| 26_Debt Calc | Monthly Debt Summary and Owner Financing | Month | Financing Calc | Month Index | Month Index on Forecast Calendar identifies the month |
| 26_Debt Calc | Monthly Debt Summary and Owner Financing | Interest Expense | Financing Calc | Interest |  |
| 26_Debt Calc | Monthly Debt Summary and Owner Financing | Interest Paid | Financing Calc | Interest Paid |  |
| 26_Debt Calc | Monthly Debt Summary and Owner Financing | Drawdown | Financing Calc | Drawdown |  |
| 26_Debt Calc | Monthly Debt Summary and Owner Financing | Principal Paid | Financing Calc | Principal Repayment |  |
| 26_Debt Calc | Monthly Debt Summary and Owner Financing | Closing Debt | Financing Calc | Closing Debt |  |
| 26_Debt Calc | Monthly Debt Summary and Owner Financing | Fee Expense | Financing Calc | Fee Expense |  |
| 26_Debt Calc | Monthly Debt Summary and Owner Financing | Owner Contributions | Financing Calc | Owner Contributions |  |
| 26_Debt Calc | Monthly Debt Summary and Owner Financing | Owner Distributions | Financing Calc | Owner Distributions |  |
| 26_Debt Calc | Monthly Debt Summary and Owner Financing | Validation | Model Checks; Monthly Readiness | CHK-DEBT + Finance Failures |  |
| 27_WC Calc | Table B Component Material Explosion | Component Recipe Line ID | Material Requirements | Recipe Line ID |  |
| 27_WC Calc | Table B Component Material Explosion | Component Demand (piece-eq) | Material Requirements | Output Demand |  |
| 27_WC Calc | Table B Component Material Explosion | Exploded Material Qty | Material Requirements | Material Qty |  |
| 27_WC Calc | Table B Component Material Explosion | Exploded Material Value | Material Requirements | Material Value |  |
| 27_WC Calc | Table B Component Material Explosion | Finished Recipe Consumer | Material Requirements | Component Value | Each finished line carries its own component cost |
| 27_WC Calc | Table B Component Material Explosion | Component Recipe ID | Recipe Demand Calc | Recipe Version ID | Reached through Version Row |
| 27_WC Calc | Table B Component Material Explosion | Material ID | Material Requirements | Input ID |  |
| 27_WC Calc | Table B Component Material Explosion | Mat Qty per Comp Batch | Material Requirements | Qty per Output Unit | Batch quantity divided by batch output |
| 27_WC Calc | Table B Component Material Explosion | Comp Batch Output | Recipe Line Calc | Batch Output Qty |  |
| 27_WC Calc | Table B Component Material Explosion | Line Active | Recipe Composition | Status | The source Status decides whether the row is calculated; inactive rows stay blank on the calculation sheet |
| 27_WC Calc | Table B Component Material Explosion | Forecast Month | Material Requirements | Month Index |  |
| 27_WC Calc | Table B Component Material Explosion | Validation | Material Requirements | Failure Flag |  |
| 27_WC Calc | Table B Component Material Explosion | Issue Rate | Material Requirements | Issue Rate |  |
| 27_WC Calc | Table E Packaging Cost by Stage | Issue Rate | Packaging Requirements | Issue Rate |  |
| 27_WC Calc | Table E Packaging Cost by Stage | Extended Cost | Packaging Requirements | Packaging Value |  |
| 27_WC Calc | Table E Packaging Cost by Stage | Packaging Composition ID | Packaging Requirements | Packaging Composition ID |  |
| 27_WC Calc | Table E Packaging Cost by Stage | Stage | Packaging Requirements | Stage |  |
| 27_WC Calc | Table E Packaging Cost by Stage | Material ID | Packaging Requirements | Packaging Material ID |  |
| 27_WC Calc | Table E Packaging Cost by Stage | Applies To ID | Packaging Requirements | Target ID |  |
| 27_WC Calc | Table E Packaging Cost by Stage | Forecast Month | Packaging Requirements | Month Index |  |
| 27_WC Calc | Table E Packaging Cost by Stage | Qty | Packaging Requirements | Packaging Qty |  |
| 27_WC Calc | Table E Packaging Cost by Stage | Validation | Packaging Requirements | Failure Flag |  |
| 27_WC Calc | Table F Production Pack Rate | Prod Pack Rate per Sellable | Forecast UPC | Packaging per Sellable | Held per operational key |
| 27_WC Calc | Table F Production Pack Rate | Physical Product ID | Forecast UPC | Physical Product ID |  |
| 27_WC Calc | Table F Production Pack Rate | Validation | Forecast UPC | Validation |  |
| 27_WC Calc | Inventory readiness totals | Any inventory shortage | Model Checks | CHK-INV |  |
| 27_WC Calc | Inventory readiness totals | Sale-stage pack by month | Monthly COGS | Sale Packaging |  |
| 27_WC Calc | Inventory readiness totals | Source production pack consume value | Monthly COGS | Production Packaging Consumed |  |
| 27_WC Calc | Inventory readiness totals | Sale-stage pack cost (all months) | P&L Annual | Sale Packaging |  |
| 27_WC Calc | Inventory readiness totals | Production-stage pack cost (all months) | Monthly COGS | Production Packaging Consumed | V2 showed one total; V3 holds the amount for every month |
| 27_WC Calc | Inventory readiness totals | Inventory readiness | Model Checks | CHK-INV + CHK-PU |  |
| 27_WC Calc | Inventory readiness totals | Purchase transaction valuation check | Model Checks | CHK-PU |  |
| 27_WC Calc | Inventory readiness totals | Source ingredient consume value | Monthly COGS | Direct Materials Consumed | V2 showed one total; V3 holds the amount for every month |
| 27_WC Calc | Table F Customer AR | Customer ID | Revenue Calc | Customer ID |  |
| 27_WC Calc | Table F Customer AR | Gross Invoice | Revenue Calc | Gross Invoice |  |
| 27_WC Calc | Table F Customer AR | Settlement Lag Months | Revenue Calc | Settlement Lag Months |  |
| 27_WC Calc | Table F Customer AR | Collection Month | Revenue Calc | Collection Index |  |
| 27_WC Calc | Table F Customer AR | Settlement Status | Revenue Calc | Settlement Status |  |
| 27_WC Calc | Table F Customer AR | Validation | Revenue Calc | Validation |  |
| 27_WC Calc | Table F Customer AR | Sales Plan ID | Revenue Calc | Sales Plan ID |  |
| 27_WC Calc | Table F Customer AR | Forecast Month | Revenue Calc | Forecast Month |  |
| 27_WC Calc | Table F Customer AR | Channel ID | Revenue Calc | Channel ID |  |
| 27_WC Calc | Table F Customer AR | Net Line Revenue | Revenue Calc | Draft Revenue |  |
| 27_WC Calc | Table G Supplier AP | Gross Supplier Invoice | Purchase Calc | Gross Invoice |  |
| 27_WC Calc | Table G Supplier AP | Payment Lag Months | Purchase Calc | Settlement Lag Months |  |
| 27_WC Calc | Table G Supplier AP | Payment Month | Purchase Calc | Payment Index |  |
| 27_WC Calc | Table G Supplier AP | Settlement Status | Purchase Calc | Settlement Status |  |
| 27_WC Calc | Table G Supplier AP | Validation | Purchase Calc | Validation |  |
| 27_WC Calc | Table G Supplier AP | Purchase Plan ID | Purchase Calc | Purchase Plan ID |  |
| 27_WC Calc | Table G Supplier AP | Forecast Month | Purchase Calc | Forecast Month |  |
| 27_WC Calc | Table G Supplier AP | Material ID | Purchase Calc | Material ID |  |
| 27_WC Calc | Table G Supplier AP | Receipt Value | Purchase Calc | Receipt Value |  |

## Retired V2 fields

| V2 sheet | V2 table | Field | Reason |
|---|---|---|---|
| 06_Operating Costs | Product Cost Pool Map | Map ID | V2 used one pool per product and looked it up by product. The pool is now an attribute of the product; PCM IDs are listed in v3-id-mapping.csv |
| 07_Trading Terms | Channels / Customers / Tax (mixed records) | Record Type | The record type is the sheet itself: Sales Channel Master, Customer Master or Tax Treatment Master |
| 15_Operational Keys | Operational Key Register | Active Status | Operational keys are derived from in-scope sales and production rows. Deactivate the sales or production rows instead |
| 15_Operational Keys | Operational Key Register | Notes | Operational keys are derived from in-scope sales and production rows, so there is no input row. Notes belong on the sales or production rows |
| 17_Quantity Calc | Table B Operational Reconciliation | Key Active | Operational keys are derived from in-scope sales and production rows, so every derived key is active |
| 17_Quantity Calc | Table B Operational Reconciliation | In Register | Operational keys are derived from in-scope sales and production rows, so no separate register exists. Coverage Check confirms each source row has a key |
| 18_Revenue Calc | Revenue lines | Comparison Line Revenue | Simultaneous scenario comparison is deferred to the web application (D-109-REV); V2 left this disabled |
| 18_Revenue Calc | Revenue lines | Comparison Validation | Simultaneous scenario comparison is deferred to the web application (D-109-REV); V2 left this disabled |
| 20_DL Calc | Table G Forecast DL by Operational Key | Spare | Empty placeholder column in V2 |
| 21_OH Calc | Table D Operational Key OH Allocation | Key Active | Operational keys are derived from in-scope sales and production rows, so every derived key is active |
| 23_COGS Calc | Table D Sales-Level COGS Bridge | Comparison Status | Simultaneous scenario comparison is deferred to the web application (D-109-REV); V2 left this disabled |
| 23_COGS Calc | Bridge recon and April fixture check | REGRESSION ONLY April financial present | Fixture-only indicator. The April case is numerical test N13 |
| 35S_Scenario Engine | Disabled simultaneous engine | Engine Status | Simultaneous scenario comparison is deferred to the web application (D-109-REV); V2 left this disabled |
| 35S_Scenario Engine | Disabled simultaneous engine | Authoritative engine | Simultaneous scenario comparison is deferred to the web application (D-109-REV); V2 left this disabled |
| 35S_Scenario Engine | Disabled simultaneous engine | Do not repair | Simultaneous scenario comparison is deferred to the web application (D-109-REV); V2 left this disabled |
| 35_Scenarios | Scenario plan presence | Simultaneous Comparison | Simultaneous scenario comparison is deferred to the web application (D-109-REV); V2 left this disabled |
| 35_Scenarios | Scenario plan presence | Simultaneous comparison status | Simultaneous scenario comparison is deferred to the web application (D-109-REV); V2 left this disabled |
| 36_Model Checks | Stage 1-5B checks | CHK-COMP-LABOUR | Checked one fixture recipe (RCP-SKIN-DEMO). Invalid component labour on any recipe raises CHK-STD-CC |
| 36_Model Checks | Stage 1-5B checks | CHK-FONT-META | V2 showed NOT EVALUATED in the workbook. Structural test S04 verifies colours in the exported file |
