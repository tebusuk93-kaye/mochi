# V3 Known Limitations

The earlier limitations on manual operational keys, the 200-row overflow window, whole-forecast gating, monthly-only effective dates, same-month payments, tax scope, interest timing, investment analysis, standard overhead, per-version labour, overhead overrides, fee timing, shared opening balances and mixed calculation columns were resolved. See the migration register for details.

## Verification

| # | Limitation | Supporting V2 behavior, spec or decision |
|---|---|---|
| 1 | The workbooks were recalculated in LibreOffice Calc 24.2.7.2 only. Before relying on the model, open DEMO in Excel and confirm that DEMO Regression passes and Model Readiness is READY. | V2 v1.5.4 limitation 1: no Microsoft Excel available. |
| 2 | Dropdowns and sorting were not exercised through a user interface. | Structural test S09 inspects dropdown definitions and N03 simulates sorting by reordering rows. V2 v1.5.4 likewise left Excel-only checks unevaluated. |
| 3 | Several spec section 12.2 mutations were combined in one case where their effects can be separated. | Departure from the isolated-mutation preference in spec 12.1. The exact spec 12.3 mutations run separately (N25-N29), and each combined effect has its own expected and actual result. |

## Scope

| # | Limitation | Supporting V2 behavior, spec or decision |
|---|---|---|
| 4 | One scenario is calculated at a time. | D-109-REV defers simultaneous comparison to the web application. |
| 5 | Finished goods and components are not carried between periods. Unsold output is disposed of in the same supply pool. Monthly pools do not prove daily feasibility. | D-002 (same-day daifuku); D-110 (component inventory off); decision log Stage 3 residual defers carry-forward for storable products; I-007. V2 had no carry-forward. |
| 6 | Components may contain materials only. | Spec 03: initial nesting is components feeding finished products, deeper only by approved extension. V2 had one level. |
| 7 | A SKU holds at most four products. | V2 check S2-COV-COMP limits composition to four slots per SKU. The V3 mandate requires at least four. |
| 8 | Recurring cost windows, sessions, depreciation, asset disposal, loans, owner financing, material disposal, tax adjustments, write-offs and deactivation work in whole months. Deposits, prepayments and payroll lags are in whole months. Material inventory is costed and checked by month. | D-119 and spec 3 make monthly statements authoritative and allow a documented monthly convention. V2 planned every schedule by month. T-016 sets monthly depreciation and D-102 monthly inventory costing. |
| 9 | All production in one operational key must use one recipe version, and a finished recipe cannot switch component version between its first and last production date in a month. Use separate supply pools or align the change with a month boundary. | V2 22 held one recipe per operational key and planned production by month. D-102 costs materials by month. |
| 10 | Deposits and prepayments dated before the forecast start are rejected; enter them as opening deferred revenue or prepaid expenses. Advance terms do not apply to sales, purchases or CAPEX. CAPEX cost and its recoverable tax are separate payables. | Spec 16 puts balances at the start in opening balances. Customer advances use Deposit Share (spec 27E). V2 had no advance terms. Spec 25 separates acquisition cost from recoverable tax. |
| 11 | There is no tax depreciation schedule and no separate remittance calendar. Enter tax depreciation differences on Income Tax Adjustments. Each tax type has one payment lag. On the fiscal-year basis, months before the forecast start count as zero and the current month's rate applies to year-to-date income. | Spec 28 provides tax adjustments and forbids invented tax assumptions. V2 used one lag per tax type and had no fiscal-year or tax depreciation schedule. |
| 12 | Depreciation is straight line only. | T-016 and spec 25 define monthly straight line. V2 supported only straight line. |
| 13 | Financing fees are expensed or amortized; there is no Other treatment. A first repayment date is expressed through grace months or a Custom schedule. Loan intervals must divide the term and grace months. | D-112 and T-017 ask for expense or deferred-cost treatment and leave the policy open; V2 calculated only immediate expensing. Spec 15 and 26 provide the Custom method for other schedules. |
| 14 | There is no dashboard. Investment analysis covers one case at a time. | S5B-SCOPE excludes a dashboard. Spec 34 makes investment analysis optional. |
| 15 | The model is forecast only. The actuals and cutoff in spec 3 and T-014, and the generic other asset and liability accounts in spec 16, are not modelled. | V2 v1.5.4 had neither. The V3 mandate adopts the Stage 5B scope (S5B-SCOPE). |
| 16 | Session and hour-based variable overhead needs normal monthly drivers on the cost pool before it enters standard cost. | D-117 requires normal-capacity drivers for standard cost. |
| 17 | Each Base operating cost takes one replacement per scenario, and the replacement must have the same classification and recurrence. A mixed cost is entered as separate fixed and variable costs. | D-109 requires explicit overrides. V2 21 calculated only Fixed and Variable costs; spec 06 allows separately identified fixed and variable components. |
| 18 | Processing fees are expensed in the month of sale. Only their cash timing is configurable. | Spec 27C derives fees from sales and recognizes them once. |
| 19 | Shared fixed costs are allocated by revenue or left unallocated. With no revenue in the window they stay unallocated. | Spec 32 requires unallocated amounts to be explicit. V2 32 set allocated shared fixed cost to 0. |

## Operation

| # | Limitation | Supporting V2 behavior, spec or decision |
|---|---|---|
| 20 | Capacities are fixed and DATA rows for all scenarios share them. Raising a capacity requires a rebuild. | Spec 2.7 prefers preallocated rows with flagged exhaustion. The V3 mandate fixes capacities. |
| 21 | Dropdowns list inactive IDs so that history remains selectable. Available for New Selection and the validation rules distinguish them. | V3 mandate correction (b) on historical references. |
| 22 | A later month can show READY after an earlier failed month even though its opening balances carry forward. Overall readiness and the affected annual totals stay NOT READY. | V2 36 Monthly FS Readiness tested each month's own checks. The owner asked to keep per-month readiness as in V2. |
| 23 | Sheets are not protected. Overwriting a formula can go unnoticed unless a reconciliation catches it. | V2 v1.5.4 sheets were also unprotected. |
| 24 | 74 validation columns read another sheet directly. Each is listed below. | Spec 2.3 allows documented exceptions and places validation last. |
| 25 | Some green retrieval columns still include arithmetic that locates a row, combines failure flags, or finds the bounds of a fiscal year. | Spec 2.3 permits lookups and straightforward aggregation and keeps vertical statements in their financial hierarchy. |

## Validation columns that read other sheets

| Sheet | Column | Reads | Justification |
|---|---|---|---|
| Assumption Overrides | Validation | Assumptions, Category Master | Input checks that need another sheet: INVALID ASSUMPTION ID, INVALID SCENARIO. Keeping them in the Validation column leaves the DATA sheet free of helper columns. |
| Resolved Assumptions | Validation | Category Master | Checks that the scenario exists and compares each assumption's status with the build mode. Each row has its own rule, so one shared column cannot hold them. |
| Tax Rate Changes | Validation | Tax Treatment Master | Input checks that need another sheet: INVALID TARGET. Keeping them in the Validation column leaves the DATA sheet free of helper columns. |
| Supplier Master | Validation | Payment Terms Master | Input checks that need another sheet: INVALID PAYMENT TERMS ID. Keeping them in the Validation column leaves the DATA sheet free of helper columns. |
| Sales Channel Master | Validation | Payment Terms Master | Input checks that need another sheet: INVALID PAYMENT TERMS ID. Keeping them in the Validation column leaves the DATA sheet free of helper columns. |
| Customer Master | Validation | Sales Channel Master, Payment Terms Master | Input checks that need another sheet: INVALID CHANNEL ID, INVALID PAYMENT TERMS ID. Keeping them in the Validation column leaves the DATA sheet free of helper columns. |
| Ingredients Master | Validation | Supplier Master, Tax Treatment Master | Input checks that need another sheet: INVALID DEFAULT SUPPLIER ID, INVALID TAX TREATMENT ID. Keeping them in the Validation column leaves the DATA sheet free of helper columns. |
| Supplier Price Master | Validation | Ingredients Master, Supplier Master | Input checks that need another sheet: INVALID MATERIAL ID, INVALID SUPPLIER ID. Keeping them in the Validation column leaves the DATA sheet free of helper columns. |
| Recipe Version Register | Validation | Recipe Master | Input checks that need another sheet: INVALID RECIPE ID. Keeping them in the Validation column leaves the DATA sheet free of helper columns. |
| Recipe Composition | Validation | Recipe Version Register | Input checks that need another sheet: INVALID RECIPE VERSION ID. Keeping them in the Validation column leaves the DATA sheet free of helper columns. |
| Wage History | Validation | Labour Master | Input checks that need another sheet: INVALID LABOUR ROLE ID. Keeping them in the Validation column leaves the DATA sheet free of helper columns. |
| Standard Labour Activities | Validation | Labour Master | Input checks that need another sheet: INVALID LABOUR ROLE ID. Keeping them in the Validation column leaves the DATA sheet free of helper columns. |
| Recipe Labour Mapping | Validation | Recipe Master, Recipe Version Register, Standard Labour Activities | Input checks that need another sheet: INVALID RECIPE ID, INVALID RECIPE VERSION ID, INVALID STANDARD ACTIVITY ID. Keeping them in the Validation column leaves the DATA sheet free of helper columns. |
| Operating Cost Master | Validation | Cost Pool Master, Tax Treatment Master, Payment Terms Master | Input checks that need another sheet: INVALID COST POOL ID, INVALID PAYMENT TERMS ID, INVALID TAX TREATMENT ID. Keeping them in the Validation column leaves the DATA sheet free of helper columns. |
| Physical Product Master | Validation | Cost Pool Master, Recipe Master | Input checks that need another sheet: INVALID RECIPE ID, INVALID COST POOL ID. Keeping them in the Validation column leaves the DATA sheet free of helper columns. |
| Selling SKU Master | Validation | Tax Treatment Master | Input checks that need another sheet: INVALID DEFAULT TAX TREATMENT ID. Keeping them in the Validation column leaves the DATA sheet free of helper columns. |
| SKU Composition | Validation | Physical Product Master, Selling SKU Master | Input checks that need another sheet: INVALID SELLING SKU ID, INVALID PHYSICAL PRODUCT ID. Keeping them in the Validation column leaves the DATA sheet free of helper columns. |
| Channel Price Master | Validation | Sales Channel Master, Selling SKU Master, Tax Treatment Master | Input checks that need another sheet: INVALID SELLING SKU ID, INVALID CHANNEL ID, INVALID TAX TREATMENT ID. Keeping them in the Validation column leaves the DATA sheet free of helper columns. |
| Packaging Composition | Validation | Ingredients Master, Physical Product Master, Selling SKU Master | Input checks that need another sheet: INVALID PACKAGING MATERIAL ID, INVALID TARGET ID. Keeping them in the Validation column leaves the DATA sheet free of helper columns. |
| Supply Pool Master | Validation | Activity Master, Category Master | Input checks that need another sheet: INVALID ACTIVITY ID, INVALID SCENARIO. Keeping them in the Validation column leaves the DATA sheet free of helper columns. |
| Production Session Master | Validation | Cost Pool Master | Input checks that need another sheet: INVALID COST POOL ID. Keeping them in the Validation column leaves the DATA sheet free of helper columns. |
| Sales Plan | Validation | Activity Master, Sales Channel Master, Customer Master, Supply Pool Master, Selling SKU Master, Tax Treatment Master, Payment Terms Master | Input checks that need another sheet: INVALID SUPPLY POOL ID, INVALID ACTIVITY ID, INVALID CHANNEL ID, INVALID CUSTOMER ID, INVALID SELLING SKU ID, INVALID PAYMENT TERMS OVERRIDE ID, INVALID TAX TREATMENT OVERRIDE ID. Keeping them in the Validation column leaves the DATA sheet free of helper columns. |
| Production Plan | Validation | Activity Master, Supply Pool Master, Physical Product Master, Production Session Master | Input checks that need another sheet: INVALID SUPPLY POOL ID, INVALID ACTIVITY ID, INVALID PRODUCTION SESSION ID, INVALID PHYSICAL PRODUCT ID. Keeping them in the Validation column leaves the DATA sheet free of helper columns. |
| Shift Plan | Validation | Activity Master, Labour Master, Supply Pool Master, Physical Product Master, Production Session Master | Input checks that need another sheet: INVALID PRODUCTION SESSION ID, INVALID SUPPLY POOL ID, INVALID ACTIVITY ID, INVALID PHYSICAL PRODUCT ID, INVALID LABOUR ROLE ID. Keeping them in the Validation column leaves the DATA sheet free of helper columns. |
| Purchase Plan | Validation | Ingredients Master, Supplier Master, Tax Treatment Master, Payment Terms Master | Input checks that need another sheet: INVALID MATERIAL ID, INVALID SUPPLIER ID, INVALID PAYMENT TERMS OVERRIDE ID, INVALID TAX TREATMENT OVERRIDE ID. Keeping them in the Validation column leaves the DATA sheet free of helper columns. |
| Material Disposal Plan | Validation | Ingredients Master | Input checks that need another sheet: INVALID MATERIAL ID. Keeping them in the Validation column leaves the DATA sheet free of helper columns. |
| OPEX Plan | Validation | Activity Master, Sales Channel Master, Operating Cost Master, Tax Treatment Master, Payment Terms Master | Input checks that need another sheet: INVALID OPERATING COST ID, INVALID ACTIVITY ID, INVALID CHANNEL ID, INVALID PAYMENT TERMS OVERRIDE ID, INVALID TAX TREATMENT OVERRIDE ID. Keeping them in the Validation column leaves the DATA sheet free of helper columns. |
| CAPEX Plan | Validation | Cost Pool Master, Tax Treatment Master, Payment Terms Master | Input checks that need another sheet: INVALID PAYMENT TERMS ID, INVALID TAX TREATMENT ID, INVALID COST POOL ID. Keeping them in the Validation column leaves the DATA sheet free of helper columns. |
| Loan Schedule | Validation | Loan Terms | Input checks that need another sheet: INVALID LOAN ID. Keeping them in the Validation column leaves the DATA sheet free of helper columns. |
| Opening Inventory | Validation | Category Master, Ingredients Master | Input checks that need another sheet: INVALID MATERIAL ID, INVALID SCENARIO. Keeping them in the Validation column leaves the DATA sheet free of helper columns. |
| Opening Balance Overrides | Validation | Category Master, Opening Balances | Input checks that need another sheet: INVALID ACCOUNT ID, INVALID SCENARIO, ACCOUNT IS DERIVED. Keeping them in the Validation column leaves the DATA sheet free of helper columns. |
| Tax Rate Change Calc | Validation | Tax Rate Changes | Status checks that need another sheet: INVALID INPUT. The column returns only a status. |
| Price Applicability Calc | Validation | Supplier Price Master | Status checks that need another sheet: INVALID INPUT. The column returns only a status. |
| Material Unit Cost | Validation | Ingredients Master | Status checks that need another sheet: INVALID INPUT, NO APPLICABLE PRICE. The column returns only a status. |
| Wage Applicability Calc | Validation | Wage History | Status checks that need another sheet: INVALID INPUT. The column returns only a status. |
| Standard Labour Calc | Validation | Recipe Labour Mapping, Recipe Version Register, Standard Labour Activities | Status checks that need another sheet: INVALID INPUT, INACTIVE ACTIVITY, VERSION OF ANOTHER RECIPE. The column returns only a status. |
| Recipe Version Calc | Validation | Recipe Version Register | Status checks that need another sheet: INVALID INPUT. The column returns only a status. |
| Recipe Line Calc | Validation | Component Cost Calc | Status checks that need another sheet: INVALID COMPONENT. The column returns only a status. |
| Component Cost Calc | Validation | Recipe Version Calc | Status checks that need another sheet: INVALID INPUT. The column returns only a status. |
| Recipe Unit Cost | Validation | Recipe Version Calc | Status checks that need another sheet: INVALID INPUT. The column returns only a status. |
| Operating Cost Calc | Validation | Cost Pool Master, Operating Cost Master, Tax Treatment Master | Status checks that need another sheet: INVALID INPUT, INVALID COST POOL, INVALID TAX TREATMENT, REPLACEMENT MISMATCH. The column returns only a status. |
| Standard Overhead Rates | Validation | Cost Pool Master | Status checks that need another sheet: INVALID INPUT. The column returns only a status. |
| Packaging Line Calc | Validation | Material Unit Cost, Packaging Composition | Status checks that need another sheet: INVALID INPUT, NOT A PACKAGING MATERIAL. The column returns only a status. |
| Standard UPC | Validation | Physical Product Master, Recipe Unit Cost, Standard Overhead Rates | Status checks that need another sheet: INVALID INPUT, NO APPLICABLE RECIPE, INVALID RECIPE COST, UNIT MISMATCH, PACKAGING SETUP MISMATCH, MISSING NORMAL DRIVER. The column returns only a status. |
| SKU Composition Calc | Validation | SKU Composition, Standard UPC | Status checks that need another sheet: INVALID INPUT, INVALID PRODUCT COST. The column returns only a status. |
| Standard SKU Cost | Validation | Selling SKU Master | Status checks that need another sheet: INVALID INPUT, NO COMPOSITION, PACKAGING SETUP MISMATCH. The column returns only a status. |
| Channel Price Calc | Validation | Channel Price Master | Status checks that need another sheet: INVALID INPUT. The column returns only a status. |
| Revenue Calc | Validation | Resolved Assumptions, Packaging Line Calc, Supply Pool Master, Sales Plan, Selling SKU Master, Standard SKU Cost, Tax Treatment Master, Payment Terms Master | Status checks that need another sheet: INVALID INPUT, OUTSIDE HORIZON, DATE OUTSIDE MONTH, ADVANCE TERMS NOT FOR SALES, POOL OF ANOTHER SCENARIO, INACTIVE SUPPLY POOL, NO COMPOSITION, PACKAGING SETUP MISMATCH, INACTIVE TAX TREATMENT, MISSING ORDER COUNT. The column returns only a status. |
| Production Calc | Validation | Resolved Assumptions, Supply Pool Master, Physical Product Master, Production Plan, Recipe Unit Cost, Recipe Version Calc, Production Session Master, Standard UPC | Status checks that need another sheet: INVALID INPUT, OUTSIDE HORIZON, DATE OUTSIDE MONTH, POOL OF ANOTHER SCENARIO, INACTIVE SUPPLY POOL, RECIPE DEACTIVATED, UNIT MISMATCH, SESSION MONTH MISMATCH, PACKAGING SETUP MISMATCH. The column returns only a status. |
| Product Quantity Calc | Validation | Resolved Assumptions | Status checks that need another sheet: OUTSIDE HORIZON. The column returns only a status. |
| Purchase Calc | Validation | Resolved Assumptions, Purchase Plan, Tax Treatment Master, Payment Terms Master | Status checks that need another sheet: INVALID INPUT, OUTSIDE HORIZON, INVALID TAX TREATMENT, ADVANCE TERMS NOT FOR PURCHASES, DATE OUTSIDE MONTH. The column returns only a status. |
| Material Disposal Calc | Validation | Resolved Assumptions, Material Disposal Plan | Status checks that need another sheet: INVALID INPUT, OUTSIDE HORIZON. The column returns only a status. |
| Material Requirements | Failure Flag | Material Unit Cost, Recipe Composition, Recipe Line Calc, Recipe Version Calc | Single failure flag on a long entity x month sheet. It combines upstream flags and validity limits and returns only 0 or 1. |
| Packaging Requirements | Failure Flag | Packaging Composition, Packaging Line Calc | Single failure flag on a long entity x month sheet. It combines upstream flags and validity limits and returns only 0 or 1. |
| Opening Inventory Calc | Validation | Resolved Assumptions, Opening Inventory | Status checks that need another sheet: INVALID INPUT, AS-OF IS NOT FORECAST START. The column returns only a status. |
| Payroll Calc | Validation | Resolved Assumptions, Shift Plan | Status checks that need another sheet: INVALID INPUT, OUTSIDE HORIZON, DATE OUTSIDE MONTH. The column returns only a status. |
| Asset Calc | Validation | CAPEX Plan, Resolved Assumptions, Tax Treatment Master, Payment Terms Master | Status checks that need another sheet: INVALID INPUT, DATE OUTSIDE MONTH, INVALID TAX TREATMENT, ADVANCE TERMS NOT FOR CAPEX, OUTSIDE HORIZON. The column returns only a status. |
| Forecast UPC | Validation | Product Quantity Calc | Status checks that need another sheet: INVALID INPUT. The column returns only a status. |
| Product COGS Calc | Validation | Forecast UPC | Status checks that need another sheet: INVALID INPUT. The column returns only a status. |
| Sales COGS Calc | Validation | Sales Quantity Expansion | Status checks that need another sheet: INVALID INPUT. The column returns only a status. |
| OPEX Calc | Validation | Resolved Assumptions, Operating Cost Calc, OPEX Plan, Tax Treatment Master | Status checks that need another sheet: INVALID INPUT, OUTSIDE HORIZON, DATE OUTSIDE MONTH, INVALID TAX TREATMENT, OVERHEAD NOT ALLOWED, NOT A RECURRING COST. The column returns only a status. |
| Write-off Calc | Validation | Resolved Assumptions, Receivable Write-offs | Status checks that need another sheet: INVALID INPUT, OUTSIDE HORIZON. The column returns only a status. |
| Loan Calc | Validation | Resolved Assumptions, Loan Terms | Status checks that need another sheet: INVALID INPUT, OUTSIDE HORIZON. The column returns only a status. |
| Loan Schedule Calc | Validation | Loan Calc, Loan Schedule | Status checks that need another sheet: INVALID INPUT, REPAYMENT BEFORE DRAWDOWN. The column returns only a status. |
| Owner Financing Calc | Validation | Resolved Assumptions, Owner Financing | Status checks that need another sheet: INVALID INPUT, OUTSIDE HORIZON. The column returns only a status. |
| Opening Invoice Calc | Validation | Opening Invoices | Status checks that need another sheet: INVALID INPUT. The column returns only a status. |
| Opening Balance Calc | Validation | Opening Balances | Status checks that need another sheet: MISSING STATUS, NEGATIVE AMOUNT. The column returns only a status. |
| Tax Adjustment Calc | Validation | Resolved Assumptions, Income Tax Adjustments | Status checks that need another sheet: INVALID INPUT, OUTSIDE HORIZON. The column returns only a status. |
| Investment Cash Flow Calc | Validation | Resolved Assumptions, Investment Cash Flows | Status checks that need another sheet: INVALID INPUT, OUTSIDE HORIZON. The column returns only a status. |
| Monthly Readiness | Month Status | Resolved Assumptions | Shows N/A for months after the horizon. The status is a label; outputs read the local readiness flags. |
| Company Profitability | Status | Resolved Assumptions, Monthly Readiness | Labels the row with the readiness gate. Nothing is calculated from this label. |
| SKU Profitability | Status | Monthly Readiness | Labels the row with the readiness gate. Nothing is calculated from this label. |
| Channel Profitability | Status | Monthly Readiness | Labels the row with the readiness gate. Nothing is calculated from this label. |
| Activity Profitability | Status | Monthly Readiness | Labels the row with the readiness gate. Nothing is calculated from this label. |
