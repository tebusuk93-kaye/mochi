# Business Owner Input Guide

Use the Production workbook for your own plan. The DEMO workbook is an example with invented figures.

## Getting started

Open the workbook in a spreadsheet application that recalculates formulas. The files are delivered without stored results, so a preview tool may show zeros. Production starts as NOT READY and stays that way until the required inputs are complete.

1. Set the forecast period and global assumptions (`Assumptions`)
2. Enter payment terms (`Payment Terms Master`)
3. Enter tax treatments (`Tax Treatment Master`)
4. Add suppliers (`Supplier Master`)
5. Add sales channels (`Sales Channel Master`)
6. Add customers (`Customer Master`)
7. Register materials (`Ingredients Master`)
8. Enter supplier prices (`Supplier Price Master`)
9. Create recipes (`Recipe Master`)
10. Add recipe versions (`Recipe Version Register`)
11. Enter recipe inputs (`Recipe Composition`)
12. Add labour roles (`Labour Master`)
13. Enter wages (`Wage History`)
14. Define cost pools (`Cost Pool Master`)
15. Enter overhead and operating costs (`Operating Cost Master`)
16. Define physical products (`Physical Product Master`)
17. Define selling SKUs (`Selling SKU Master`)
18. Fill in SKU contents (`SKU Composition`)
19. Set selling prices (`Channel Price Master`)
20. Add packaging (`Packaging Composition`)
21. Add activities (`Activity Master`)
22. Add supply pools (`Supply Pool Master`)
23. Add production sessions (`Production Session Master`)
24. Register operational keys (`Operational Keys`)
25. Plan sales (`Sales Plan`)
26. Plan production (`Production Plan`)
27. Plan shifts (`Shift Plan`)
28. Plan purchases (`Purchase Plan`)
29. Enter opening balances (`Opening Balances`)
30. Review checks (`Model Checks`)
31. Read the income statement (`P&L Monthly`)
32. Read the cash flow (`Cash Flow Monthly`)
33. Read the balance sheet (`Balance Sheet Monthly`)

## How the model works

- **Colours.** Blue text is an input. Green text is retrieved from another sheet. Black text is calculated on the same sheet.
- **IDs and names.** Every record has a permanent ID. Names are labels and can be changed at any time without breaking links.
- **Missing and zero.** A blank required input is missing and blocks the outputs. Enter 0 only when zero is the confirmed value.
- **Adding records.** Type into any empty row of a DATA sheet. Calculation sheets fill in automatically up to their capacity.
- **Removing records.** Set Status to Inactive or clear the row's inputs. Do not delete rows or columns.
- **Deactivating a master.** Set Status to Inactive and enter the first month it may no longer be used in Inactive From. Earlier months stay valid. Later use is rejected.
- **Scenarios.** Choose the Active Scenario on Assumptions. For each plan, rows tagged with that scenario replace all Base rows; with no such rows the plan inherits Base. Prices, wages and recipe versions override one record at a time.
- **Effective dates.** Prices, wages and recipe versions apply by month. Leave Effective To blank for an open end. Overlapping records for the same item and scenario are rejected.
- **Operational keys.** Add one Operational Key for every month, supply pool and product that has sales or production.
- **Shared shifts.** Give a shift a Production Session ID and leave the product blank to share its cost across that session's products in proportion to gross output.
- **Products and SKUs.** A physical product is made. A selling SKU is sold and contains up to four physical products.
- **Standard and forecast cost.** Standard cost uses list prices, standard labour and normal capacity. Forecast cost uses actual planned purchases, shifts and volumes.
- **Shortages.** If approved sales exceed supply in a pool, or materials run short, outputs show NOT READY. Adjust the plan; the model never cuts sales or invents purchases.
- **Troubleshooting.** Open Model Checks, follow the link on a failed check and filter its Validation column.
- **Capacity.** Each sheet has a fixed number of rows. Entries below the last row are detected and block the outputs.
- **Limits.** This is a management forecast. Tax, financing and accounting treatments need review by an accountant before external use.

## Assumptions

Enter a value and set its Status to CONFIRMED or ESTIMATED. TBD blocks the outputs. ESTIMATED raises a warning.

| Assumption | What to enter |
|---|---|
| Reporting Currency | Prefilled: CAD |
| Active Scenario | Prefilled: Base |
| Data Classification | Prefilled: FORECAST |
| Inventory Costing Method | Prefilled: Periodic Weighted Average |
| Default Employer Burden | Required |
| Default Production Yield | Required |
| Standard Cost As-Of Date | Required |
| Income Tax Treatment of Entity | Required |
| Income Tax Rate | Required |
| Sales Tax Remittance Lag Months | Required |
| Income Tax Payment Lag Months | Required |
| Default Price Tax Basis | Required |
| Minimum Desired Cash | Required |
| Forecast Start Month | Required |
| Forecast Horizon Months | Prefilled: 36 |
| Fiscal Year End Month | Required |
| Profitability Analysis From Month (blank = start) | Optional |
| Profitability Analysis To Month (blank = end) | Optional |

## Practical notes

- **Opening balances.** Enter every account, using 0 where there is none. Assets must equal liabilities plus equity. For receivables, payables and taxes, give the forecast month number in which they settle. Inventory, existing assets and existing debt come from their own sheets.
- **Units.** Units with the same base convert automatically, such as kg to g. When you buy by the bag or case, fill in Base Units per Package.
- **New recipe version.** End the old version in the prior month, then add the new version and its lines. Dates apply to whole months.
- **Packaging.** Choose Configured when packaging lines exist and None confirmed when there are none.
- **Overhead.** Give each overhead pool a normal monthly capacity. Use a No overhead pool for products that carry none. Fixed overhead continues in months without production until its end date.
- **Existing assets.** Enter the remaining useful life and the depreciation already taken.
- **Loans.** The term includes grace months. For Custom loans, list repayments that add up to the principal.
- **Order-based fees and packaging.** Enter Order Count on the sales line.
- **Shortening the forecast.** Deactivate plan rows that fall outside the new period.
- **Categories.** Keep each category together on Category Master. Keep the name Base.
- **Sorting.** You may sort DATA sheets other than Assumptions, Opening Balances and Category Master. Do not sort calculation or output sheets.
- **Profitability period.** Set the analysis months on Assumptions.
