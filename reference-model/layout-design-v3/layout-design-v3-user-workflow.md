# Atelier Mochi Layout Prototype v3 - User Workflow

Work top to bottom through the sheets. Blue cells are yours; green and black cells calculate. Start at **Start Here**, use **Navigation** to jump to any sheet, and the `<< Back to Navigation` link in cell B4 of every sheet to return.

| Step | Sheet | What you do | Dropdowns used | Retrieved automatically (green) | Result or check |
|---|---|---|---|---|---|
| 1 | Assumptions | Set scenario, as-of date, forecast start month and reporting month. | Scenario, month | - | List Months updates |
| 2 | Supplier Master | Register suppliers once. | Status | - | Pick-list label |
| 3 | Ingredients Master | One row per material: name, ID, type, purchase unit, base unit, conversion, usable yield, default supplier. | Type, units, supplier, status | Supplier ID | Validation column |
| 4 | Supplier Price Master | One row per effective-dated price record. Leave price BLANK if unknown; enter 0 only if confirmed free. | Material, supplier, scenario, status | Material ID, supplier ID, purchase unit | Validation column |
| 5 | Price Applicability Calc | No entry. Flags the applicable price record. | - | Everything from Supplier Price Master | Applicable flag |
| 6 | Material Unit Cost | No entry. Price status and cost chain purchase unit > base unit > usable base unit. | - | All | OK / CONFIRMED ZERO / MISSING PRICE / NO PRICE RECORD / AMBIGUOUS PRICE |
| 7 | Recipe Register | One row per recipe: name, ID, type, batch output, unit, version, dates. | Type, unit, scenario, status | - | Validation |
| 8 | Recipe Composition | One row per input: choose parent recipe, then ingredient or component recipe, quantity and unit. | Parent, input, unit, status | IDs, input type, base unit, conversion factor | Validation |
| 9 | Recipe Line Cost | No entry. Costs every composition line. | - | All | Validation |
| 10 | Recipe Unit Cost | No entry. Cost per batch and per output unit. | - | All | Validation per recipe |
| 11 | Physical Product Master | One row per physical product linked to a finished recipe, with standard yield. | Recipe, policies, status | Recipe ID, unit | Validation |
| 12 | Selling SKU Master | One row per selling SKU. | SKU type, selling unit, status | Physical units per selling unit | Validation |
| 13 | SKU Composition | Contents of each SKU (four-piece box = 2 strawberry + 2 matcha). | SKU, product, status | SKU ID, product ID, unit | Validation |
| 14 | Packaging Composition | Packaging by stage: production-stage on products, sale-stage on SKUs. | Applies-to, material, unit, stage, driver | IDs | Validation |
| 15 | Sales Channel Master | Register channels. | Status | - | - |
| 16 | Activity Master | Register events and activities. | Type, dates, status | - | - |
| 17 | Supply Pool Master | One pool per selling day for multi-day events; one labelled monthly pool otherwise. | Event, granularity | Activity ID | - |
| 18 | Labour Master | ASSUMPTION: labour roles and wages. | - | - | - |
| 19 | Monthly Production Drivers | ASSUMPTION: planned paid hours, fixed overhead pool, normal capacity per month. | Month, scenario, role | Wage | - |
| 20 | Standard Product Drivers | ASSUMPTION: standard labour hours and variable overhead per gross unit. | Product | Product ID | - |
| 21 | Production Plan | Gross production and abnormal loss by month, event, product. | Month, event, pool, product | Activity / pool / product IDs, operational key | Validation |
| 22 | Sales Plan | Month, event, channel, SKU, requested and approved quantity. | Month, event, channel, SKU, pool | All IDs, unit, pool used | Validation per row |
| 23 | Monthly Production Quantity | No entry. Reporting-month gross, abnormal loss, labour-hour base. | - | All | - |
| 24 | Monthly Cost Pools | No entry. Payroll, absorption base, absorbed and unabsorbed fixed overhead. | - | All | Validation |
| 25 | Standard UPC | No entry. One row per product. | - | All | Validation |
| 26 | Forecast UPC | No entry. One row per product for the reporting month. | - | All | Validation |
| 27 | Packaging Cost Calc | No entry. Packaging line costing with unit conversion. | - | All | Validation |
| 28 | Sellable Unit Cost | No entry. Standard and forecast sellable UPC. | - | All | Validation |
| 29 | Sales Quantity Expansion | No entry. Approved SKU quantity x SKU composition. | - | All | - |
| 30 | Product Quantity Calc | No entry. Quantity reconciliation per product. | - | All | Shortage flag |
| 31 | Product COGS Calc | No entry. Sold, disposal and abnormal-loss costs per product. | - | All | Validation |
| 32 | Sale Packaging Calc | No entry. Sale-stage packaging per SKU. | - | All | Validation |
| 33 | COGS Summary | No entry. Company-level reconciliation for the reporting month. | - | All | Company check = OK |

## Why this is easier than v2

- Every sheet answers one question and has one table; there is nothing below or beside it to scroll to.
- Controls are on one sheet (Assumptions); changing the reporting month or scenario recalculates every calculation sheet.
- Calculation sheets repeat the key of their master, so a reviewer can read one row across, left to right, from retrieved inputs to the result.
- Validation columns on data sheets and calculation sheets report problems at the row where they occur; COGS Summary reports readiness for the month.

## Not in this prototype

Daily pool feasibility, tax, payroll detail, V2 migration and any new accounting function are out of scope. Data are DEMO values; yellow cells are illustrative assumptions.
