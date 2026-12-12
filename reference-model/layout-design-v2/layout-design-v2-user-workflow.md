# Atelier Mochi - End-to-end User Workflow (Layout Prototype v2)

Companion to `Atelier_Mochi_Layout_Prototype_v2.xlsx` (sheet **Start Here** carries the same workflow table). Supersedes `layout-design-v1-user-workflow.md`.

Chain: **material -> recipe -> physical product -> four-piece SKU -> event -> production -> sales -> UPC -> COGS** (shift plan, P&L, cash flow, balance sheet stay in the V2 engine and are not part of this prototype).

## Layout rules used on every sheet

- **Entities are rows; columns are attributes or sequential calculation steps.** Different calculation purposes are separate, vertically stacked tables on the sheet. Only financial statements (not in this prototype) run periods horizontally.
- Each table: title, group row (merged, outside the table), unit row (outside the table), one native Excel Table header row, data rows.
- Colour: **blue** typed/selected input, **green** pure retrieval/lookup, **black** local arithmetic, **yellow fill** = illustrative ASSUMPTION.
- Dropdowns are real Excel Data Validation lists. Pick `Name [ID]`; IDs, units and types are retrieved automatically.

## Steps

| # | Sheet | What you do | Dropdowns | Retrieved automatically (green) | Result / check |
|---|---|---|---|---|---|
| 1 | Start Here | Choose scenario, as-of date, forecast start month and reporting month. | Scenario, month | - | Month lists on Lists update |
| 2 | Ingredients Master | **Table A**: one row per material - name, ID, type, purchase unit, base unit, base units per purchase unit, usable yield, default supplier. **Table B**: effective-dated supplier price records. Leave price **blank = missing**; enter **0 only for a confirmed zero price**. | Type, units, supplier, material, scenario, status | Supplier ID, material ID, purchase unit | Validation column |
| 3 | Material Unit Cost | No entry. Table A flags which price record applies (date, scenario, active, supplier). Table B shows price status and the cost chain purchase unit -> base unit -> usable base unit. | - | All | `OK`, `CONFIRMED ZERO`, `MISSING PRICE`, `NO PRICE RECORD`, `AMBIGUOUS PRICE` |
| 4 | Recipe Register | One row per recipe: name, ID, type (Component or Finished Product), batch output quantity and unit, version, dates. | Type, unit, scenario, status | Pick-list label | Validation |
| 5 | Recipe Composition | One row per input: choose the **parent recipe**, then the **ingredient or component recipe**, then quantity and unit. | Parent recipe, input, unit, status | Parent ID, input ID, input type, base/output unit, unit dimension and factor, conversion factor, quantity in base unit | Validation; Recipe Cost totals |
| 6 | Recipe Cost | No entry. Line costing, then recipe cost per batch and per output unit (one component nesting level). | - | All | Validation per recipe |
| 7 | Product and SKU Master | **A** physical products (one finished recipe each, standard yield). **B** selling SKUs. **C** SKU composition (four-piece box = 2 strawberry + 2 matcha). **D** packaging composition (production-stage on products, sale-stage on SKUs). | Recipe, SKU, product, packaging material, stage, driver | Recipe ID, SKU/product IDs, units | Physical units per selling unit; validation |
| 8 | Trading and Events Master | Suppliers, channels, events/activities, supply pools (one pool per selling day for multi-day events). | Event, status | Activity ID | - |
| 9 | Cost Drivers | **ILLUSTRATIVE ASSUMPTIONS** standing in for Labour / Shift Plan / Operating Costs: wage, planned paid hours, fixed overhead pool, normal capacity, per-product labour hours and variable overhead. | Role, month, product | Wage, product ID | - |
| 10 | Production Plan | Month, event, (pool if ambiguous), product, gross production, abnormal loss. | Month, event, pool, product | Activity/pool/product IDs, **derived operational key** | Validation |
| 11 | Sales Plan | Human-readable first: month, event, channel, SKU, **requested** and **approved** quantity. | Month, event, channel, SKU, pool | All IDs, selling unit, pool used, pool name | Validation per row |
| 12 | Unit Production Cost | No entry. **A** standard gross UPC, **B** forecast gross UPC, **C** sellable-unit cost (standard and forecast), **D** packaging line costing. One row per physical product. | - | All | Validation per product |
| 13 | COGS | No entry. **0** SKU composition expansion, **1** product quantity reconciliation, **2** product-level sold and disposal costs, **3** SKU-level sale-stage packaging, **4** company-level reconciliation. | - | UPC per product, plans | Company check = `OK` |

## Requested vs approved (Sales Plan)

- **Requested selling quantity** = what customers/channels ask for (demand).
- **Approved forecast selling quantity** = what management commits to fulfil; this drives production feasibility and COGS. A custom validation and a Validation column prevent approved > requested.

## Supply pool behaviour

If the chosen event has exactly one pool, the pool ID is retrieved automatically. If the event has several pools (multi-day market), the row shows `SELECT POOL` until a pool belonging to that event is chosen from the dropdown; picking a pool from another event shows `POOL NOT IN EVENT`.

## Missing price vs zero price

Blank price -> `MISSING PRICE` -> cost chain `INVALID` -> any recipe using it `INVALID` -> product UPC `INVALID` -> COGS `NOT READY`. An explicit `0` shows `CONFIRMED ZERO` and costs 0.

## Out of scope for this prototype

Capacity or accounting-policy changes, new financial functionality, daily pool feasibility, migration of the 41-sheet V2 model. The prototype validates the **layout and workflow** only.
