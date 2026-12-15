# Atelier Mochi - ID Dictionary (Layout Prototype v2)

Companion to `Atelier_Mochi_Layout_Prototype_v2.xlsx` (sheet **ID Dictionary** carries the same table as a native Excel Table).
Supersedes `layout-design-v1-id-dictionary.md`. Existing V2-model stable IDs are preserved; the prototype uses illustrative numbering only.

## Principles

1. **Name + ID everywhere.** Every dropdown shows `Name [ID]`. The ID after the bracket is the stable key; names may change, IDs never do.
2. **Assigned IDs are typed once, in the owning master table.** Everything else *selects* a name and the ID is *retrieved* (green).
3. **Derived IDs are never typed.** Operational key, month key, validation flags are formulas.
4. **IDs are never reused** and never encode attributes that can change (price, supplier, size).

## Entity IDs (assigned by the user in one owning table)

| Entity | Prefix | Example | Owning table (sheet) | When created | User action | Used downstream by |
|---|---|---|---|---|---|---|
| Material (ingredient / packaging / consumable) | `MAT-` | MAT-001 Glutinous rice flour | Table A Materials (Ingredients Master) | At material registration, before prices or recipes | Assign | Price records, recipe lines, packaging composition, Material Unit Cost |
| Supplier price record | `PRC-` | PRC-001, PRC-001-OLD | Table B Price records (Ingredients Master) | Each time a price / supplier / effective period is agreed | Assign; select material + supplier | Material Unit Cost applicability |
| Supplier | `SUP-` | SUP-001 | Table A Suppliers (Trading and Events Master) | Before first purchase | Assign | Materials default supplier; price records |
| Recipe (component or finished) | `RCP-` | RCP-001 Mochi skin; RCP-003 Strawberry daifuku | Recipe Register | When a recipe is defined; new version keeps ID | Assign | Recipe Composition, products, Recipe Cost |
| Recipe line | `RL-` | RL-006 | Recipe Composition | When an input is added | Assign; select parent + input | Recipe Cost |
| Physical product | `PRD-` | PRD-001 Strawberry daifuku | Table A Physical products (Product and SKU Master) | When a product is made | Assign; select finished recipe | Production Plan, UPC, COGS, SKU + packaging composition |
| Selling SKU | `SKU-` | SKU-003 Four-piece daifuku box | Table B Selling SKUs (Product and SKU Master) | When customers can buy it | Assign | Sales Plan, SKU composition, sale-stage packaging, COGS |
| SKU composition line | `CMP-` | CMP-003 (2 x PRD-001 in SKU-003) | Table C SKU composition | When SKU contents are defined | Assign; select SKU + product | COGS Table 0 (no hardcoded multiplier) |
| Packaging composition line | `PKG-` | PKG-004 gift box per SKU-003 | Table D Packaging composition | When packaging is specified | Assign; select applies-to + material | UPC Table D, sellable-unit cost, COGS Table 3 |
| Sales channel | `CH-` | CH-RETAIL | Table B Channels (Trading and Events Master) | Before sales in that channel | Assign | Sales Plan |
| Event / activity | `ACT-` | ACT-001 Opening weekend pop-up | Table C Activities | When an event or standing activity is planned | Assign | Sales Plan, Production Plan, supply pools |
| Supply pool | `POOL-` | POOL-002 Market - Day 1 | Table D Supply pools | One per selling day, or one labelled monthly approximation | Assign; select event | Sales + Production Plan pool matching |
| Labour role | `LAB-` | LAB-001 Production baker | Cost Drivers Table A | When a wage class exists | Assign | Monthly pools |
| Sales plan line | `SP-` | SP-001 | Sales Plan | Each planned sale line | Assign; select month, event, channel, SKU | COGS Tables 0, 3 |
| Production plan line | `PP-` | PP-001 | Production Plan | Each planned production run | Assign; select month, event, product | UPC forecast, COGS Table 1 |

## The four easily confused operational concepts

| Concept | What it is | ID / key | Where | Typed or derived |
|---|---|---|---|---|
| **Supply Pool** | Physical inventory that can be sold on one day / event (non-storable daifuku: one pool per day). A monthly pool is a labelled approximation. | `POOL-nnn` | Trading and Events Master, Table D | Typed once; **auto-retrieved** into Sales/Production Plan when the event has exactly one pool, otherwise chosen from a dropdown restricted to that event's pools |
| **Cost Pool** | Overhead cost accumulated for allocation (V2: `04_Products`/`21_OH Calc`). | V2 cost-pool IDs (not instantiated) | Prototype stand-in: Cost Drivers Table B "Fixed manufacturing overhead pool" | Prototype: illustrative ASSUMPTION |
| **Production Session** | A scheduled labour session producing quantity (V2 `11_Shift Plan`). | V2 session IDs (not instantiated) | Prototype stand-in: Cost Drivers Table B "Planned paid production hours" | Prototype: illustrative ASSUMPTION |
| **Operational Key** | Join key that connects production, sales and COGS rows. | `scenario|YYYY-MM|POOL-nnn|PRD-nnn` e.g. `Base|2026-01|POOL-001|PRD-001` | Production Plan (derived column) | **Derived**, never typed; changes only if an underlying stable ID changes |

## Derived keys and flags (never typed)

| Item | Form | Where |
|---|---|---|
| Month key | first day of month (`DATE(YEAR,MONTH,1)`) | Start Here C9; Sales / Production Plan "Month key" |
| Month-scenario key | `Base|2026-01` | Unit Production Cost month drivers; Cost Drivers Table B |
| Selected / used pool ID | `POOL-nnn` / `SELECT POOL` / `POOL NOT IN EVENT` / `NO POOL FOR EVENT` | Sales Plan, Production Plan |
| Pick-list label | `Name [ID]` | "Pick-list label" column of each master table |
| Validation flag | `OK`, `DUPLICATE ID`, `REFERENCE NOT FOUND`, `MISSING PRICE`, `INVALID`, `SHORTAGE...`, `APPROVED > REQUESTED` ... | Every table's Validation column |
| Price status | `OK`, `CONFIRMED ZERO`, `MISSING PRICE`, `NO PRICE RECORD`, `AMBIGUOUS PRICE` | Material Unit Cost Table B |

## Fixed vocabularies (Lists sheet)

Scenario (Base / Downside / Upside), Active status, Material type, Recipe type (Component / Finished Product), Production method, Inventory policy, SKU type, Selling unit, Packaging stage (Production / Sale), Applies-to type (Physical Product / Selling SKU), Consumption driver, Data status, Pool granularity, Activity type, Units (g, kg, ml, L, piece, cup + purchase packs box, pack, case, tin, bag, sleeve).

## Preservation note

The 41-sheet V2 model keeps its existing stable IDs (e.g. `MAT-GF`, `SKU-STR`). Nothing in this prototype renames them. Prototype IDs (`MAT-001`...) exist only so the layout is demonstrable and would be mapped, not replaced, in any later migration (out of scope here).
