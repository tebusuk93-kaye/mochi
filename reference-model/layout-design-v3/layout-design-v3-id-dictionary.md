# Atelier Mochi Layout Prototype v3 - ID Dictionary

Same ID families as v2; owning sheets, formulas and dropdown sources updated for the one-table-per-sheet layout. The workbook sheet **ID Dictionary** carries the same table.

| Entity | ID prefix | Examples | Owning sheet | When created | User action | Downstream use | Uniqueness and stability |
|---|---|---|---|---|---|---|---|
| Material (ingredient, packaging, consumable) | MAT- | MAT-001 Glutinous rice flour | Ingredients Master | At material registration, before prices or recipes | User ASSIGNS | Supplier Price Master, Recipe Composition, Packaging Composition, Material Unit Cost | Unique; never reused; name may change |
| Supplier price record | PRC- | PRC-001, PRC-001-OLD | Supplier Price Master | Each time a price / supplier / effective period is agreed | User ASSIGNS; SELECTS material and supplier | Price Applicability Calc, Material Unit Cost | Unique; one applicable record per material / scenario / date |
| Supplier | SUP- | SUP-001 | Supplier Master | Before first purchase | User ASSIGNS | Ingredients Master default supplier, Supplier Price Master | Unique; stable |
| Recipe (component or finished) | RCP- | RCP-001 Mochi skin; RCP-003 Strawberry daifuku | Recipe Register | When a recipe is defined; a new version keeps the ID | User ASSIGNS | Recipe Composition, Physical Product Master, Recipe Unit Cost | Unique; version and effective dates distinguish revisions |
| Recipe line | RL- | RL-006 | Recipe Composition | When an input is added to a recipe | User ASSIGNS; SELECTS parent and input | Recipe Line Cost | Unique within workbook |
| Physical product | PRD- | PRD-001 Strawberry daifuku | Physical Product Master | When a product is made | User ASSIGNS; SELECTS finished recipe | Production Plan, UPC sheets, COGS sheets, SKU and Packaging Composition | Unique; one finished recipe per product |
| Selling SKU | SKU- | SKU-003 Four-piece daifuku box | Selling SKU Master | When customers can buy it | User ASSIGNS | Sales Plan, SKU Composition, Packaging Composition, COGS sheets | Unique; physical product and SKU are different things |
| SKU composition line | CMP- | CMP-003 (2 x PRD-001 in SKU-003) | SKU Composition | When a SKU's contents are defined | User ASSIGNS; SELECTS SKU and product | Sales Quantity Expansion (no hardcoded multiplier) | Unique |
| Packaging composition line | PKG- | PKG-001 wrapper per PRD-001 | Packaging Composition | When packaging is specified | User ASSIGNS; SELECTS applies-to and material | Packaging Cost Calc, Sellable Unit Cost, Sale Packaging Calc | Unique; stage must match applies-to type |
| Sales channel | CH- | CH-RETAIL | Sales Channel Master | Before sales in that channel | User ASSIGNS | Sales Plan | Unique; stable |
| Event or activity | ACT- | ACT-001 Opening weekend pop-up | Activity Master | When an event or standing activity is planned | User ASSIGNS | Sales Plan, Production Plan, Supply Pool Master | Unique; stable |
| Supply pool | POOL- | POOL-002 Market - Day 1 | Supply Pool Master | One per selling day, or one labelled monthly approximation | User ASSIGNS; SELECTS event | Sales Plan and Production Plan pool matching | Unique; non-storable daifuku needs one pool per day. Retrieved automatically when an event has exactly one pool |
| Cost pool | (not instantiated) | V2 cost pool IDs | V2 04_Products / 21_OH Calc (V2 only) | In V2 only | User ASSIGNS in V2 | V2 overhead allocation | Prototype stand-in: Monthly Production Drivers 'Fixed manufacturing overhead pool' |
| Production session | (not instantiated) | V2 session IDs | V2 11_Shift Plan (V2 only) | In V2 only | User ASSIGNS in V2 | V2 labour allocation | Prototype stand-in: Monthly Production Drivers 'Planned paid production hours' |
| Labour role | LAB- | LAB-001 Production baker | Labour Master | When a wage class exists | User ASSIGNS | Monthly Production Drivers, Monthly Cost Pools | Unique; stable |
| Sales plan line | SP- | SP-001 | Sales Plan | Each planned sale | User ASSIGNS; SELECTS month, event, channel, SKU | Sales Quantity Expansion, Sale Packaging Calc | Unique |
| Production plan line | PP- | PP-001 | Production Plan | Each planned production run | User ASSIGNS; SELECTS month, event, product | Monthly Production Quantity, Product Quantity Calc | Unique |
| Assumption / control | A- | A-004 Reporting month | Assumptions | Fixed set; extend deliberately | User SETS values | Every month / scenario / as-of filter (named ranges Ctl_*) | Unique; stable |
| Operational key | (derived) scenario\|YYYY-MM\|pool\|product | Base\|2026-01\|POOL-001\|PRD-001 | Production Plan (derived column) | Automatically, when month, pool and product are present | DERIVED - never typed | Joins production, sales and COGS rows in V2 | Derived from stable IDs; changes only if an underlying ID changes |
| Month key | (derived) first of month | 2026-01-01 | Assumptions A-005; month key columns | Automatically | DERIVED | All month filters | Derived from dates |
| Month-scenario key | (derived) scenario\|YYYY-MM | Base\|2026-01 | Monthly Production Drivers, Monthly Cost Pools | Automatically | DERIVED | Monthly driver retrieval | Derived |
| Validation flag | OK / INVALID / MISSING ... | OK | Every Validation column | Automatically | DERIVED | Readiness | Never overwritten by hand |

## Principles

- Names are for people; IDs are stable keys. Dropdowns show `name [ID]`; the ID is retrieved by lookup and never typed twice.
- User ASSIGNS an ID once, when the record is created on its owning sheet. Everything else SELECTS from a dropdown or RETRIEVES by key.
- DERIVED keys (operational key, month key, month-scenario key, validation flags) are formulas and are never typed.
- A calculation sheet row is keyed by the same ID as the master row it mirrors; mirrored rows line up row by row on purpose and are checked by the verifier.
- Cost pool and production session IDs of V2 are not instantiated in this prototype; stand-ins are noted in the table above.
