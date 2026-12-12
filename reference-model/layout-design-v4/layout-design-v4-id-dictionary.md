# Atelier Mochi Layout Prototype v4 - ID Dictionary

Workbook: `Atelier_Mochi_Layout_Prototype_v4.xlsx` (SHA-256 `935e84a7438393dda385183bcfa58ba1fc2a3805dd4c79b69cb531e5d5010de3`). The workbook sheet **ID Dictionary** carries the same table.

## ID families

| Entity | ID prefix | Naming convention | Example | Authoritative master | When created | Where referenced | Assigned / selected / derived | Uniqueness and stability |
|---|---|---|---|---|---|---|---|---|
| Supplier | SUP- | SUP- + short readable word | SUP-HANA | Supplier Master | Before the first purchase | Ingredients Master (default supplier), Supplier Price Master | ASSIGNED once; then SELECTED | Unique; never changes when the name changes; never reused |
| Material (ingredient, packaging, consumable) | MAT- | MAT- + short readable word | MAT-RICEFLOUR | Ingredients Master | At material registration, before prices or recipes | Supplier Price Master, Recipe Composition, Packaging Composition, Material Unit Cost | ASSIGNED once; then SELECTED | Unique; stable; never reused |
| Recipe (component or finished) | RCP- | RCP- + short readable word | RCP-MOCHISKIN | Recipe Register | When a recipe is defined; a new version keeps the ID | Recipe Composition (parent and input), Physical Product Master | ASSIGNED once; then SELECTED | Unique; version and effective dates distinguish revisions |
| Physical product | PRD- | PRD- + short readable word | PRD-STRAWBERRY | Physical Product Master | When a product is made | Production Plan, SKU Composition, Packaging Composition, Standard Product Drivers, UPC and COGS sheets | ASSIGNED once; then SELECTED | Unique; one finished recipe per product |
| Selling SKU | SKU- | SKU- + short readable word | SKU-BOX4 | Selling SKU Master | When customers can buy it | Sales Plan, SKU Composition, Packaging Composition, COGS sheets | ASSIGNED once; then SELECTED | Unique; a physical product and a selling SKU are different things |
| Sales channel | CH- | CH- + short readable word | CH-RETAIL | Sales Channel Master | Before sales in that channel | Sales Plan | ASSIGNED once; then SELECTED | Unique; stable |
| Event or activity | ACT- | ACT- + short readable word | ACT-BLOSSOM | Activity Master | When an event or standing activity is planned | Sales Plan, Production Plan, Supply Pool Master | ASSIGNED once; then SELECTED | Unique; stable |
| Supply pool | POOL- | POOL- + event word + day or month | POOL-BLOSSOM-D1 | Supply Pool Master | One per selling day, or one labelled monthly approximation | Sales Plan and Production Plan pool matching | ASSIGNED once; then SELECTED; found automatically when the event has one pool | Unique; non-storable daifuku needs one pool per day |
| Labour role | LAB- | LAB- + short readable word | LAB-BAKER | Labour Master | When a labour role is defined | Monthly Production Drivers, Monthly Cost Pools | ASSIGNED once; then SELECTED | Unique; wage changes edit the role, not its ID |
| Unit | (the unit symbol) | Short symbol | kg, g, piece, box | Unit Conversion Master | When a new unit is needed | Ingredients Master, Recipe Composition, Packaging Composition, Recipe Register | ASSIGNED once; then SELECTED | Unique; symbol is the key |
| Forecast month | (first day of month) | Date, first of month | 2026-01-01 | Forecast Calendar | Derived from Assumptions | Production Plan, Sales Plan, Monthly Production Drivers | DERIVED; SELECTED from dropdown | Unique; follows the forecast start month |
| Category value | (category + allowed value) | Text | Status / Active | Category Master | When a new allowed value is needed | Every enumerated dropdown | ASSIGNED once; then SELECTED | Unique within its category |
| Supplier price record | (none: derived key) | material / supplier / scenario / effective-from | MAT-RICEFLOUR/SUP-HANA/Base/2026-01-01 | Supplier Price Master | Each time a price is agreed | Price Applicability Calc, Material Unit Cost | DERIVED from the selected IDs and date | Unique per material, supplier, scenario and start date |
| Recipe line | (none: derived key) | parent recipe / input | RCP-MOCHISKIN/MAT-SUGAR | Recipe Composition | When an input is added to a recipe | Recipe Line Cost | DERIVED from the selected IDs | Unique per parent recipe and input |
| SKU composition line | (none: derived key) | selling SKU / physical product | SKU-BOX4/PRD-MATCHA | SKU Composition | When a SKU's contents are defined | Sales Quantity Expansion | DERIVED from the selected IDs | Unique per SKU and product |
| Packaging composition line | (none: derived key) | target type / target / material | Selling SKU/SKU-BOX4/MAT-GIFTBOX4 | Packaging Composition | When packaging is specified | Packaging Cost Calc | DERIVED from the selected IDs | Unique per target and material |
| Production plan line | (none: derived key) | scenario \| month \| pool \| product | Base\|2026-01\|POOL-OPENING-JAN\|PRD-MATCHA | Production Plan | When a plan line is entered | Monthly Production Quantity | DERIVED from the selected IDs | Unique per scenario, month, pool and product |
| Monthly driver row | (none: derived key) | scenario \| month | Base\|2026-01 | Monthly Production Drivers | When a month's drivers are entered | Monthly Cost Pools | DERIVED from month and scenario | Unique per scenario and month |
| Assumption / control | CTL- | CTL- + setting word | CTL-REPMONTH | Assumptions | Fixed by the workbook design | Named controls Ctl_* | Control ID is fixed text | Unique; do not change |

## ID rules (enforced by the Validation column of every master)

1. An ID is unique. Duplicates are detected case-insensitively; both rows show `DUPLICATE ID` and every cost that depends on them reads INVALID, never a silent first match.
2. An ID is upper case letters, digits and hyphens, with the entity prefix (`MAT-`, `RCP-`, `PRD-`, `SKU-`, `SUP-`, `LAB-`, `CH-`, `ACT-`, `POOL-`) followed by a readable word (not a bare number). Anything else shows `BAD ID FORMAT`.
3. An ID never changes when the name changes. Renaming a record changes only its name cell; all other sheets retrieve the new name by ID.
4. A retired ID is never reused. Retire a record by setting Active status = Inactive.
5. Names are free text, may be changed at any time and may even repeat; calculations never use them.
6. Line and record keys (price record, recipe line, packaging line, SKU line, plan line, month-scenario key) are DERIVED formulas from the selected IDs and are never typed.

## Master IDs in the prototype

| Master | ID | Name |
|---|---|---|
| Supplier Master | `SUP-HANA` | Hana Wholesale Foods |
| Supplier Master | `SUP-PKGDEPOT` | Packaging Depot Toronto |
| Ingredients Master | `MAT-RICEFLOUR` | Glutinous rice flour |
| Ingredients Master | `MAT-SUGAR` | Granulated sugar |
| Ingredients Master | `MAT-WHITEBEAN` | White bean paste powder |
| Ingredients Master | `MAT-STRAWBERRY` | Strawberry |
| Ingredients Master | `MAT-MATCHA` | Matcha powder |
| Ingredients Master | `MAT-SENCHA` | Sencha leaf |
| Ingredients Master | `MAT-WATER` | Filtered water |
| Ingredients Master | `MAT-BLACKSESAME` | Black sesame paste |
| Ingredients Master | `MAT-WRAPPER` | Individual wrapper |
| Ingredients Master | `MAT-GIFTBOX4` | Four-piece gift box |
| Ingredients Master | `MAT-TEACUP` | Paper tea cup |
| Recipe Register | `RCP-MOCHISKIN` | Mochi skin |
| Recipe Register | `RCP-WHITEBEAN` | White bean paste filling |
| Recipe Register | `RCP-STRAWBERRY` | Strawberry daifuku |
| Recipe Register | `RCP-MATCHA` | Matcha daifuku |
| Recipe Register | `RCP-SENCHA` | Sencha tea cup |
| Physical Product Master | `PRD-STRAWBERRY` | Strawberry daifuku |
| Physical Product Master | `PRD-MATCHA` | Matcha daifuku |
| Physical Product Master | `PRD-SENCHA` | Sencha tea cup |
| Selling SKU Master | `SKU-STRAWBERRY1` | Strawberry daifuku - single |
| Selling SKU Master | `SKU-MATCHA1` | Matcha daifuku - single |
| Selling SKU Master | `SKU-BOX4` | Four-piece daifuku box (2 strawberry + 2 matcha) |
| Selling SKU Master | `SKU-SENCHACUP` | Sencha tea - cup |
| Sales Channel Master | `CH-RETAIL` | Retail counter |
| Sales Channel Master | `CH-WHOLESALE` | Wholesale and cafes |
| Sales Channel Master | `CH-ONLINE` | Online pre-order |
| Activity Master | `ACT-OPENING` | Opening weekend pop-up |
| Activity Master | `ACT-BLOSSOM` | Cherry blossom market (2 days) |
| Activity Master | `ACT-WHOLESALE` | Wholesale and cafe orders |
| Supply Pool Master | `POOL-OPENING-JAN` | Opening weekend - January 2026 (monthly approximation) |
| Supply Pool Master | `POOL-BLOSSOM-D1` | Cherry blossom market - Day 1 (Sat) |
| Supply Pool Master | `POOL-BLOSSOM-D2` | Cherry blossom market - Day 2 (Sun) |
| Supply Pool Master | `POOL-WHOLESALE-JAN` | Wholesale - January 2026 (monthly approximation) |
| Labour Master | `LAB-BAKER` | Production baker |
| Labour Master | `LAB-SALES` | Sales staff |

## v3 to v4 ID mapping (for the parity test)

| v3 ID | v4 ID |
|---|---|
| `SUP-001` | `SUP-HANA` |
| `SUP-002` | `SUP-PKGDEPOT` |
| `MAT-001` | `MAT-RICEFLOUR` |
| `MAT-002` | `MAT-SUGAR` |
| `MAT-003` | `MAT-WHITEBEAN` |
| `MAT-004` | `MAT-STRAWBERRY` |
| `MAT-005` | `MAT-MATCHA` |
| `MAT-006` | `MAT-SENCHA` |
| `MAT-007` | `MAT-WATER` |
| `MAT-008` | `MAT-BLACKSESAME` |
| `MAT-009` | `MAT-WRAPPER` |
| `MAT-010` | `MAT-GIFTBOX4` |
| `MAT-011` | `MAT-TEACUP` |
| `RCP-001` | `RCP-MOCHISKIN` |
| `RCP-002` | `RCP-WHITEBEAN` |
| `RCP-003` | `RCP-STRAWBERRY` |
| `RCP-004` | `RCP-MATCHA` |
| `RCP-005` | `RCP-SENCHA` |
| `PRD-001` | `PRD-STRAWBERRY` |
| `PRD-002` | `PRD-MATCHA` |
| `PRD-003` | `PRD-SENCHA` |
| `SKU-001` | `SKU-STRAWBERRY1` |
| `SKU-002` | `SKU-MATCHA1` |
| `SKU-003` | `SKU-BOX4` |
| `SKU-004` | `SKU-SENCHACUP` |
| `ACT-001` | `ACT-OPENING` |
| `ACT-002` | `ACT-BLOSSOM` |
| `ACT-003` | `ACT-WHOLESALE` |
| `POOL-001` | `POOL-OPENING-JAN` |
| `POOL-002` | `POOL-BLOSSOM-D1` |
| `POOL-003` | `POOL-BLOSSOM-D2` |
| `POOL-004` | `POOL-WHOLESALE-JAN` |
| `LAB-001` | `LAB-BAKER` |
