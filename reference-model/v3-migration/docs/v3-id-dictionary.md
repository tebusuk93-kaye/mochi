# V3 ID Dictionary

## Rules

- An ID is permanent and unique within its family. Names are labels only.
- References and composite keys use IDs. No key combines a name with an ID.
- Do not reuse an ID. Deactivate a master instead of deleting it.
- ACT- is used by both activities and standard labour activities, and POOL- by both cost pools and supply pools. These V2 IDs were kept. The families live on separate sheets and no field accepts both.

## Families

| Entity | Prefix | Field | Created on | Referenced on |
|---|---|---|---|---|
| Assumption | ASM- | Assumption ID | Assumptions | Assumption Overrides |
| Payment terms | PT- | Payment Terms ID | Payment Terms Master | Supplier Master, Sales Channel Master, Customer Master, Operating Cost Master, Sales Plan, Purchase Plan, OPEX Plan, CAPEX Plan |
| Tax treatment | TAX- | Tax Treatment ID | Tax Treatment Master | Ingredients Master, Operating Cost Master, Selling SKU Master, Channel Price Master, Sales Plan, Purchase Plan, OPEX Plan, CAPEX Plan |
| Supplier | SUP- | Supplier ID | Supplier Master | Ingredients Master, Supplier Price Master, Purchase Plan |
| Sales channel | CH- | Channel ID | Sales Channel Master | Customer Master, Channel Price Master, Sales Plan, OPEX Plan |
| Customer | CUST- | Customer ID | Customer Master | Sales Plan |
| Material | MAT- | Material ID | Ingredients Master | Supplier Price Master, Recipe Composition, Packaging Composition, Purchase Plan, Material Disposal Plan, Opening Inventory |
| Supplier price record | PRC- | Price Record ID | Supplier Price Master | Calculation sheets |
| Recipe | RCP- | Recipe ID | Recipe Master | Recipe Version Register, Recipe Composition, Recipe Labour Mapping, Physical Product Master |
| Recipe version | RCP-...-vN | Recipe Version ID | Recipe Version Register | Recipe Composition, Recipe Labour Mapping |
| Recipe line | RL- | Recipe Line ID | Recipe Composition | Calculation sheets |
| Labour role | LAB- | Labour Role ID | Labour Master | Wage History, Standard Labour Activities, Shift Plan |
| Wage record | WAGE- | Wage Record ID | Wage History | Calculation sheets |
| Standard labour activity | ACT- | Standard Activity ID | Standard Labour Activities | Recipe Labour Mapping |
| Recipe labour map | RAM- | Map ID | Recipe Labour Mapping | Calculation sheets |
| Cost pool | POOL- | Cost Pool ID | Cost Pool Master | Operating Cost Master, Physical Product Master, Production Session Master, CAPEX Plan |
| Operating cost | COST- | Operating Cost ID | Operating Cost Master | Operating Cost Master, OPEX Plan |
| Physical product | PRD- | Physical Product ID | Physical Product Master | SKU Composition, Packaging Composition, Production Plan, Shift Plan |
| Selling SKU | SKU- | Selling SKU ID | Selling SKU Master | SKU Composition, Channel Price Master, Packaging Composition, Sales Plan |
| SKU composition line | SC- | Composition ID | SKU Composition | Calculation sheets |
| Channel price record | CP- | Channel Price ID | Channel Price Master | Calculation sheets |
| Packaging line | PK- | Packaging Composition ID | Packaging Composition | Calculation sheets |
| Activity | ACT- | Activity ID | Activity Master | Supply Pool Master, Sales Plan, Production Plan, Shift Plan, OPEX Plan |
| Supply pool | POOL- | Supply Pool ID | Supply Pool Master | Sales Plan, Production Plan, Shift Plan |
| Production session | SES- | Production Session ID | Production Session Master | Production Plan, Shift Plan |
| Sales line | SP- | Sales Plan ID | Sales Plan | Calculation sheets |
| Production line | PP- | Production Plan ID | Production Plan | Calculation sheets |
| Shift | SH- | Shift Plan ID | Shift Plan | Calculation sheets |
| Purchase | PU- | Purchase Plan ID | Purchase Plan | Calculation sheets |
| Material disposal | DSP- | Disposal ID | Material Disposal Plan | Calculation sheets |
| OPEX plan line | OX- | OPEX Plan ID | OPEX Plan | Calculation sheets |
| Asset | AST- | Asset ID | CAPEX Plan | Calculation sheets |
| Loan | LN- | Loan ID | Loan Terms | Loan Schedule |
| Loan schedule line | LS- | Schedule ID | Loan Schedule | Calculation sheets |
| Owner transaction | OF- | Owner Financing ID | Owner Financing | Calculation sheets |
| Opening account | OA- | Account ID | Opening Balances | Opening Balance Overrides |
| Tax rate change | TRC- | Rate Change ID | Tax Rate Changes | Calculation sheets |
| Tax adjustment | TA- | Tax Adjustment ID | Income Tax Adjustments | Calculation sheets |
| Investment cash flow | ICF- | Cash Flow ID | Investment Cash Flows | Calculation sheets |
| Opening balance override | OBO- | Override ID | Opening Balance Overrides | Calculation sheets |
| Opening invoice | OI- | Opening Invoice ID | Opening Invoices | Calculation sheets |
| Write-off | WO- | Write-off ID | Receivable Write-offs | Calculation sheets |

## Composite keys

| Key | Form | Used on |
|---|---|---|
| Operational Key ID | Scenario, YYYY-MM, Supply Pool ID, Physical Product ID | Product Quantity Calc, Forecast UPC, Product COGS Calc |
| Operational grain | month index, Supply Pool ID, Physical Product ID | Product Quantity Calc |
| Price key | Material ID + Supplier ID, or Selling SKU ID + Channel ID | Price applicability and channel price sheets |
| Inventory grain | material row + month index | Inventory Calc |
| Labour allocation key | month index + session, pool or product ID | Payroll Calc |

## V2 to V3 mapping

No retained V2 ID was renamed. V2 operational key IDs are replaced by derived IDs, which exist only when a sales or production row uses that combination. RETAINED: 241, NEW: 21, NEW (derived from V2 Recipe ID): 7, RETIRED: 15, DERIVED: 17. The full list is in `v3-id-mapping.csv`.

| V2 ID | V3 replacement | Sheet |
|---|---|---|
| PCM-001 | PRD-STR Cost Pool ID = POOL-DAIFUKU | Physical Product Master |
| PCM-002 | PRD-STR-BATCH Cost Pool ID = POOL-DAIFUKU | Physical Product Master |
| PCM-003 | PRD-MAT Cost Pool ID = POOL-DAIFUKU | Physical Product Master |
| PCM-004 | PRD-TEA Cost Pool ID = POOL-NONE | Physical Product Master |
| ASM-007 | Coverage Check capacity | Coverage Check |
| ASM-008 | Coverage Check capacity | Coverage Check |
| ASM-009 | Coverage Check capacity | Coverage Check |
| ASM-010 | Coverage Check capacity | Coverage Check |
| ASM-012 | Coverage Check capacity | Coverage Check |
| ASM-TAX-SALES | TAX-DEMO-0 | Tax Treatment Master |
| ASM-TAX-PURCH | TAX-DEMO-0 | Tax Treatment Master |
| ASM-TAX-PURCH-REC | TAX-DEMO-0 | Tax Treatment Master |
| ASM-BUILD-MODE | CTL-MODE | Resolved Assumptions |
| ASM-BURDEN-CONFIRM | ASM-005 Status | Assumptions |
| ASM-YIELD-CONFIRM | ASM-006 Status | Assumptions |
