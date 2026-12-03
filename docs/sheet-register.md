# Stage 0 — Sheet Register and Layouts

**Status:** APPROVED in principle (D-106) — operative 39-sheet register after owner Stage 0 review  
**Authority:** `docs/04_EXCEL_WORKBOOK_SPEC.md`  
**Reference reviewed:** `reference/Financialsssss(3).xlsx`

---

## 1. Source confirmation

| Item | Path | Status |
|---|---|---|
| Authoritative specification | `docs/04_EXCEL_WORKBOOK_SPEC.md` | Authoritative; consolidated post-owner review |
| Original conceptual workbook | `reference/Financialsssss(3).xlsx` | Philosophy reference only |

The original workbook is unfinished and conceptual. Stage 0 preserves its **modeling philosophy** (Data / Calc / Output separation, left-to-right local calculation, green retrieval / black arithmetic, cost hierarchy, grouped headings with units). It does **not** inherit incomplete formulas, placeholder values (`a`/`b`/`c`), or prior application calculation architecture.

---

## 2. Original workbook architecture review

### 2.1 Sheets present (9)

| Original sheet | Content state | Modeling role observed |
|---|---|---|
| Ingredients Master | Names, IDs; qty/price placeholders | DATA — master ingredients |
| Recipe master | Component/finished recipes; XLOOKUP ID assist | DATA — recipes with identification assistance |
| Material unit cost | Green cross-sheet retrieval + black `=E4/D4` | CALC — purchase-unit cost |
| Direct Materials | Headers only | CALC placeholder — unfinished |
| Direct Labour | Empty | CALC placeholder — unfinished |
| Unit Production Cost | Grouped DM / DL / VOH / FOH / total headings with `/unit` | CALC / presentation hierarchy |
| COGS | Multi-level headings; green refs + black arithmetic; `COGS = sold + normal waste` | OUTPUT / CALC presentation |
| Calc | Empty | Unused |
| Raw | Empty | Unused |

### 2.2 Formula and presentation patterns to preserve

1. **Local calculation:** retrieve inputs onto the calc sheet (green), then compute locally (black). Example from Material unit cost: `D4/E4` retrieved from Ingredients Master; `F4 = E4/D4`.
2. **Identification assistance only in DATA:** Recipe master uses `IF` + `XLOOKUP` to resolve ingredient/recipe name → ID. Not a financial calculation.
3. **Cost hierarchy:** Ingredients → Material unit cost → (intended) component/DM → UPC → COGS.
4. **Visible UPC breakdown:** Direct materials | Direct labour | Allocated overhead (Variable / Fixed) | total, with unit row.
5. **Visible COGS breakdown:** Cost of units sold (box vs pieces) + packaging + normal waste = COGS (extended in V2 to full manufacturing reconciliation without losing that hierarchy).
6. **Font intent:** green for pure cross-sheet retrieval (`#00B050` / `#92D050` theme variants in file); black for arithmetic. **Approved RGB standard overrides theme variants:** input `#0000FF`, reference `#008000`, calculation `#000000`.
7. **Reusable intermediate recipes:** Mochi skin and filling feed finished daifuku; finished also takes a direct fruit ingredient.

### 2.3 Patterns explicitly not inherited

- Placeholder numeric cells (`a`, `b`, `c`, …) as if they were costs.
- Hardcoded “Quantity needed for 10pc” column title (batch size belongs in recipe header).
- Inverted unit label `g/CAD` on Material unit cost (correct unit is CAD per base/usable unit).
- Empty Calc / Raw sheets as architectural layers.
- Incomplete Direct Materials / Direct Labour as authoritative layouts.
- Any prior web-app calculation engine or historical implementation prompts.

---

## 3. Final sheet register (39 sheets) — APPROVED (D-106)

Baseline IDs 00–36 retained; 19A and 19B retained. Do not add worksheets merely to work around broken references. Empty original Calc/Raw sheets remain omitted.

| # | Sheet | Layer | Primary purpose | Tables (primary) |
|---|---|---|---|---|
| 00 | 00_Guide | CONTROL | Navigation, policies, readiness, colour legend, index, expansion procedure | Guide content (non-tabular + linked readiness) |
| 01 | 01_Assumptions | CONTROL / DATA | Global assumptions, scenario control | Assumptions |
| 02 | 02_Materials | DATA — Master | Ingredients, packaging, consumables; entity + effective purchase prices | Materials Entity; Supplier Price Records |
| 03 | 03_Recipes | DATA — Master | Component and finished recipes (versioned) | Recipe Headers; Recipe Lines |
| 04 | 04_Products | DATA — Master | Physical products, SKUs, channel prices, compositions, packaging | Physical Products; Selling SKU Master; Channel Price Table; SKU Composition; Packaging Composition |
| 05 | 05_Labour | DATA — Master | Roles, wage history, standard tasks, recipe activity maps | Labour Roles; Wage History; Standard Activities; Recipe Activity Mapping |
| 06 | 06_Operating Costs | DATA — Master | OH / OPEX cost register | Operating Cost Master |
| 07 | 07_Trading Terms | DATA — Master | Suppliers, customers, channels, payment, tax | Suppliers; Customers; Sales Channels; Payment Methods and Terms; Tax Treatment |
| 08 | 08_Activities | DATA — Plan | Activities, events, supply pools | Activity Master; Supply Pools |
| 09 | 09_Sales Plan | DATA — Plan | Requested and approved sales; price/basis overrides | Sales Plan |
| 10 | 10_Production Plan | DATA — Plan | Gross production | Production Plan |
| 11 | 11_Shift Plan | DATA — Plan | Sessions, staffing (with Repetitions), allocation inputs | Shift Plan; Session Details; Session Allocation |
| 12 | 12_Purchase Plan | DATA — Plan | Purchases | Purchase Plan |
| 13 | 13_OPEX Plan | DATA — Plan | Expense plans / overrides | OPEX Plan |
| 14 | 14_CAPEX Plan | DATA — Plan | Assets | CAPEX Plan |
| 15 | 15_Financing Plan | DATA — Plan | Loans, owner funding, custom schedules, fee treatment field | Loan Terms; Custom Loan Schedule; Owner Financing |
| 16 | 16_Opening Balance | DATA — Plan | Opening positions and supporting detail | Opening Accounts + supporting inventory/AR/AP/asset/debt tables |
| 17 | 17_Quantity Calc | CALC | Demand, sellable output, feasibility, disposal | SKU Demand Expansion; Production Reconciliation; Period Summaries |
| 18 | 18_Revenue Calc | CALC | Sales-line revenue and invoices (incl. price-basis conversion) | Sales Line Revenue |
| 19A | 19A_Material Unit Cost | CALC | Purchase-equivalent and usable-unit costs | Material Unit Cost |
| 19B | 19B_Component Cost | CALC | Intermediate recipe cost | Component Lines; Component Summary |
| 19 | 19_DM Calc | CALC | Finished DM and material requirements | Finished Recipe Lines; Finished Recipe Summary; Forecast Material Requirements |
| 20 | 20_DL Calc | CALC | Standard labour and planned payroll | Standard Labour; Planned Payroll; Manufacturing Labour Allocation |
| 21 | 21_OH Calc | CALC | Variable/fixed OH incurred and allocation | Monthly Overhead Incurred; Fixed OH Allocation; Product OH Allocation |
| 22 | 22_UPC Calc | CALC | Standard and forecast product/SKU costs | Standard Physical UPC; Standard Selling SKU Cost; Forecast Manufacturing Cost |
| 23 | 23_COGS Calc | CALC | Sold costs, packaging, disposal, reconciliation | SKU Sold Cost; Packaging Consumption; FG & Disposal; Monthly COGS Reconciliation |
| 24 | 24_OPEX Calc | CALC | Operating expense schedule | OPEX Schedule |
| 25 | 25_CAPEX Calc | CALC | Assets and depreciation (incl. mfg dep feed to OH) | Monthly Asset Schedule |
| 26 | 26_Debt Calc | CALC | Drawdown, interest, amortization, fee recognition | Monthly Debt Schedule |
| 27 | 27_WC Calc | CALC | Inventory, AR, AP, other WC | Materials Inventory; Customer AR; Processor AR; Supplier AP; Other WC |
| 28 | 28_Tax Calc | CALC | Sales tax and income tax | Sales Tax; Income Tax |
| 29 | 29_P&L | OUTPUT | Income statement | P&L |
| 30 | 30_Cash Flow | OUTPUT | Integrated cash flow | Cash Flow |
| 31 | 31_Balance Sheet | OUTPUT | Financial position | Balance Sheet |
| 32 | 32_Profitability | OUTPUT | Product / channel / activity economics (GP / CM / Activity Contribution / Fully Allocated) | Product Profitability; Channel Profitability; Activity Profitability |
| 33 | 33_Financial Ratios | OUTPUT | KPIs | Financial Ratios |
| 34 | 34_Funding Analysis | OUTPUT | Funding gap, break-even, investment | Funding Analysis; Break-even; Investment Analysis |
| 35 | 35_Scenarios | OUTPUT | Scenario comparison | Scenario Comparison |
| 36 | 36_Model Checks | OUTPUT / validation | Dynamic checks (incl. CALC capacity exhaustion) | Model Checks |

**Overall dependency:** Master + Plans → quantity and cost schedules → financial statements → analyses / checks. See `calculation-dependencies.md` for the acyclic table order.

---

## 4. Mapping original responsibilities → new register

| Original responsibility | New sheet(s) | Notes |
|---|---|---|
| Ingredients Master | 02_Materials | Entity + Supplier Price Records; packaging, consumables, yield, tax, shelf life |
| Recipe master | 03_Recipes | Split headers/lines; batch output in header; keep name→ID assist pattern |
| Material unit cost | 19A_Material Unit Cost | Preserve retrieve-then-divide; add usable yield path |
| *(no separate sheet)* | 19B_Component Cost | Explicit stage for reusable intermediate recipes |
| Direct Materials | 19_DM Calc | Finished recipe DM + forecast material requirements |
| Direct Labour | 20_DL Calc | Standard labour + planned payroll + allocation |
| *(OH implied in UPC)* | 21_OH Calc | Explicit VOH/FOH incurred and allocation |
| Unit Production Cost | 22_UPC Calc | Standard physical + SKU + forecast manufacturing cost |
| COGS | 23_COGS Calc | Extended: sold, disposal, unallocated, sale packaging, reconciliation |
| Calc / Raw | *(not carried)* | Empty placeholders; omit from V2 register |

---

## 5. Layout standards (all CALC sheets)

### 5.1 Column progression (left → right)

1. Identifiers / descriptions (METADATA / LINK)
2. Retrieved inputs (LINK — font `#008000`)
3. Assumptions / rates / effective overrides (LINK or CALC)
4. Intermediate arithmetic (CALC — font `#000000`)
5. Subtotals → final result
6. Validation status

### 5.2 Visual grouping

- Multi-level headings **above** Excel Table header rows (Excel Tables allow one native header row).
- Units in a row above the table or embedded in column names (`CAD`, `CAD/g`, `pieces`, `%`, `person-hours`).
- No merged cells inside data tables.
- Group examples:
  - UPC: Direct Materials | Direct Labour | Allocated Overhead → Variable / Fixed | Packaging | Total
  - COGS: Cost of units sold | Packaging | Disposal / waste | Unallocated manufacturing | Total COGS

### 5.3 Font colours (exact)

| Cell type | RGB |
|---|---|
| Editable hardcoded input | `#0000FF` |
| Pure cross-sheet reference / lookup retrieval | `#008000` |
| Same-sheet calculation / aggregation | `#000000` |
| Labels / headers / structural metadata | Neutral black or header style |

### 5.4 DATA sheet rules

- INPUT / METADATA only (plus optional green/black identification assistance lookups).
- No substantive cost, revenue, margin, inventory or feasibility arithmetic on DATA sheets.
- Plans hold quantities, dates, overrides and IDs only.

### 5.5 OUTPUT sheet rules

- Link to CALC results; presentation subtotals/ratios only.
- No reimplementation of recipe, payroll, revenue or manufacturing logic.

---

## 6. Native Excel table expansion (owner clarification A)

Adding a row to a master Excel Table does **not** automatically create a matching row in a separate CALC table. The initial reference workbook uses this concrete mechanism:

### 6.1 Preferred mechanism — preallocated CALC rows

| Rule | Detail |
|---|---|
| Method | Each dependent CALC table ships with a transparent block of preallocated formula rows |
| Inactive rows | Remain blank / inactive until a matching DATA key exists; formulas guard on blank keys so totals ignore unused capacity |
| Supported initial capacity (reference model) | Materials 50; Recipe Headers 30; Recipe Lines 200; Physical Products 30; Selling SKUs 40; Channel Prices 80; SKU Composition 120; Packaging Composition 80; Labour Roles 20; Standard Activities 40; Component Cost lines 200; Finished Recipe lines 200; Sales Plan 120; Production Plan 120; Shifts 120; Purchases 120; months = Assumptions horizon |
| Exhaustion | Model Checks flag `CALC_CAPACITY_EXHAUSTED` (CRITICAL) when active DATA keys exceed preallocated CALC rows — never silently omit |
| Extension | Documented Guide procedure: insert additional blank formula rows into the Excel Table (copy last formula row / table autofill); update capacity note in Guide Assumptions; re-run Model Checks |
| Forbidden | Complex dynamic-array auto-expansion solely to avoid documenting expansion, unless separately approved as a formula-preference departure |

### 6.2 Acceptance demonstration (required)

Exact Stage 1+ acceptance path:

1. Add a new ingredient on Materials Entity + Supplier Price Record.
2. Add a new component or finished recipe using that ingredient.
3. Add a new selling SKU and composition.
4. Confirm 19A / 19B / 19 / 22 include the new records via preallocated rows (or after documented capacity extension).
5. Confirm Model Checks PASS on capacity when within limits, and FAIL with clear guidance when exhausted.

### 6.3 Horizon / schedule expansion

- Multi-dimensional schedules are **row-generated** on keys (Scenario × Month × Entity), not by giant SKU-specific formulas.
- Forecast horizon extension adds month columns on OUTPUT statements and month keys on CALC schedules; stale fixed ranges are prohibited.
- Non-automatic month-column extension on P&L/CF/BS is documented in 00_Guide.

---

## 7. Register decisions — closed

1. **39-sheet register including 19A and 19B** — approved (D-106 / I-006).
2. Empty original Calc/Raw sheets — omitted.
3. Order 19A → 19B → 19 (DM) retained despite numeric label quirk.
4. Related effective-dated tables stay on existing master worksheets where practical (clarification B).
5. **Stage 4 v1.0:** sheets 32–35 populated (profitability / ratios / funding / scenarios). Financing remains `15F_Financing Plan`. No dashboard sheet. Stage 5 Tables/horizon polish deferred.
