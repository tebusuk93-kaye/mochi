# Stage 0 — Calculation Dependency Graph

**Status:** Consolidated after owner Stage 0 review — operative acyclic table-level order  
**Authority:** `docs/04_EXCEL_WORKBOOK_SPEC.md`  
**Rule:** Sheet-level references may look bidirectional; **table/cell-level order must be acyclic** (owner clarification C / I-011).

Legend: `A → B` means B depends on A (A must be computed first).  
LINK = green retrieval helper columns required before local arithmetic.

---

## 1. Layer overview

```text
CONTROL (00–01)
    ↓
DATA Masters (02–07)  [entity tables + effective-dated version/price/wage tables]
    ↓
DATA Plans (08–16)
    ↓
CALC Quantity & Revenue (17–18)
    ↓
CALC Standard Cost chain (19A → 19B → 19 standard → 20 standard → 21 standard drivers → 22 standard)
    ↓
CALC Forecast material/packaging QUANTITIES (19-C qty, 23 packaging qty)  [independent of monetary COGS]
    ↓
CALC CAPEX asset schedule incl. manufacturing depreciation (25)  [before final OH]
    ↓
CALC WC inventory issue rates & receipts (27-A)  [from opening + receipts; before valued consumption]
    ↓
CALC Valued DM / packaging / planned DL / OH / forecast UPC / COGS (19-C $, 20-B/C, 21, 22-C, 23)
    ↓
CALC OPEX / Debt / remaining WC / pre-tax bridges (24, 26, 27-B..E)
    ↓
CALC Tax from pre-tax profit (28)  [never from NI]
    ↓
OUTPUT Statements (29–31)
    ↓
OUTPUT Analyses & Checks (32–36)
```

---

## 2. Topologically ordered table list

| Order | Table | Sheet | Key grain | Primary inputs | Primary outputs |
|---|---|---|---|---|---|
| 1 | Assumptions | 01 | Assumption ID × Scenario | Owner inputs | Global rates/policies |
| 2 | Materials Entity | 02 | Material ID | Owner inputs | Identity, units, yield, shelf life |
| 3 | Supplier Price / Material Price Records | 02 | Price Record ID | Owner inputs | Effective purchase price by date/scenario |
| 4 | Recipe Headers / Lines (versioned) | 03 | Recipe ID / Line ID / Version | Owner inputs | BOM structure |
| 5 | Physical Products / SKU Master / Channel Price Table / SKU Composition / Packaging Composition | 04 | Product / SKU / Price / Composition IDs | Owner inputs | Structure & default prices |
| 6 | Labour Roles / Wage History / Standard Activities / Recipe Activity Mapping | 05 | Role / Wage Record / Activity IDs | Owner inputs | Standard labour structure |
| 7 | Operating Cost Master | 06 | Cost ID | Owner inputs | OH/OPEX rates & capacity |
| 8 | Trading Terms (all) | 07 | Supplier/Customer/Channel/Terms/Tax IDs | Owner inputs | Terms & tax codes |
| 9 | Activity Master / Supply Pools | 08 | Activity / Pool ID × Scenario | Owner inputs | Operational context |
| 10 | Sales Plan | 09 | Sales Plan ID × Scenario | Owner inputs | Requested/approved qty, price/basis overrides |
| 11 | Production Plan | 10 | Production Plan ID × Scenario | Owner inputs | Gross production (MTO qty informational / validated) |
| 12 | Session Details / Shift Plan / Session Allocation | 11 | Session / Shift / Alloc ID | Owner inputs | Paid time (with Repetitions) & drivers |
| 13 | Purchase Plan | 12 | Purchase Plan ID | Owner inputs | Receipt intents |
| 14 | OPEX Plan | 13 | OPEX Plan ID | Owner inputs | Overrides |
| 15 | CAPEX Plan | 14 | Asset ID | Owner inputs | Asset assumptions |
| 16 | Loan Terms / Custom Schedule / Owner Financing | 15 | Loan / Owner IDs | Owner inputs | Financing (+ fee treatment field when used) |
| 17 | Opening Accounts + supporting opening detail | 16 | Account / detail IDs | Owner inputs | Opening positions |
| 18 | SKU Demand Expansion | 17-A | Sales line × composition line | Sales Plan, SKU Composition | Requested/approved physical qty |
| 19 | Production Reconciliation | 17-B | Scenario × Pool × Physical Product | Demand, Production Plan, product yield/policy, opening FG | Sellable, shortages, disposal, feasibility |
| 20 | Quantity Period Summaries | 17-C | Scenario × Month × Product | 17-B | Aggregates for statements/analytics |
| 21 | Sales Line Revenue | 18 | Sales Plan ID | Sales Plan, Channel Price Table, tax, **17 feasibility** | Net/gross prices, draft vs validated revenue, tax, invoice |
| 22 | Applicable Material Price Selection | 19A-prep | Material × Date × Scenario | Supplier Price records | Selected purchase price (reject overlaps) |
| 23 | Material Unit Cost | 19A | Material ID | Materials Entity + selected price | Standard cost / usable unit |
| 24 | Component Lines / Summary | 19B | Component recipe / line | Recipes, 19A | Component batch & unit cost |
| 25 | Finished Recipe Lines / Summary (standard DM) | 19 | Recipe / Product | Recipes, 19A, 19B | Standard DM / gross unit |
| 26 | Standard Labour | 20-A | Recipe × Activity | Labour, mapping, recipes | Standard DL / gross unit |
| 27 | Planned Payroll | 20-B | Shift ID | Shift Plan (Employees × Hours × Repetitions), Labour Roles | Loaded payroll by class |
| 28 | Manufacturing Labour Allocation | 20-C | Month × Session × Product | 20-B, Session Allocation, Production | Allocated / unallocated DL |
| 29 | Standard Physical UPC / Standard SKU Cost | 22-A/B | Product / SKU | 19, 20-A, standard OH drivers, packaging | Standard costs (independent of forecast volume) |
| 30 | Forecast Material Requirement **quantities** | 19-C qty | Scenario × Month × Material | Production Plan, recipes (explosion) | Required usable / purchase-eq qty — **no COGS money** |
| 31 | Packaging Consumption **quantities** | 23-B qty | Month × Material × driver | Packaging Composition, 17, production | Packaging qty — **no COGS money** |
| 32 | Monthly Asset Schedule | 25 | Asset × Month | CAPEX Plan, openings | Dep, NBV, cash CAPEX, **mfg vs non-mfg dep** |
| 33 | Materials Inventory (qty, receipts, WA issue rate) | 27-A | Month × Material | Opening, Purchase Plan, 30–31 qty, Materials | Issue cost, closing qty/value, shortages |
| 34 | Monthly Overhead Incurred (final) | 21-A | Month × Cost ID | OpEx Master, plans, sessions, **mfg dep from 32** | Incurred VOH/FOH |
| 35 | Fixed OH Allocation | 21-B | Month × Cost Pool | 21-A, normal capacity | Allocated / unallocated FOH |
| 36 | Product OH Allocation | 21-C | Month × Pool × Product | 21-A/B, drivers from 17/10/11 | Product VOH/FOH/indirect |
| 37 | Forecast Material Requirements **valued** | 19-C $ | Same as 30 | 30 + 33 issue cost | Issue / consumption cost |
| 38 | Packaging Consumption **valued** | 23-B $ | Same as 31 | 31 + 33 | Packaging extended cost |
| 39 | Forecast Manufacturing Cost | 22-C | Scenario × Month × Product [(×Pool)] | 37, 20-C, 21-C, production packaging from 38 | Cost / sellable; completeness |
| 40 | SKU Sold-product Manufacturing Cost | 23-A | Sales line × component | 17 approved qty, 39 (or FG issue for storable) | Extended sold cost |
| 41 | FG & Disposal | 23-C | Month × Pool × Product | 17 qty, 39 costs | Disposal cost, closing FG |
| 42 | Monthly COGS Reconciliation | 23-D | Month × Scenario | 37–41, 21 unallocated | Total COGS, recon difference |
| 43 | Monthly Debt Schedule | 26 | Loan × Month | Loan Terms, custom schedule, openings, fee treatment when set | Interest, principal, current portion, fee expense/deferral |
| 44 | OPEX Schedule | 24 | Month × Cost / Activity | OpEx Master/Plan, 20 selling/admin payroll, **processor fees from 18/terms**, non-mfg dep from 25 | Total OPEX |
| 45 | Customer AR / Processor AR / Supplier AP / Other WC | 27-B..E | Transaction / Month | Revenue, purchases, openings, terms (date-derived or monthly convention) | Closings & cash movements |
| 46 | Sales Tax | 28-A | Month | Revenue tax detail, purchase tax from receipts/CAPEX | Payable/recoverable |
| 47 | Pre-tax P&L bridge (internal) | — | Month | 18, 23-D, 24, 25, 26 | EBT before income tax |
| 48 | Income Tax | 28-B | Month | Entity type, **EBT**, adjustments | Tax expense / payable — **never from NI** |
| 49 | P&L | 29 | Month / Annual | 18, 23-D, 24, 25, 26, 28 | Statement |
| 50 | Cash Flow | 30 | Month / Annual | NI, noncash, WC movements, CAPEX payments, financing | Cash roll-forward |
| 51 | Balance Sheet | 31 | Month / YE | Cash, WC, tax, assets, debt, equity roll | BS identity |
| 52 | Profitability (GP / CM / Activity Contribution / Fully Allocated) / Ratios / Funding / Scenarios | 32–35 | Analytical grains | Statements + calc detail | Analyses per D-120 |
| 53 | Model Checks | 36 | Check ID × Scenario × Period | All above | PASS/FAIL/NOT EVALUATED |

**Mandatory micro-order (owner clarification C):**

1. Material requirement **quantities** before monetary COGS.
2. Inventory issue rates from opening + receipts before valuing material consumption.
3. Manufacturing depreciation (25) before finalizing manufacturing overhead (21-A).
4. Payment processing fees from applicable sales and payment terms — not from cash-flow outputs.
5. Income tax from profit before tax — not net income after tax.

**Stage 2 gate:** Do not mark manufacturing cost integration complete while required upstream manufacturing depreciation is missing. Either compute the asset schedule first, or explicitly limit Stage 2 testing to assets with no applicable manufacturing depreciation.

---

## 3. Broken apparent cycles

| Apparent cycle | Resolution |
|---|---|
| DM cost ↔ inventory value | Quantities first (19-C qty) → WA issue rate (27-A) → valued DM (19-C $) |
| UPC ↔ COGS packaging | Packaging qty → WC issue → production packaging into 22-C; sale packaging into 23; no mutual money loop |
| OH ↔ CAPEX depreciation | Asset schedule (25) before final 21-A mfg dep feed |
| Tax ↔ Net Income | Income tax uses **pre-tax** profit only |
| Processor fees ↔ Cash Flow | Fees from 18 sales + payment terms; CF consumes fee expense, does not define it |
| Feasibility ↔ automatic production | No auto production/sales allocation; invalid flag instead (D-116) |
| Sales ↔ MTO production | Required MTO production derived from approved demand; no circular reallocation (D-115) |
| Revenue ↔ inventory | Revenue uses validated approved qty from 17; does not change stock valuation logic |
| Equity ↔ BS plug | Equity independently rolled; difference is a check, not an input |

---

## 4. Helper-column requirements (mandatory pattern)

Prefer short local columns over nested cross-sheet formulas.

| Calc area | Retrieve into helper columns first | Then local arithmetic |
|---|---|---|
| 19A | Selected purchase qty, price, yield | Usable qty; cost / usable unit |
| 19B / 19 | Consumption qty, unit, conversion, unit cost | Normalized qty; extended cost; batch / output unit |
| 17 | Component qty, requested/approved selling qty, yield, gross production, opening FG | Physical demand; sellable; shortages; disposal; closing |
| 18 | Default price, price basis, override, tax rate, discount, approved qty, feasibility flag | Net/gross prices; revenues; tax; invoice |
| 20 | Wage, burden, employees, hours, **Repetitions**, driver qty | Paid hours; loaded cost; allocation % |
| 21 | Rate, driver qty, fixed amount, capacity, **mfg dep from 25** | Incurred; allocation rate; allocated/unallocated |
| 22 | DM/DL/OH/pack components | Gross & sellable UPC; forecast unit cost |
| 23 | Unit costs, qtys, issue rates | Sold, disposal, recon identity |
| 27 | Opening qty/value, receipt qty/cost, consumption qty | Available; WA rate; closing |
| 26 | Opening principal, rate, schedule inputs, fee treatment | Interest; payment split; closing; fee recognition |

---

## 5. Aggregation keys

| Output need | Aggregate from | Keys |
|---|---|---|
| Physical consumption | 17-A/B | Scenario, Pool, Product, Month |
| Revenue | 18 | Scenario, Month, Channel, Activity, SKU |
| COGS | 23-D | Scenario, Month (+ Product/Pool bridges) |
| Payroll | 20-B/C | Scenario, Month, Classification, Session |
| Inventory | 27-A | Month, Material |
| P&L | 29 links | Month → Annual sum |
| BS | 31 links | Month end / YE end |
| Activity profitability | 32 | Activity ID (multi-day pools aggregate here) |
| Scenarios | 35 | Scenario vs Base metrics |

Scenario ID is part of calculation keys wherever plans differ by scenario. Masters are shared unless an explicit scenario override / effective-dated record exists.

### Stage 2 calculation-grain contract (v1.2 — owner review)

Three distinct levels (do not mix):

| Level | Unique key | Recognition rule |
|---|---|---|
| **Transaction** | Sales Plan ID / Production Plan ID / Shift ID / Purchase Plan ID / Production Session ID | Each transaction or incurred cost recognized **exactly once** |
| **Operational** | Scenario × Month × Supply Pool × Physical Product | Aggregate compatible production before gross/sellable/demand/sold/waste/mfg cost/Forecast UPC. Split/merge of identical DATA records must not change results |
| **Monthly financial** | Scenario × Month × Material (inventory); Scenario × Month × Cost Pool (OH); Scenario × Month (totals) | No summing unrelated periods, scenarios, or cost pools. Monthly fixed OH once per cost pool (not once per supply pool) |

Quantity reconciliation uses the **union** of active demand keys and active supply keys. Demand without a production row remains visible and fails feasibility.

Inventory WA uses opening qty **and** opening value; closing rolls to next month’s opening. Prefer transparent composite-key helper columns + SUMIFS/COUNTIFS/XLOOKUP.

Authoritative remediation text: `docs/stage-2-v1.2-completion-gate.md`.

### Stage 2 grain completion (v1.3)

v1.2 left cross-pool DL/pack duplication, non-month-aware explosion, hardcoded M2 schedule zeros, shared-session omission, and weak readiness. v1.3 completes the grain contract:

| Domain | v1.3 grain rule |
|---|---|
| Payroll → UPC DL | Shift loaded once; Table G allocates to **OpKey** by product×month (or session×month) gross share; UPC XLOOKUP by OpKey ID |
| Production pack | OpKey sellable × month pack unit rate (never product-total repeated per pool) |
| Material / pack consume | Recipe & pack explosion keyed **Recipe/Pack × Forecast Month**; inventory consume month-filtered |
| Monthly COGS | Generic identical formulas for every month in MONTHS (2026-01/02/03) |
| Shared session | Blank product + session → allocate by month gross or Unallocated=full; never omit; INVALID if incomplete |
| Readiness | Any FAIL/INVALID/incomplete (sales, OpKeys, inventory, payroll, capacity) → NOT READY; validated revenue blank |

Per-table register: `docs/stage-2-v1.3-table-grain-register.md`. Gate: `docs/stage-2-v1.3-completion-gate.md`.

### Stage 2 Final integration (v1.4)

v1.3 left purchase receipt valuation averaging, month-wide session payroll mix, Register Hit false FAIL, and incomplete critical readiness/recon. Final v1.4:

| Domain | v1.4 rule |
|---|---|
| Purchase → inventory | **Purchase Transaction Calc** values each purchase; SUMIFS Receipt Qty+Value into Scenario×Month×Material; WA = (OpenVal+ReceiptVal)/(OpenQty+ReceiptQty); no silent MUC |
| Session payroll | PP **Production Session ID** ↔ Shift Session ID; session-only → share among session participants only |
| Demand coverage | `COUNTIFS(Validation,"OK",RegisterHit,0)` — empty rows ignored |
| Readiness | ANY CRITICAL Model Check FAIL → Overall INVALID; validated revenue blank |
| Mfg recon | Independent source (ingredient consume + prod pack + payroll + OH) ↔ sold+disposal+unalloc/unabsorbed+FG close |

Register: `docs/stage-2-final-v1.4-table-grain-register.md`. Gate: `docs/stage-2-final-v1.4-completion-gate.md`.

### Stage 3 v1.0 financial statements

| Domain | Stage 3 rule |
|---|---|
| Payroll init | Table G0 = PP/session×OpKey; product-specific denom = product-session gross; Table G SUMIFS all sessions |
| Overflow | Unconsumed DATA beyond CALC capacity checked via `SUMPRODUCT(LEN)`; sparse active → FAIL |
| CAPEX → OH | 25 monthly mfg dep feeds 21 (fixture non-mfg asset → 0) |
| OPEX / Debt / Tax | 24 / 26 / 28 before statements |
| WC AR/AP | Channel settlement lag → collection month; purchase payment lag (fixture 0) |
| Statements | 29←18/23/24/25/26; 30 indirect CF; 31 BS from CF/WC/CAPEX/Debt/equity roll — no plugs |
| Naming | Financing sheet `15F_Financing Plan` (15_Operational Keys retained) |

Gate: `docs/stage-3-v1.0-completion-gate.md`.

### Stage 3 v1.1 schedule integration

| Domain | v1.1 rule |
|---|---|
| OPEX | 13 plan grain → 24 monthly; Confirm Recurring no double-count; overrides; Selling/Admin payroll from 20 |
| CAPEX | Residual floor; purchase month ≠ in-service; Active; Cost Pool ID |
| Mfg dep | 25→21 by Cost Pool×Month SUMIFS; unalloc+COGS once; CF add-back = mfg+non-mfg once |
| AR/AP | Generic lag via forecast calendar; Close=Open+Invoices−Collections / Open+Purch−Payments |
| Openings | 16 accounts feed CF/WC/Debt/CAPEX/Equity; opening BS identity |
| Debt | Active; fee on draw; over-repay INVALID |
| Tax | 28 structure from assumptions; Fixture A zero |
| Readiness | Forecast Overall Readiness gates validated revenue; Overall Financial Readiness includes BS (no circular gate) |
| Overflow | `COUNTA` on unconsumed ID ranges (formulas 1.3.4 `COUNTIFS "?*"` false-positive) |

Gate: `docs/stage-3-v1.1-completion-gate.md`.

### Stage 3 Final v1.2 financial integration

| Domain | v1.2 rule |
|---|---|
| Month Index | `07_Trading Terms` helper Month→Index→StartDate; settlement = XLOOKUP(sale_idx+lag) |
| AR/AP | Gross invoices; WITHIN/BEYOND/INVALID_TERMS; Close=Open+GrossInv−Collections; opening outstanding-balance policy |
| CF inventory | M1 ΔInv = authoritative opening materials value − closing (not assume 0 open) |
| Debt/FA openings | Loan-specific Opening Principal; asset-specific Opening Gross/AD — OA-* are control totals |
| Tax | Output from net×rate; AR gross; ΔTax Payable in CFO; income tax from P&L EBT row 14 |
| Readiness | OPERATIONAL contiguous block gates validated revenue; SCHEDULE integrity; Final FS after statements; Month+Scope fields |

Gate: `docs/stage-3-final-v1.2-completion-gate.md`.

### Stage 4 v1.0 scenario analysis

| Domain | Stage 4 rule |
|---|---|
| Tax settlement | Income/sales tax remittance via Month Index + lag (like AR); lag validated |
| Purchase tax | Nonrecoverable → inventory receipt value; recoverable outside inventory; AP gross = net×(1+rate) |
| Tax treatments | Treatment ID → rate; Price Basis Override; explicit 0 valid; inactive/neg/missing INVALID |
| Scenarios | Active Scenario (`01!D5`) filters OPEX; Upside/Downside inherit Base sales/prod; one FS engine |
| Analyses | 32←18/23/24/29; 33←29–31/26; 34←30/31 + min cash; 35←scenario SUMIFS + selected FS |
| Funding | Shortfall displayed only — no automatic borrowing/equity |

Gate: `docs/stage-4-v1.0-completion-gate.md`.

---

## 6. Compliance with original hierarchy

```text
02 Materials (entity + effective prices)
  → 19A Material Unit Cost
    → 19B Component Cost
      → 19 DM (standard finished)
        → 20 Standard DL + 21 standard OH drivers
          → 22 UPC (physical → SKU)
            → 23 COGS (forecast path via 17 + 25 + 27 + 22-C)
```

This preserves the original visible progression while adding the explicit Component Cost stage and the required upstream asset-depreciation dependency for forecast OH.
