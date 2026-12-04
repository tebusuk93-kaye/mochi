# Stage 0 — Decision Log and Unresolved Business Decisions

**Status:** Stage 0 consolidated after owner review — awaiting owner approval of `docs/stage-0-closure-report.md` before Stage 1  
**Authority:** `docs/04_EXCEL_WORKBOOK_SPEC.md`  
**Classification key:** CONFIRMED | ESTIMATED | TBD | DEMO | APPROVED (design choice accepted for V2 reference model) | CONDITIONAL | DEFERRED | REVISED

Never silently treat a missing input as zero. Material changes require owner approval and an update to this log. Historical wording of earlier proposals is retained in Notes where useful; **Status** and the authoritative spec state the current operative rule.

---

## 1. Confirmed business rules

| ID | Decision | Status | Notes |
|---|---|---|---|
| D-001 | Physical products vs selling SKUs are distinct; every SKU has an explicit composition | CONFIRMED | Spec §1.3 |
| D-002 | Finished daifuku is same-day sale; unsold finished daifuku is discarded; no overnight sellable FG | CONFIRMED | Spec §1.4 |
| D-003 | Discard costs are recognized; raw materials / unused packaging / eligible intermediates may carry forward by shelf-life rules | CONFIRMED | Spec §1.4 |
| D-004 | Daifuku disposal rule is not automatically applied to beverages or all future products | CONFIRMED | Spec §1.4 |
| D-005 | Count each paid shift/session cost once; allocate rather than duplicate | CONFIRMED | Spec §1.5 |
| D-006 | Separate standard labour (pricing) from planned payroll (forecast) | CONFIRMED | Spec §1.5 |
| D-007 | CAD default reporting currency; monthly schedules are the foundation | CONFIRMED | Spec §3 |
| D-008 | Management specifies approved selling quantities; model checks feasibility; no automatic priority/pro-rata sales allocation in initial design | CONFIRMED | Spec §7; owner accepted as initial V2 policy |
| D-009 | Strict DATA / CALC / OUTPUT separation; single source of truth; left-to-right local calc; formula preference hierarchy; exact RGB colours | CONFIRMED | Spec §2 |
| D-010 | Workbook must recalculate standalone in Excel without macros, APIs or re-export | CONFIRMED | Spec §1.1 |
| D-011 | Demo data excluded from lender-ready exports unless explicitly illustrative | CONFIRMED | Spec §3, §36 |
| D-012 | Stage 0 design first; no full workbook or dashboard until owner approval of Stage 0 closure | CONFIRMED | Spec §14–15; Stage 1 waits on closure-report approval |

---

## 2. Design choices D-101–D-120 (owner Stage 0 review)

| ID | Decision (operative) | Status | Owner outcome |
|---|---|---|---|
| D-101 | 36-month forecast horizon as configurable default; start/end and fiscal year-end remain configurable | APPROVED | Approved as configurable default |
| D-102 | Monthly periodic weighted-average material inventory; separate purchase/receipt/consumption/disposal/closing qty & value; monthly WA must not conceal day-level shortages when daily records exist | APPROVED | Approved |
| D-103 | Normal-capacity FOH allocation; unallocated FOH as period expense; capacity/drivers are cost-pool specific — never a universal daifuku+tea unit | APPROVED | Approved |
| D-104 | Normal production defects absorbed into good-unit cost; unsold FG disposal separate; abnormal losses separate only when excluded from good-unit base; no double counting | APPROVED | Approved |
| D-105 | Indirect-method cash flow primary, reconciled to direct collection/payment schedules | APPROVED | Approved |
| D-106 | 39-sheet register with separate 19A Material Unit Cost and 19B Component Cost; retain 19A/19B IDs; no sheets added merely to fix broken references | APPROVED | Approved in principle |
| D-107 | Paid interest classified in operating cash flow for reference fixture / initial management reporting; external classification subject to professional review | APPROVED | Approved for initial management reporting |
| D-108 | Forecast COGS = sold manufacturing + FG disposal + abnormal loss + unallocated manufacturing + sale-stage packaging; maintain full manufacturing reconciliation | APPROVED | Approved for initial management reporting |
| D-109 | Scenarios: Base, Downside, Upside + user-defined; shared masters with explicit overrides; no unnecessary full master duplication | APPROVED | Approved |
| D-110 | Component inventory disabled initially; explode component recipes into materials; preserve extensible architecture for later component inventory | CONDITIONAL | Conditionally approved — off by default, extensible |
| D-111 | Support tax-inclusive **and** tax-exclusive price inputs via Selling Price + Price Basis + Tax Treatment ID (+ optional Sales Plan overrides). Revenue Calc derives net price, tax, and gross invoice. Inclusive → net = gross / (1+rate); exclusive → gross = net + tax. No assumed real-world tax rate/registration | REVISED → APPROVED | Revised: dual price basis (was tax-exclusive-only proposal) |
| D-112 | Financing fee treatment remains TBD; support explicit treatment field and expense or deferred-cost schedule when implemented; not confirmed as immediate expensing | DEFERRED | Deferred pending financing arrangements and accountant advice |
| D-113 | Shift Plan supports individual and grouped identical shifts with explicit **Repetitions** (numeric; =1 for individual). Total Paid Person-hours = Employees × Paid Hours per Employee per Shift × Repetitions. Allocate shared sessions once; session rent/utilities use independent session records — never count labour-role rows as kitchen sessions | REVISED → APPROVED | Revised: explicit Repetitions (was aggregate-hours-only proposal) |
| D-114 | Purpose-specific rounding: ROUNDUP for required gross whole-unit demand; ROUNDDOWN for conservative sellable whole-unit forecast; recorded actuals as entered; pack-size rounding for purchases; full precision for money; fractional only when labeled statistical/expected. Never ROUNDUP sellable output into unavailable inventory | REVISED → APPROVED | Revised: ROUNDDOWN permitted for defined sellable conservatism |
| D-115 | Made-to-order: derive required production from approved physical demand and yield; no independent contradictory production input; still subject to labour/material/capacity constraints; no sales↔production circularity | CONDITIONAL | Conditionally approved |
| D-116 | Management-approved sales remain initial policy; if approved consumption exceeds sellable supply → INVALID/NOT READY; no silent cut/redistribution. Distinguish requested-demand / draft approved-plan / validated forecast revenue. Draft may show with warnings; block lender-ready on critical feasibility failures | CONDITIONAL | Conditionally approved |
| D-117 | Standard UPC uses standard operating assumptions and normal-capacity drivers — not actual forecast volume; keep Standard and Forecast UPC separate | APPROVED | Approved |
| D-118 | Distinguish recoverable vs non-recoverable input tax; include non-recoverable in acquisition/inventory/expense once; expired/discarded materials expensed once on identifiable disposal line — not combined with FG disposal or sold consumption. External classification subject to review | CONDITIONAL | Conditionally approved |
| D-119 | Monthly financial statements authoritative. Where transaction dates and contractual terms exist, derive collection/payment dates then aggregate into months. Where only monthly planning exists, use an explicit documented monthly timing convention. WC payment-date precision is independent of supply-pool granularity — daily production planning is not required for exact payment dates | REVISED → APPROVED | Revised clarification (was “monthly buckets / mid-month not modeled”) |
| D-120 | Separate profitability measures: (1) Gross Profit; (2) Contribution Margin (variable mfg/pack/fulfilment/selling); (3) Activity Contribution after Direct Fixed Costs; (4) Fully Allocated Activity Profit. Classify by actual cost behaviour; include relevant waste without duplication; break-even uses CM excluding fixed costs; product/channel/activity are alternative dimensions, not additive company totals | REVISED → APPROVED | Revised: multi-measure profitability (was single ambiguous Contribution Profit) |

---

## 3. Estimated assumptions (provisional until replaced)

| ID | Item | Status | Notes |
|---|---|---|---|
| E-001 | Default employer burden rate | ESTIMATED | Placeholder in Assumptions until payroll facts confirmed |
| E-002 | Default production yield | ESTIMATED | Overridable per product/plan |
| E-003 | Payment processor fee % / fixed fee | ESTIMATED | Pending real contracts |
| E-004 | Customer credit days / supplier payment days / settlement days | ESTIMATED | Pending trading terms |
| E-005 | Sales tax rates and recoverability | ESTIMATED | Pending registration confirmation |
| E-006 | Kitchen rent, utilities and related OH rates | ESTIMATED | Pending contracts |
| E-007 | Indicative wages used only in DEMO fixture ($20/hr, 0% burden) | DEMO | Not actual wages |

---

## 4. TBD — resolution / deferral policy (T-001–T-020)

Actual business data is **not** required before building the reference workbook. DEMO inputs may be used for deterministic tests. Never convert TBD into confirmed zeros. Actual vs estimated vs DEMO must remain separately classified.

| ID | Topic | Operative resolution / deferral |
|---|---|---|
| T-001 | Legal entity type | Support configurable entity type; actual legal structure remains TBD |
| T-002 | Tax registration / classifications | Support configurable registration, classifications, rates, recoverability; actual tax treatment remains TBD |
| T-003 | Wage rates, roles, burden | Actual values remain TBD until supplied; structure implemented with DEMO/estimated placeholders |
| T-004 | Kitchen / production contracts | Actual contracts/rates remain TBD |
| T-005 | Packaging configurations | Actual composition TBD; implement editable composition structure |
| T-006 | Opening balances | Actual opening pack remains TBD |
| T-007 | Funding / loan terms | Actual financing uncommitted/unknown; do not assume an approved loan |
| T-008 | Settlement / AR terms | Actual terms remain TBD |
| T-009 | Shared-session allocation drivers | Support cost-pool-specific drivers: standard task hours, planned hours, kitchen hours, sessions, appropriate physical quantities |
| T-010 | Non-daifuku FG inventory | Configurable inventory policy by physical product |
| T-011 | Component inventory | Disabled initially; architecture remains extensible (D-110) |
| T-012 | Price tax convention | Dual inclusive/exclusive support per revised D-111 |
| T-013 | Fiscal year-end / forecast start | Remain configurable |
| T-014 | Actual/forecast cutoff | Clearly defined last finalized actual month; forecast begins after cutoff; preserve original budgets separately; never add actual + forecast for same period |
| T-015 | Minimum desired cash | Editable assumption; actual planning amount TBD |
| T-016 | Depreciation convention | Monthly straight-line as initial reference; configurable useful life, residual, in-service dates |
| T-017 | Financing fee treatment | Remains TBD (D-112); explicit treatment field when implemented |
| T-018 | Channel default price rule | Channel Price Table on Products sheet: SKU ID, Channel ID, price basis, effective dates, default price; transaction overrides explicit |
| T-019 | Multi-day event pools | Separate daily supply pools per selling day; aggregate profitability by Activity ID |
| T-020 | External CoA mapping | Subject to later professional review |

---

## 5. Inconsistencies I-001–I-012 — resolution status

| ID | Finding | Resolution status |
|---|---|---|
| I-001 | Spec §1.6 listed management-approved sales as proposed while §7 stated it as initial policy | **RESOLVED** — accepted as initial V2 policy (D-008 / D-116) |
| I-002 | Original Material unit cost unit label `g/CAD` inverted | **RESOLVED** — CAD per applicable usable base unit in 19A |
| I-003 | Original “Quantity needed for 10pc” hardcoded batch size | **RESOLVED** — dynamic Standard Batch Output Qty on Recipe Headers |
| I-004 | Approved RGB vs original theme colours | **RESOLVED** — exact RGB `#0000FF` / `#008000` / `#000000` control |
| I-005 | Original COGS sold+waste vs V2 extended management COGS | **RESOLVED** — preserve original hierarchy presentation; incorporate approved complete manufacturing reconciliation (D-108) |
| I-006 | 19A/19B numbering beside 19_DM | **RESOLVED** — retain 19A and 19B |
| I-007 | Daily feasibility vs monthly approximation | **RESOLVED** — daily validation required when daily data present; monthly approximations explicitly labeled; daily checks NOT EVALUATED |
| I-008 | Fixture zero tax | **RESOLVED** — DEMO only; T-001/T-002 remain open for live data |
| I-009 | Normal waste vs absorbed defects + FG disposal | **RESOLVED** — defects absorbed; unsold FG disposal separate; abnormal losses separate; no double count |
| I-010 | DATA Plans must not hold effective price/revenue | **RESOLVED** — strict DATA/CALC/OUTPUT; overrides on Plan; effective price/tax/invoice only in 18_Revenue Calc |
| I-011 | Apparent calc cycles | **RESOLVED** — genuine acyclic table-level order in `calculation-dependencies.md` (qty before valuation; CAPEX before mfg dep in OH; pre-tax before tax) |
| I-012 | Original sample recipes/IDs as business facts | **RESOLVED** — not approved assumptions; DEMO fixtures are synthetic |

---

## 6. Architectural clarifications A–D (owner-required before Stage 1)

| ID | Topic | Operative design (see supporting docs) |
|---|---|---|
| A | Native Excel table expansion | Prefer transparent **preallocated CALC rows** with documented capacity, blank inactive rows, Model Checks on exhaustion, and Guide procedure to extend. Acceptance test: add ingredient + recipe + selling SKU. No complex dynamic arrays solely for auto-expansion without approved formula-preference departure |
| B | Stable IDs and effective-dated masters | Separate entity identity from effective-dated price/wage/recipe/version records (e.g. Materials entity + Supplier Price table). Select applicable record by date + scenario; reject overlapping/ambiguous active records; keep related tables on existing worksheets where practical |
| C | Acyclic calculation order | Material requirements independent of monetary COGS; inventory issue rates from opening+receipts before valuing consumption; manufacturing depreciation before manufacturing OH finalization; processor fees from sales/terms not CF outputs; income tax from EBT not NI. Stage 2 must compute CAPEX mfg dep before completing OH, or limit Stage 2 tests to assets with no applicable mfg dep |
| D | Component recipe acceptance fixture | Keep two-month FS fixture; add separate Stage 1 fixture: synthetic component batch of 10 mochi skins costing $1.50 → $0.15/skin; consume in finished daifuku; prove batch vs unit equivalence, ingredient change, batch-output change ($0.075), scale invariance, single yield application, invalidation on bad costs/units. Expected values live only in acceptance fixtures — never hardcoded in CALC cells |

---

## 7. Stage 1 remediation clarifications

| ID | Topic | Clarification |
|---|---|---|
| R1-U | Unit compatibility | Consumption unit is compatible with base/output unit when units match, or when they share a convertible family (mass / volume / count) **and** an explicit positive conversion factor is present. Cross-family pairs (e.g. piece→kg) are INVALID even if Conversion Factor = 1. Component **batch** consumption remains a separate driver path. |
| R1-L | Component labour in Standard DL | Finished Standard Direct Labour includes rolled component manufacturing labour (batch/unit) × consumption, separate from finished assembly labour. Do not double-count that labour into forecast payroll in later stages. |
| R1-C | Capacity detection | DATA capacity must exceed CALC preallocated capacity so `COUNTA(DATA) > CALC_CAP` can detect exhaustion; coverage checks count active DATA IDs beyond the CALC window. |

### Deferred non-blocking improvements (Final Gate §2 — later stages)

| ID | Topic | Status |
|---|---|---|
| DEF-001 | Further simplification of lengthy unit-validation formulas | Deferred |
| DEF-002 | Additional grouped header formatting | Deferred |
| DEF-003 | Full native Excel Table expansion and formatting review | Deferred |

Authoritative Final Gate text: `docs/stage-1-final-gate.md`.  
**Stage 1 reference (frozen):** `Atelier_Mochi_Reference_Model_V2_Stage1_Final_v1.4.xlsx` — owner conditional approval 2026-12-02; do not redesign.

### Stage 1 → Stage 2 carry-forward verification (limited — not a redesign)

| ID | Topic | Owner finding | Stage 2 action |
|---|---|---|---|
| CF-A | Coverage `COUNTIFS` nonblank criterion | `?*` returned 0 for an active overflow in artifact_tool; `<>` / exact ID returned 1 | Verify in Excel when available; use a compatible transparent nonblank criterion (prefer helper flag or `SUMPRODUCT`/`LEN`) — minimal fix only |
| CF-B | Production yield override = 0% | Must be INVALID, not treated as blank → default yield | Verify at Stage 2 init; minimal fix if needed |
| CF-C | Zero-cost packaging material | Explicit $0 pack cost must remain valid numeric zero (not INVALID SKU) | Verify at Stage 2 init; minimal fix if needed |

Stage 2 regression checklist must include CF-A, CF-B, CF-C plus Fixture A M1 gate and Stage 1 frozen baseline re-run.

### Stage 2 v1.0 review → v1.1 completion (owner 2026-12-02)

| ID | Topic | Clarification |
|---|---|---|
| S2-G | Generic forecast | Forecast CALC must not hardcode DEMO product/recipe/pack/OH IDs or single-month fixture pairings. Reuse Stage 1 masters. |
| S2-S | Sales/qty | SKU-driven demand expansion; Active sales; channel/effective prices; pool-safe feasibility |
| S2-I | Inventory | Recipe explosion → consumption; receipts; WA issue; shortages; DM from issue×qty not Std DM×gross alone |
| S2-P | Pack/payroll/OH | Packaging Composition drivers; effective-dated wages + burden; Operating Cost Master rates/pools |
| S2-R | Recon / readiness | Qty & mfg identities; draft vs validated revenue; zero production still recognizes incurred payroll/OH |
| S2-C | Coverage | Multi-period/pool; capacity FAIL not silent omit |

Authoritative completion text: `docs/stage-2-v1.1-completion-gate.md`. Target workbook: `Atelier_Mochi_Reference_Model_V2_Stage2_v1.1.xlsx`.

### Stage 2 v1.1 review → v1.2 grain + integration (owner 2026-12-02)

| ID | Topic | Clarification |
|---|---|---|
| S2-K | Calculation grain | Transaction / Operational (Scenario×Month×Pool×Product) / Monthly financial keys; see `docs/calculation-dependencies.md` § Stage 2 grain |
| S2-X | Split invariance | Splitting/merging identical production (or sales/purchases/shifts) must not change financial results |
| S2-D | Demand without supply | Feasibility from union of demand+supply keys; missing production cannot omit demand |
| S2-W | WA inventory | Opening qty **and** value; receipts; WA issue; monthly roll-forward; Scenario×Month×Material |
| S2-Z | Zero-output COGS | Unallocated + unabsorbed mfg costs in period COGS exactly once (M1 $170 with $110 payroll + $60 FOH) |
| S2-O | OH pools | Scenario×Month×Cost Pool; monthly fixed OH once (not per supply pool) |
| S2-L | Shared sessions | Shift payroll once; allocate via Production Session; unallocated payroll separate |

Authoritative completion text: `docs/stage-2-v1.2-completion-gate.md`. Target workbook: `Atelier_Mochi_Reference_Model_V2_Stage2_v1.2.xlsx`.

### Stage 2 v1.2 review → v1.3 grain completion (owner 2026-12-02)

| ID | Topic | Clarification |
|---|---|---|
| S2-v13-P0-1 | Cross-pool once | Allocate each shift’s loaded payroll once across OpKeys by operational gross; UPC DL/pack never product×month alone |
| S2-v13-P0-2 | Monthly inventory | Recipe/pack explosion carries Scenario+Month; M2 production must not inflate M1 consume; WA issue per month |
| S2-v13-P0-3 | Generic months | Identical monthly COGS formulas for all MONTHS (incl. 2026-03); M2 baseline COGS 60 |
| S2-v13-P0-4 | Shared-session | Blank product + session must not omit cost; incurred payroll = allocated + unallocated; incomplete → INVALID |
| S2-v13-P0-5 | Readiness | Invalid/incomplete sales, missing/dup OpKeys, shortages, payroll/OH/qty failures → NOT READY; validated blank |

Authoritative completion text: `docs/stage-2-v1.3-completion-gate.md`. Target workbook: `Atelier_Mochi_Reference_Model_V2_Stage2_v1.3.xlsx`.

### Stage 2 v1.3 review → Final v1.4 integration (owner 2026-12-02)

| ID | Topic | Clarification |
|---|---|---|
| S2-v14-P0-1 | Purchase txn valuation | Value each purchase independently; aggregate Receipt Qty+Value into Scenario×Month×Material WA; no unweighted override average; no silent MUC when required price missing |
| S2-v14-P0-2 | Session-true payroll | Allocate session-only shifts only to OpKeys participating in that Production Session (PP Session ID ↔ Shift Session ID); not month-wide gross |
| S2-v14-P0-3 | Baseline readiness | Register Hit empty must not COUNTIF-as-0 false FAIL; use COUNTIFS on OK rows; baseline Overall OK + validated 374 + GP 86 |
| S2-v14-P0-4 | Critical readiness + source recon | Wire all CRITICAL Model Checks into Overall Readiness; independent source-side incurred (ingredients, prod pack, payroll, OH) vs sold+disposal+unalloc/unabsorbed+FG close; detect omit/duplicate |

Authoritative completion text: `docs/stage-2-final-v1.4-completion-gate.md`. Target workbook: `Atelier_Mochi_Reference_Model_V2_Stage2_Final_v1.4.xlsx`.

### Stage 2 Final v1.4 conditional approval → Stage 3 v1.0 (owner 2026-12-02)

| ID | Topic | Clarification |
|---|---|---|
| S2-COND | Stage 2 architecture | Conditionally approved; freeze M1 rev 374 / COGS 288 / GP 86; do not redesign Stage 1/2 |
| S3-INIT-A | Session payroll | Product-specific → product-session denominator; multi-session OpKey via Session×OpKey grain + SUMIFS |
| S3-INIT-B | Sparse overflow | COUNT/LEN active IDs in unconsumed DATA beyond CALC capacity → CRITICAL FAIL |
| S3-FS | Integrated statements | OPEX/CAPEX/Debt/AR-AP/Tax/PnL/CF/BS; use Stage 2 rev/COGS; no plugs; Fixture A M1/M2 |
| S3-15F | Sheet naming | Financing as `15F_Financing Plan` — Stage 2 keeps `15_Operational Keys` / `16_Opening Balances` |

Authoritative gate: `docs/stage-3-v1.0-completion-gate.md`. Target: `Atelier_Mochi_Reference_Model_V2_Stage3_v1.0.xlsx`.

### Stage 3 v1.1 review → Final v1.2 financial integration (owner 2026-12-02)

| ID | Topic | Clarification |
|---|---|---|
| S3-v12-P0-1 | AR/AP settlement | Month Index helper + XLOOKUP (no inline INDEX/MATCH); WITHIN/BEYOND/INVALID_TERMS; gross invoices; lags 0/1/2; unpaid beyond horizon |
| S3-v12-P0-2 | Opening inv/debt/FA | CF uses authoritative opening inventory; loan-specific opening principal; asset-specific opening gross/AD |
| S3-v12-P0-3 | Tax | Gross AR/tax liability aligned; income tax from EBT not fee row; Fixture A zero-tax unchanged |
| S3-v12-P0-4 | Input validation | Explicit 0 OPEX override; unknown OPEX ID INVALID; no residual NFA before acquisition; reject negative principal |
| S3-v12-P0-5 | Readiness layers | Operational → Schedule → Final FS; explicit Month/Scope; no circular final-gate into validated calcs; independent recons |

Authoritative gate: `docs/stage-3-final-v1.2-completion-gate.md`. Target: `Atelier_Mochi_Reference_Model_V2_Stage3_Final_v1.2.xlsx`.

### Stage 3 Final v1.2 conditional approval → Stage 4 v1.0 (owner 2026-12-02)

| ID | Topic | Clarification |
|---|---|---|
| S3-COND | Stage 3 architecture | Conditionally approved; freeze M1–M3 FS paths; do not redesign Stage 1–3 |
| S4-INIT-A | Tax settlement lag | Income/sales tax month-index settlement; lag 1 → M2 cash 1013.60 |
| S4-INIT-B | Nonrecoverable purchase tax | Include in inventory acquisition cost; recoverable separate; COGS 300.74 fixture |
| S4-INIT-C | Tax/trading terms | Price Basis Override; Tax Treatment ID; explicit 0 ≠ missing; reject neg/inactive |
| S4-INIT-D | OPEX zero / CAPEX residual | H4=0 explicit replace; residual before acquis not INVALID |
| S4-INIT-E | Genuine criticals | Fix D106 self-compare; derive OA-INV from detail; multi loan/asset regression |
| S4-AN | Analytical outputs | 32–35 profitability/ratios/funding/scenarios; one FS engine; no auto funding |

Authoritative gate: `docs/stage-4-v1.0-completion-gate.md`. Target: `Atelier_Mochi_Reference_Model_V2_Stage4_v1.0.xlsx`.

### Deferred beyond Stage 4 v1.0

| Stage | Deferred items |
|---|---|
| Stage 3 residual | FG carry-forward for storable products; equal-payment amortization |
| Stage 5 | 36-month horizon; capacity/Tables; headers/colour audit; formula simplification; full regression; DEMO vs actual; lender-ready review; native Excel evaluation |

### Stage 4 v1.1 profitability bridge remediation (2026-12-03)

| ID | Topic | Clarification |
|---|---|---|
| S4-V11-P01 | Sales COGS bridge | Authoritative CALC grain Scenario×Month×Sales×Composition; Forecast UPC; no revenue-share |
| S4-V11-P02 | SKU/channel/activity P&L | Direct costs from bridge; company recon to COGS 288; shared OH not duplicated |
| S4-V11-P03 | Price-only invariance | Selling price change must not change physical mfg costs |
| S4-V11-P04 | CM / break-even | Direct ≠ variable; fixed mfg in BE base; N/A if incomplete |
| S4-V11-P05 | Scenario inheritance | Replace-not-add; Unknown REJECT; formula comparison; CAPEX/loan scenario-scoped |
| S4-V11-GATE | Analytics validity | FS NOT READY → profitability/ratios/funding INVALID |
| S4-V11-CARRY | Stage 3 A/B | OPEX H4=0 → 0; inactive settlement → INVALID / NOT READY |

Authoritative gate: `docs/stage-4-v1.1-completion-gate.md`. Target: `Atelier_Mochi_Reference_Model_V2_Stage4_v1.1.xlsx`.

### Stage 5A analytical remediation (2026-12-03)

| ID | Topic | Clarification |
|---|---|---|
| S5A-A | CM / break-even | Genuine VC (sold+disposal−DL−alloc FOH+sale pack); fixed payroll in capacity; FOH+OPEX in fixed base; fixture VC 118 / CM 256 / BE 292.1875 / OP 56 |
| S5A-B | Simultaneous scenarios | Formula-driven Base/Upside/Downside mirror; OPEX 0≠blank consistent with P&L; no hardcoded snapshots |
| S5A-C | Month recon | Analysis Month scopes channel/activity recons; FAIL→Profitability INVALID |
| S5A-D | Ratios | Contractual current debt; DSCR no double interest; D/E N/A if equity≤0; incomplete→N/A |
| S5A-SCOPE | Out of scope | No FS rebuild; no 36-month yet; no dashboard; no merge to main; 5B/5C recorded only |

Authoritative gate: `docs/stage-5a-v1.0-completion-gate.md`.

### Stage 5A Final v1.1 (2026-12-04)

| ID | Topic | Clarification |
|---|---|---|
| S5A-FINAL-V11-P0 | Independent scenarios | 35S formula blocks + comparison line revenue/bridge; Active change must not alter comparison |
| S5A-FINAL-V11-P1 | Source fixed costs | Payroll/FOH from incurred sources; zero-output COGS 170 / fixed 200 / OP −200 |
| S5A-FINAL-V11-GATE | Stop | Owner gate; no 5B/5C/dashboard/merge |

Authoritative gate: `docs/stage-5a-final-v1.1-completion-gate.md`. Target: `Atelier_Mochi_Reference_Model_V2_Stage5A_Final_v1.1.xlsx`.
 Target: `Atelier_Mochi_Reference_Model_V2_Stage5A_v1.0.xlsx`.

---

## 8. Approval gate

- [x] Owner reviewed D-001–D-012, D-101–D-120, T-001–T-020, I-001–I-012
- [x] Authoritative docs consolidated to match owner decisions
- [x] Owner approved Stage 0; Stage 1 DEMO authorized and built
- [x] Stage 1 limited remediation completed (21/21 independent tests PASS)
- [x] Stage 1 Final v1.4 regression corrections completed (21/21 independent tests PASS)
- [x] Owner conditionally approved Stage 1 Final v1.4 (architecture freeze) and authorized Stage 2 (2026-12-02)
- [x] Stage 2 v1.0 Fixture A arithmetic accepted; **generic forecast incomplete — not approved**
- [x] Stage 2 v1.1 generic paths improved; **grain/integration incomplete — not approved**
- [x] Stage 2 v1.2 workbook delivered (grain + WA + monthly integration); **P0 grain gaps — not approved**
- [x] Stage 2 v1.3 workbook delivered (cross-pool / monthly inventory / generic months / shared-session / readiness); **final-integration P0s — not approved**
- [x] Stage 2 Final v1.4 workbook delivered; **owner conditionally approved Stage 2 architecture** and authorized Stage 3
- [x] Stage 3 v1.0 baseline FS accepted; **schedule-integration incomplete — not approved**
- [x] Stage 3 v1.1 workbook delivered (OPEX/CAPEX/mfg-dep/AR-AP/openings/debt/tax + financial readiness); **financial-integration P0s — not approved**
- [x] Stage 3 Final v1.2 workbook delivered (AR/AP month-index settlement, opening inv/debt/FA, tax gross+EBT, input validation, layered readiness)
- [x] Owner conditionally approved Stage 3 Final v1.2 and authorized Stage 4 (2026-12-02)
- [x] Stage 4 v1.0 workbook delivered (init A–E + profitability/ratios/funding/scenarios)
- [x] Stage 4 v1.1 workbook delivered (sales COGS bridge + profitability/scenario remediation)
- [x] Stage 4 Final v1.2 workbook delivered; owner conditionally approved and authorized Stage 5A only (2026-12-03)
- [x] Stage 5A v1.0 analytical remediation delivered (CM/BE, simultaneous scenarios, month recon, ratios hygiene)
- [x] Stage 5A v1.0 not approved; Stage 5A Final v1.1 delivered for owner gate
- [x] Stage 5A selected-scenario path finalized (simultaneous deferred)
- [ ] Owner independently approves Stage 5B DEMO+Production
- [x] Stage 5B Production-ready Excel delivered (awaiting owner review)
- [ ] Stage 5C polish / native Excel Tables polish as needed



## 5B. Stage 5B decisions (Production-ready Excel)

| ID | Decision | Status | Notes |
|---|---|---|---|
| D-109-REV | Simultaneous multi-scenario comparison deferred to web app; Excel uses selected Active Scenario only | APPROVED (owner scope revision) | 35S engine DISABLED; shared masters + overrides retained |
| S5B-HORIZON | Configurable 36-month horizon; forecast start documented on Assumptions; FS months horizontal + annual FY totals | IMPLEMENTED | Rebuild required to change MONTHS list |
| S5B-CAPACITY | Expanded DATA/CALC capacities; Model Checks FAIL on exhaustion/sparse overflow | IMPLEMENTED | See capacity register |
| S5B-DEMO-PROD | Two workbooks, same architecture: DEMO seeds Fixture A; Production clears/inactivates DEMO ops | IMPLEMENTED | No invented real business data in Production |
| S5B-MATURITY | Debt current/noncurrent from contractual schedule; else N/A/INCOMPLETE | IMPLEMENTED | Do not invent repayments |
| S5B-SCOPE | No dashboard; no merge to main without owner approval; stop at 5B gate | CONFIRMED | |

| S5B-V11 | Stage 5B v1.1 remediation of v1.0 rejection: Production separation, D28/D29 calendar, 32/34 layout, practical capacity+Tables, funding horizon | IMPLEMENTED | Awaiting owner review; no lender-ready claim |
