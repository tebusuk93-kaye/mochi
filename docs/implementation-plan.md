# Stage 0 — Phased Implementation Plan and Release Gates

**Status:** Stage 5B v1.0 NOT approved; Stage5B_v1.1 DEMO+Production remediation delivered. Simultaneous scenarios deferred to web (D-109-REV). Awaiting owner 5B gate review. No merge to main.  
**Authority:** Spec §14–15

---

## 1. Explicitly not in scope now

| Out of scope until Stage 0 closure approval | Reason |
|---|---|
| `reference-model/Atelier_Mochi_Reference_Model_V2.xlsx` | Workbook build is Stages 1–5 |
| Web dashboard / app UI | Spec forbids dashboard in this stage |
| Changes to any previous application, live DB or prior workbook | Isolated V2 project only |
| Claiming mutation tests PASS | No XLSX to evaluate yet |
| Treating DEMO fixture as bank-ready or real costs/wages | DEMO only |
| Requiring actual prices/wages/contracts/openings/financing to start Stage 1 | Owner: DEMO testing may begin without live business data |

**Stop condition:** Consolidated Stage 0 docs + closure report → owner approval → only then Stage 1.

---

## 2. Stage roadmap

| Stage | Scope | Build order (sheets) | Mandatory gate |
|---|---|---|---|
| **0 — Architecture** | Register, dictionary, dependencies, policies, decisions, tests, plan, closure report | Docs only | **Owner approval of closure report** |
| **1 — Standard product costing** | Materials (entity + prices), Recipes, Products (incl. Channel Price Table), Labour (roles + wage history), Operating Costs; 19A, 19B, 19 standard, 20 standard, standard OH drivers, 22 standard; preallocated CALC rows; Fixture B + Fixture C | 02–06, 19A, 19B, 19, 20-A, 21 (std drivers), 22-A/B | Independent Excel recalc of ingredient, component, batch, bundle, Fixture B, expansion tests |
| **2 — Operations & forecast COGS** | Activities, pools, sales, production, shifts (Repetitions), purchases; 17, 18 (dual price basis), 27-A issue rates, valued DM, 20-B/C, **25 before final 21**, 22-C, 23 | 07–12, 14→25 early as needed, 17, 18, 19-C, 20-B/C, 21, 22-C, 23, 27-A | Month 1 Fixture A qty/cost/waste match; monthly identities; mfg dep upstream complete or explicitly limited |
| **3 — Integrated statements** | OPEX, CAPEX completion, Debt (fee treatment field), WC completion, Tax, Opening, P&L/CF/BS | 13–16, 24–31 | Both Fixture A months match; BS balances; no plugs |
| **4 — Scenarios & analysis** | Profitability (D-120 measures), ratios, funding, scenarios, Model Checks (incl. capacity) | 32–36 | Analyses reconcile; critical checks PASS |
| **5A — Analytical remediation** | Genuine CM/BE cost behaviour; simultaneous scenario comparison; month-consistent analytical recon; ratio/current-debt/DSCR hygiene | 32–35 (analytics only; FS engine frozen) | Owner Stage 5A gate; freeze paths preserved |
| **5B — Horizon & contractual maturity** *(delivered Stage5B_v1.0)* | Expand forecast horizon toward approved 36 months; contractual debt maturity beyond short horizon; full schedule-driven current/noncurrent; native Excel regression as available | Horizon/MONTHS + 26/33/34 | Do not invent repayments; incomplete maturity → N/A until schedule complete |
| **5C — Production polish** *(not implemented)* | Formatting/colour audit; Tables/capacity proof; formula simplification; lender-ready packaging; dashboard still out of scope unless separately authorized | Full register polish | Standalone recalculating XLSX; limitations documented |
| **5 — Production-ready Excel** *(umbrella)* | 5A → 5B → 5C sequence; no dashboard in 5A/5B | See 5A–5C | Each substage gated |

### Stage 5B requirements (record only — do not implement in 5A)

1. Configurable horizon expansion (default path toward 36 months) without breaking Fixture A freeze months.
2. Contractual principal schedule covering next-12-month current portion when horizon ≥ 12; otherwise label maturity incomplete / N/A.
3. Re-validate DSCR, liquidity, and WC on the expanded schedule; no invented amortization.
4. Native Excel desktop evaluation when available.

### Stage 5C requirements (record only — do not implement in 5A)

1. Header/colour/legend audit to approved RGB; remove residual fixture-only labels where generic.
2. Capacity/Tables expansion proof and Model Checks for exhaustion.
3. Formula simplification pass (no behaviour change); lender-ready packaging notes.
4. Dashboard remains out of scope unless owner authorizes a separate track.

Each stage produces: recoverable workbook version, updated dependency map, test report, open-issues list. Do not advance without gate + owner approval. Prefer a small correct reference model before expanding the full register.

**Once Stage 0 is approved, Stage 1 focuses exclusively on the independently recalculating standard product costing reference model.**

---

## 3. Compliance demonstration (Stage 0 design)

| Requirement | How Stage 0 enforces it |
|---|---|
| Strict DATA / CALC / OUTPUT | Sheet register layers; Plans forbid revenue/payroll arithmetic; OUTPUT links only |
| Single source of truth | Dictionary marks one INPUT home per fact; overrides scoped and resolved in CALC |
| Left-to-right local calculation | Dependencies helper-column contract; forbid giant cross-sheet arithmetic |
| Formula preference | Prefer `+ - * /`, `XLOOKUP`, `SUM/SUMIF/IF`; `ROUND`/`ROUNDUP`/`ROUNDDOWN` for documented rounding; prohibit INDIRECT/OFFSET/VBA/circularity/`IFERROR(...,0)` masking |
| Original cost hierarchy | 02 → 19A → 19B → 19 → 20/21 → 22 → 23 mapping documented |
| Colour rules | Input `#0000FF`, reference `#008000`, calc `#000000` |
| No hardcoded derived outputs | Fixtures expect formula-driven results; Model Checks forbid plugs |
| Table expansion | Preallocated CALC capacity + Guide extension + capacity Model Checks (`sheet-register.md` §6) |
| Effective-dated masters | Entity vs price/wage/recipe version tables; overlap rejection |
| Acyclic calc | Table-level topological order in `calculation-dependencies.md` (CAPEX before mfg OH; qty before valuation; EBT before tax) |

### Known approved deviations / conventions

1. **39-sheet register with 19A/19B** — approved (D-106).
2. **Management COGS convention** includes unallocated manufacturing + sale packaging (D-108) — extends original sold + waste identity while preserving hierarchy presentation.
3. **Simplified DEMO BOMs** for Fixture A DM targets (not real recipes); Fixture B separately proves component recipes.
4. **Dual tax-inclusive/exclusive prices** (D-111 revised) — live rates TBD.
5. **Financing fee treatment** deferred (D-112) — field present when financing modeled; not confirmed immediate expense.
6. **Approved RGB colours** override original theme / `#00B050` variants.
7. **Preallocated CALC rows** rather than complex dynamic-array auto-expansion (clarification A).

No workbook implementation until Stage 0 closure approval.

---

## 4. Suggested Stage 1 first vertical slice

After closure-report approval, build only:

1. 00_Guide stub (colour legend + index + expansion procedure + capacity notes)
2. 02 Materials Entity + Supplier Price Records, 03 Recipes, 04 Products (minimal SKUs + Channel Price Table)
3. 19A → 19B → 19 standard DM (incl. Fixture B component recipe)
4. Minimal 22 standard physical + SKU cost
5. Preallocated CALC rows with documented capacity
6. Acceptance: mutate ingredient price and box composition (T01, T08); Fixture B assertions; Fixture C expansion path

Do **not** generate all 39 sheets in one uncontrolled pass.

---

## 5. Project file layout (target)

```text
docs/
  04_EXCEL_WORKBOOK_SPEC.md          # authoritative spec
  sheet-register.md                  # Stage 0
  data-dictionary.md                 # Stage 0
  calculation-dependencies.md        # Stage 0
  accounting-policies.md             # Stage 0
  decision-log.md                    # Stage 0
  acceptance-test-design.md          # Stage 0
  implementation-plan.md             # Stage 0
  stage-0-overview.md                # Stage 0 package index
  stage-0-closure-report.md          # Stage 0 gate for owner
  ACCEPTANCE_TEST_REPORT.md          # later stages (results)
reference/
  Financialsssss(3).xlsx
reference-model/
  Atelier_Mochi_Reference_Model_V2.xlsx   # later stages only
```

---

## 6. Owner review gate (current)

Review and approve:

1. Consolidated authoritative docs listed above
2. `stage-0-closure-report.md` (10 required items)

Only after written approval of the Stage 0 closure report should Stage 1 workbook construction begin.
