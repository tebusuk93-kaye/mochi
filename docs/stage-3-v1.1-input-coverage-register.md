# Stage 3 v1.1 — Editable Input Coverage Register

**Workbook:** `Atelier_Mochi_Reference_Model_V2_Stage3_v1.1.xlsx`  
**Status:** Post-build (updated after Stage 3 v1.1 smoke)  
**Authority:** Stage 3 v1.1 completion gate + `04_EXCEL_WORKBOOK_SPEC.md`  
**Classes:** Fully implemented | Implemented with limitations | Deferred + blocked | Not implemented

Legend: FI = Fully implemented · IL = Implemented with limitations · DB = Deferred + blocked · NI = Not implemented

---

## 13_OPEX Plan

| Input | Class | Notes |
|---|---|---|
| OPEX Plan ID / Scenario / Operating Cost ID | FI | Active Base rows drive 24_OPEX Calc |
| Forecast Month / Activity ID | FI | Month filters; activity-specific Additional rows supported |
| Driver Qty / Rate Override / Fixed Amount Override | FI | Override precedence: Fixed Amount → Qty×Rate → master |
| Plan Type: Confirm Recurring | FI | Does **not** double-count master recurring OPEX |
| Plan Type: Additional | FI | Adds to master recurring |
| Plan Type: Replacement Override | IL | Treated as Additional with fixed/rate override; full master suppression by cost-ID deferred |
| Active Status | FI | Inactive rows excluded |
| Payment Terms / Tax Treatment overrides | IL | Cash-only OPEX assumed in Fixture A; payable path documented as limitation |
| Selling / Administrative payroll → OPEX | FI | Shift Classification routes non-mfg payroll to 24; excluded from COGS DL |
| Direct Production / Indirect mfg → mfg | FI | Remains in 20_DL / COGS path |

## 06_Operating Costs (OPEX master)

| Input | Class | Notes |
|---|---|---|
| Active OPEX classification amount | FI | Recurring monthly base for Confirm Recurring |
| Inactive master rows | FI | Excluded via Active Status |
| Effective dates on master | IL | Fixture uses always-on; date-windowed master deferred |

## 14_CAPEX Plan

| Input | Class | Notes |
|---|---|---|
| Asset ID / Name / Category / Scenario | FI | |
| Purchase Date vs In-service Month | FI | Cash/acquisition month ≠ dep commencement |
| Acquisition Cost / Residual / Useful Life / Method | FI | Straight-line monthly; validations |
| Mfg / Non-mfg Usage % | FI | Must sum to 1; split dep |
| Cost Pool ID (mfg mapping) | FI | Routes mfg dep into OH by pool (not hardcoded POOL-DAIFUKU) |
| Active Status | FI | Inactive removed from schedules |
| Payment Terms / Tax / Disposal | IL | Cash-on-purchase-month default; disposal NI |
| Opening gross / opening AD for existing assets | IL | Via 16_Opening Balances FA/AD accounts; full opening-asset detail table limited |

## 15F_Financing Plan

| Input | Class | Notes |
|---|---|---|
| Loan ID / Lender / Principal / Draw Month / Rate / Term | FI | |
| Repayment Method / Grace / Interest Timing | IL | Fixture path: interest-only then custom principal; equal-payment NI |
| Custom principal schedule | FI | Drives repayments; over-repay → INVALID / not READY |
| Financing Fees + Fee Treatment | FI | Expense Immediately in draw month (approved DEMO treatment); Capitalize & Amortize IL |
| Active Status | FI | Inactive removed |
| Owner capital contrib/distrib | IL | Via Opening / Owner Financing stub; full owner schedule limited |
| Opening principal | FI | From 16_Opening Balances Debt Principal |

## 07_Trading Terms / Sales / Purchases (AR/AP)

| Input | Class | Notes |
|---|---|---|
| Channel Settlement Lag Months | FI | Generic lag via forecast calendar (0/1/2+) |
| Sales Plan settlement override | FI | Numeric override wins |
| Customer terms | IL | Channel terms primary; customer-level lag NI |
| Supplier payment lag | FI | Trading Terms supplier table + purchase override |
| Purchase payment timing | FI | Cumulative AP roll-forward |
| Horizon-end AR forced to zero | FI | **Not** forced — unpaid beyond horizon remains AR |
| OPEX/CAPEX payables | IL | Documented cash-only for Fixture A OPEX/CAPEX unless terms set |

## 16_Opening Balances

| Input | Class | Notes |
|---|---|---|
| Cash | FI | Feeds CF opening |
| Customer AR | FI | Feeds AR open + M1 ΔAR |
| Supplier AP | FI | Feeds AP open + M1 ΔAP |
| Material inventory qty/value | FI | Stage 2 WA path |
| FG opening | DB | Daifuku same-day; storable FG deferred (Stage 3 residual) |
| FA gross + Accum Dep | FI | Feeds CAPEX opening / NBV |
| Debt principal | FI | Feeds Debt Calc opening |
| Contributed Capital / RE | FI | Feeds BS equity; no plug |
| Tax recoverable/payable | IL | Structure present; Fixture A zero |
| Opening BS identity check | FI | Model Checks CRITICAL |

## 28_Tax / Assumptions

| Input | Class | Notes |
|---|---|---|
| Zero-tax Fixture A | FI | Unchanged net/tax/payable = 0 |
| Inclusive / exclusive price basis | FI | Revenue Calc net+tax; nonzero-tax smoke fixture |
| Output tax / recoverable input / remittance timing | IL | Sales tax schedule with remittance lag; purchase tax recoverability simplified |
| Income tax assumptions | IL | Configurable rate on EBT (default 0); deferred tax NI |

## Readiness / Capacity

| Input / Check | Class | Notes |
|---|---|---|
| Sparse Sales/Prod/Shift/Purch/OpKey overflow | FI | COUNTIFS / LEN helpers (no brittle SUMPRODUCT overflow) |
| CAPEX / Loan / Custom repay / OPEX Plan capacity | FI | Overflow pad + CRITICAL FAIL |
| Trading terms capacity | IL | Fixed small term tables; exhaustion flagged |
| BS imbalance → not READY | FI | Monthly + overall FS readiness |
| Formula errors / blank validated revenue | FI | Blank ≠ zero via N()/IFERROR; readiness FAIL |
| Invalid debt / CAPEX / OPEX validation | FI | CRITICAL → Overall INVALID |

## Deferred (Stage 4/5 / residual)

| Item | Class |
|---|---|
| Multi-scenario (non-Base) | DB |
| Native Excel Tables / capacity polish | DB |
| Full equal-payment amortization & current-portion horizon math | DB |
| Storable FG carry-forward products | DB |
| Component inventory | DB |

---

*Updated after Stage 3 v1.1 build. Classes reflect formula-driven workbook behaviour verified by smoke (formulas 1.3.4).*
