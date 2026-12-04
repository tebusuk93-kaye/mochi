# Stage 5B v1.1 — Owner Release Report

**Status:** Delivered for owner independent review (v1.0 NOT approved).  
**Do not merge to main. No dashboard. No simultaneous scenarios. No lender-ready claim.**

## Deliverables

| Workbook | Role | SHA-256 | Size |
|---|---|---|---|
| `Atelier_Mochi_Reference_Model_V2_Stage5B_DEMO_v1.1.xlsx` | Populated DEMO Fixture A | _(pinned after commit)_ | _(pinned)_ |
| `Atelier_Mochi_Reference_Model_V2_Stage5B_Production_v1.1.xlsx` | Same architecture; DEMO numerics cleared / plans Inactive | _(pinned)_ | _(pinned)_ |

## P0 remediations

1. **Production data separation** — opening cash/capital, min cash, tax rates, FOH/OPEX rates, DEMO prices/wages/recipe qtys cleared or inactivated; `D36` → INCOMPLETE when blanks remain. DEMO stays fully populated.
2. **Dynamic forecast calendar** — `01_Assumptions!D28/D29` drive `G40:G75` month keys (EDATE/TEXT). FS headers link to calendar. Dated DATA plans do **not** auto-shift; out-of-horizon Active sales → Model Checks FAIL.
3. **Layout** — `32_Profitability` Tables B/C/D placed below 36-month Table A (no overlap). `34_Funding` peak/lowest/first shortfall use full horizon `K6:K41` / `F6:F41` below monthly block.
4. **Capacity** — practical CALC windows (Sales/Prod/Shift/Purch 40; OpKeys 48; OPEX 40; CAPEX 40; Loans 30) + Excel Tables on seeded DATA + auto_filter/freeze. Owner targets (5k/3k/…) documented for expansion without formula rewrites; huge empty Tables avoided (formulas OOM).
5. **Debt/liquidity** — contractual principal schedules retained; N/A/INCOMPLETE when incomplete; funding summaries horizon-wide.

## Freeze (DEMO M1, formulas 1.3.4)

Rev 374 / COGS 288 / NI 56; cash 876 / 1024.80 / 923.60; CM 256; BE 292.1875; ProfVal OK.

## Tests

**17 PASS / 0 FAIL / 1 NOT EVALUATED** (native Excel).  
JSON: `docs/stage5b-v11-smoke.json`

## Ask

Owner independent approval of Stage 5B DEMO_v1.1 + Production_v1.1. Not lender-ready.
