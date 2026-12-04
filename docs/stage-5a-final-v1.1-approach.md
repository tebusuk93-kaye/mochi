# Stage 5A Final v1.1 — Independent Scenario Approach

**Status:** Implementation approach (P0 release blocker)  
**Constraint:** Do not rebuild Stage 1–3 FS; do not expand to 36 months; no dashboard.

## Problem

v1.0 `35_Scenarios` used Active-Scenario FS mirrors / equal-qty heuristics. Changing Active Scenario changed comparison results; Upside-only price overrides did not appear under Base-selected comparison.

## Chosen approach

**Formula-generated scenario-specific result blocks + scenario-dimensional line calcs**, sharing masters:

1. **Line grain (always-on for comparison)**  
   - `18_Revenue Calc`: add Comparison Line Revenue = qty × effective price for every Active sales plan row (no `01!D5` gate). Company FS revenue column stays Active-scoped.  
   - `23_COGS` bridge: OpKey inheritance keyed by **sales-line scenario** (own OpKeys if Active, else Base). Add Comparison Status OK for Active sales with numeric costs (independent of Active Scenario). Company bridge OK remains Active-scoped so FS COGS does not double-count.

2. **Per-scenario FS result blocks (`35S_Scenario Engine`)**  
   One Python emitter writes Base / Upside / Downside blocks from the same template. Each block hardcodes its Scenario ID (never reads `01!D5` for its own math). Block retrieves:  
   - Revenue = SUMIFS comparison line revenue by scenario × comparison month  
   - COGS = SUMIFS bridge sold mfg+pack by scenario Comparison Status + ops-inherited disposal/unalloc (Base OpKey grain when scenario has no Active OpKeys)  
   - OPEX = ISNUMBER override path (0≠blank), scenario-scoped  
   - Dep / interest / fees / tax from scenario-resolved CAPEX/debt/tax schedules with inheritance  
   - NI via full P&L stack (not Rev−COGS−OPEX shortcut)  
   - Closing cash / key BS checks where schedule-complete; else N/A  

3. **`35_Scenarios` comparison** retrieves only completed block results. Changing Active Scenario must not change any scenario’s block outputs. Selected-scenario FS links remain for recon to `29–31` only.

## P1 cost behaviour

Fixed payroll / FOH / OPEX from **source incurred** schedules (shifts, OH pools, OPEX plan), not allocation-only UPC remnants. Unallocated/unabsorbed recognized once. CM − fixed − non-mfg depr reconciles to OP. Baseline CM fixture retained.

## Deferred

Full scenario-dimensional inventory/quantity engine for divergent production grains beyond inheritance; 12-month contractual maturity (5B); native Excel.
