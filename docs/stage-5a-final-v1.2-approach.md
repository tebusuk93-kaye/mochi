# Stage 5A Final v1.2 — Independent Scenario Instances

**Problem (v1.1):** `35S` COGS pulled Active-scoped residuals/UPC (incl. DL). Upside shift +$20 contaminated all scenarios when Upside Active; invisible when Base Active.

## Approach

Formula-generated **independent scenario instances** in `35S_Scenario Engine` from one emitter + shared masters. Each block hardcodes Scenario ID (never `01!D5`).

### Per-scenario cost identity (no Active DL)

1. **Payroll_S** — direct from `11_Shift Plan` × wage history for S’s effective shifts (inheritance). No `20_DL` Active filter.
2. **NonDL_S** — `22_UPC` DM+VOH+FOH+prod pack (cols H/J/K/L only; **excludes DL**) for S’s effective OpKeys/month + unalloc FOH (OH pools) + sale pack from bridge Comparison Status for S.
3. **COGS_S = NonDL_S + Payroll_S** — genuine parts; payroll never taken from Active-scoped UPC/DL.

UPC NonDL is quantity/material/OH-driven; equal inherited PP ⇒ stable NonDL across Active selections. Only Payroll_S differs for the +$20 Upside shift test.

### P&L / CF / BS

Each block builds full month stack for Comparison Month (all 3 forecast months supported via month input): Rev, COGS, GP, OPEX, Non-mfg Dep, Interest, Fees, Tax, NI from scenario-resolved schedules (CAPEX plan / financing plan formulas with S inheritance — not hardcoded 0). Mini CF (NI + dep − CAPEX ± draws/principal) and closing cash from opening + CF. BS completeness flagged; maturity remains INCOMPLETE until 5B.

### Company FS

`29–31` remain Active presentation. Comparison must not change when Active changes.

### SKU recon

Bridge direct comparison month-filtered; FAIL wires into Profitability Validation.
