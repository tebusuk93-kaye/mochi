# Layout Design v1 — End-to-End User Input Workflow

**Companion to** `layout-design-v1-comparative-spec.md`.  
**Prototype ≠ engine.** This workflow describes the intended owner path; only the layout prototype sheets are illustrated in Excel.

## A. Operating sequence (full model)

1. **Open Guide** — confirm version, colour legend, readiness meaning.
2. **Assumptions** — active scenario, calendar start/horizon, burden, yield, tax rates, min cash. Missing ≠ zero.
3. **Masters (order matters for FKs)**
   1. Trading Terms (suppliers/channels/customers/tax) — or stub defaults
   2. Materials Entity + Supplier Price Records
   3. Recipes (headers then lines; name→ID assist OK)
   4. Products / SKUs / compositions / packaging
   5. Labour roles + wages + standard tasks
   6. Operating cost register
4. **Plans**
   1. Activities + Supply Pools
   2. Sales Plan (requested + approved qty; price overrides only if needed)
   3. Production Plan (gross)
   4. Shift Plan (+ sessions/allocations)
   5. Purchase Plan
   6. OPEX / CAPEX / Financing
   7. Opening Balances
5. **Review CALC outputs** (existing V2 engine) — Quantity, Revenue, 19A→UPC→COGS, WC, Tax.
6. **OUTPUT** — P&L, Cash Flow, Balance Sheet, analyses.
7. **Model Checks** — clear INVALID / INCOMPLETE before treating as forecast.

## B. Prototype path (illustrative DEMO)

```
Ingredients Master  →  Material Unit Cost  →  Recipe Master
        →  Unit Production Cost  →  Sales Plan  →  COGS
```

Owner actions on prototype:

| Step | Sheet | Action |
|---|---|---|
| 1 | Ingredients Master | Enter name, ID, qty/batch, price/batch (blue) |
| 2 | Material Unit Cost | Observe green retrievals + black unit cost |
| 3 | Recipe Master | Enter recipe ID/name, component type, component name, qty; ID resolves green |
| 4 | Unit Production Cost | Review grouped /unit costs (illustrative) |
| 5 | Sales Plan | Enter month, channel, SKU, approved qty (blue) |
| 6 | COGS | Trace UPC → sold → pack → waste → COGS |

## C. What not to do

- Do not treat this prototype as Production readiness.
- Do not migrate 41 sheets or alter capacities/policies in this gate.
- Do not build a dashboard.
- Do not compare mutation seeds (multi-month / four-flavour) to Fixture A expects.
