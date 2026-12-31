# Atelier Mochi Management Platform — Phase 2A

Planning workspace for the V3 v1.1 financial model. The Excel workbook remains the export and reconciliation authority.

## What the application does

- Import DEMO and Production V3 v1.1 workbooks
- Edit products, SKUs, ingredients, recipes, supplier prices, labour, operating costs, packaging, sales, production, shifts, purchases and assumptions
- Recalculate live standard product costs and product-level profitability
- Persist the workspace across reloads
- Export a complete compatible V3 v1.1 `.xlsx` by updating editable DATA cells only

Standard costs are not actual costs and not forecast costs. Forecast cost, statements and cash flow remain unavailable until those modules are independently validated. Company statement figures still come from the imported workbook snapshot and are hidden after edits.

## Local run

```bash
npm install
env -u DATABASE_URL npm run dev
```

Open http://localhost:3000

## Tests

```bash
npm test
npx tsx tests/reconcile-phase2a.ts /path/to/recalculated.xlsx
```
