# Atelier Mochi Management Platform — Phase 3

Planning workspace for the V3 v1.1 financial model. The Excel workbook remains the export and reconciliation authority.

## What the application does

- Import DEMO and Production V3 v1.1 workbooks
- Edit operating plans, master data and financial inputs, including previously unsupported finance tables
- Recalculate live standard cost, operational economics, statements, cash flow, funding and scenario comparison
- Persist the workspace across reloads
- Export a complete compatible V3 v1.1 `.xlsx` by updating editable DATA cells only

Accounting profit is not cash generation. Break-even revenue follows the workbook. Break-even sales quantity remains Unavailable. Full financial parity is not declared.

## Local run

```bash
npm install
env -u DATABASE_URL npm run dev
```

Open http://localhost:3000

## Tests

```bash
npm test
npx tsx tests/reconcile-phase3.ts /path/to/recalculated.xlsx
```
