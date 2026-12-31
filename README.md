# Atelier Mochi Management Platform — Phase 1

Planning workspace for the V3 v1.1 financial model. The Excel workbook remains the calculation authority.

## What Phase 1 does

- Import DEMO and Production V3 v1.1 workbooks
- Edit products, SKUs, ingredients, recipes, sales, production, shifts, purchases and assumptions
- Persist the workspace across reloads
- Export a complete compatible V3 v1.1 `.xlsx` by updating editable DATA cells only

Calculated results are shown only as an imported snapshot. After any edit they are marked stale. The application does not present a live financial recalculation.

## Local run

```bash
npm install
env -u DATABASE_URL npm run dev
```

Open http://localhost:3000

## Tests

```bash
npm test
```
