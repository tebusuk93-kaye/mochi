# Stage 4 v1.1 Build Notes

## Artifacts

| Path | Role |
|---|---|
| `build_stage4_v11.py` | Workbook builder (from v10) |
| `stage4_v11_fs.py` | FS extensions: scenario CAPEX/Debt, settlement Active+unique, Downside DEMO |
| `stage4_v11_analysis.py` | 32–35 profitability / ratios / funding / scenarios |
| `run_stage4_v11_smoke.py` | §10 smoke on actual XLSX (formulas 1.3.4) |
| `Atelier_Mochi_Reference_Model_V2_Stage4_v1.1.xlsx` | Deliverable |

## Build

```bash
cd reference-model && python3 build_stage4_v11.py
python3 run_stage4_v11_smoke.py
```

Builder also copies workbook to the project store `reference-model/` and `artifacts/`.

## Colour / layer

DATA inputs `#0000FF`; CALC `#008000`; OUTPUT `#000000`. Prefer XLOOKUP / SUMIFS / COUNTIFS.

## Remediation notes (v1.1 vs v1.0)

1. Sales COGS bridge on `23_COGS Calc` Table D — replaces revenue-share SKU allocation on 32.
2. OpKey in-scope requires Active Status; Inactive Upside/Downside OpKeys inherit Base ops.
3. Sales OpKey composite uses effective OpKey scenario (inherit Base when no Active scenario OpKeys).
4. Purchase txn Active Flag uses plan Scenario ID, not inventory remapped `Base` column.
5. Settlement month formula guards `ISNUMBER` before `INT` (formulas 1.3.4 AND short-circuit).
6. AR/AP empty `A=0` rows skipped; monthly AR validation detects INVALID + ISERROR.

## Smoke JSON

`/tmp/stage4_v11_smoke.json` — **19 PASS / 0 FAIL / 1 NOT EVALUATED**, `all_blocking_pass: true` (2026-12-03T05:00:22Z).
