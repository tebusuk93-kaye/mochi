# Stage 1 Implementation Report — Remediated Standard Product Costing

**Project:** Atelier Mochi Financial Modeling System V2  
**Gate status:** Stage 1 remediated — awaiting owner approval before Stage 2  
**Workbook:** `reference-model/Atelier_Mochi_Reference_Model_V2_Stage1.xlsx`  
**Copies:** `artifacts/Atelier_Mochi_Reference_Model_V2_Stage1.xlsx`, `/opt/cursor/artifacts/Atelier_Mochi_Reference_Model_V2_Stage1.xlsx`  
**Corrected paths:** `docs/stage-1-corrected-paths.md`

## Scope

Limited Stage 1 remediation of the approved architecture. No Stage 2, statements, dashboard, or redesign.

| Layer | Sheets (unchanged set) |
|---|---|
| CONTROL | 00_Guide, 01_Assumptions |
| DATA | 02_Materials, 03_Recipes, 04_Products, 05_Labour, 06_Operating Costs |
| CALC | 19A, 19B, 19_DM, 20_DL, 21_OH, 22_UPC |
| VALIDATION | 36_Model Checks (dynamic integrity only) |

## Remediation delivered

1. **Component labour roll-up** — 20_DL Calc maintains separate component batch/unit labour; finished Standard DL = own assembly + rolled component labour × consumption (DEMO: $1.00 + $0.20 = **$1.20**; sellable UPC ≈ **$3.322222**).
2. **Valid zero vs missing** — `ISNUMBER` / completeness checks; zero burden → loaded = base wage; missing override → default burden; zero-cost material allowed; missing/invalid costs invalidate dependents.
3. **Dynamic packaging** — composition rows with Qty × Material Unit Cost; production vs sale stage; unknown mandatory pack → INCOMPLETE.
4. **Generic OH mapping** — Product→Cost Pool map; no hardcoded PRD-STR/MAT/BATCH in UPC; tea fixture proves exclusion until mapped.
5. **Effective-dated selection** — price/wage applicability helpers (entity, scenario, date window, Active); ApplicableCount ≠ 1 → INVALID.
6. **Unit validation** — family-aware compatibility (mass/vol/count); piece→kg without same-family conversion → INVALID; batch and unit consumption paths both validated.
7. **Formula layout / colours** — Identifiers → retrieved → rates → intermediates → result → validation; INPUT `#0000FF`, LINK `#008000`, CALC `#000000`.
8. **Capacity** — DATA_CAP > CALC_CAP; `COUNTA` exhaustion + `SUMPRODUCT` coverage of active IDs beyond CALC window.
9. **Model Checks** — static DEMO $ asserts removed; font colour is export-time verification (NOT EVALUATED in-sheet).
10. **Regression** — 21 independent tests PASS (see acceptance report).

## DEMO fixture (post-remediation)

- Skin component: batch **$1.50**, unit **$0.15**
- Strawberry Standard DL **$1.20**; sellable UPC **≈ $3.322222**
- Tea has no daifuku pool mapping → OH **$0** unless mapped
- All business values classified DEMO

## Remaining limitations

1. Microsoft Excel not executed here — confirm in Excel Desktop.
2. Stage 1 only; forecast payroll double-count controls for later stages not built.
3. `formulas` engine quirks documented in acceptance report (e.g. prefer `SUMPRODUCT` over `COUNTIFS("<>")` for coverage).

## Next gate

**Stop.** Do not start Stage 2 until owner independently approves Stage 1 remediation.
