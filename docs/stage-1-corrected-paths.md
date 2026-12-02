# Stage 1 Remediation — Corrected Cells and Calculation Paths

Architecture and sheet set preserved. Paths below are the remediation touchpoints.

## 1. Component labour → finished Standard DL

| Step | Sheet | Path |
|---|---|---|
| Activity time / wage | 05_Labour | Standard Activities + Wage History (effective-dated) |
| Loaded hourly | 20_DL Calc | Wage applicability → loaded rate (`ISNUMBER` burden; 0% valid) |
| Component batch labour | 20_DL Calc | Component Labour Summary: person-hours × loaded wage → **batch labour** / **unit labour** |
| Finished consumption | 20_DL Calc | Component labour on finished lines × consumption qty/unit (batch vs piece) |
| Roll-up | 20_DL Calc | Finished DL = own assembly DL + component labour extended |
| Into UPC | 22_UPC Calc | retrieves Standard DL (no duplicate labour assumption) |

Baseline: skin 0.10 ph × $20 = $2.00/batch → $0.20/skin; assembly $1.00 → **DL $1.20**.

## 2. Zero / missing / invalid numeric handling

| Concern | Where |
|---|---|
| Valid numeric zero burden | 20_DL Calc loaded wage uses `ISNUMBER`; 0 → base wage |
| Missing burden override | blank override → default employer burden from Assumptions / role |
| Zero-cost material | 19A accepts price 0 with OK when yield/qty valid |
| Missing / ambiguous price | 19A ApplicableCount ≠ 1 → INVALID (not silent 0) |
| Invalid yield / unit | 19A/19B/19 → INVALID; dependents blank/INVALID |

## 3. Packaging composition

| Field | Sheet |
|---|---|
| Composition ID, Applies To, Material ID, Stage, Driver, Qty, Status | 04_Products (Packaging Composition) |
| Material Unit Cost (link) | 22_UPC Calc pack calc table ← 19A |
| Extended = Qty × Unit Cost | 22_UPC Calc |
| Aggregate by entity / stage / driver | 22_UPC Calc → physical UPC (production/sellable) and SKU (sale-stage) |

No hardcoded MAT-WRAP / MAT-BOX identifiers in extended-cost arithmetic.

## 4. Overhead cost-pool mapping

| Step | Sheet |
|---|---|
| Operating cost / pool / normal capacity (single authoritative) | 06_Operating Costs |
| Product → pool map | 06_Operating Costs (Product Cost Pool Map) |
| Pool rates | 21_OH Calc |
| Apply via map lookup | 22_UPC Calc (no PRD-STR / PRD-MAT / PRD-STR-BATCH literals) |

## 5. Effective-dated master selection

| Master | Applicability helpers | Result |
|---|---|---|
| Supplier Price Records | 19A Table A: DateOK, ScenarioOK, ActiveOK → Applicable | Count ≠ 1 → material INVALID |
| Wage History | 20_DL wage applicability helpers | same pattern |
| As-of / scenario | 01_Assumptions | single control inputs |

## 6. Unit validation

| Check | Sheet |
|---|---|
| Cons unit vs material base unit | 19B / 19_DM — `UnitCompatible` |
| Same family (mass/vol/count) + factor > 0 | required when units differ |
| Cross-family (piece→kg) | INVALID even if factor = 1 |
| Component batch vs unit driver | 19_DM / 20_DL — batch path vs output-unit path |

## 7. Layout / colours

All CALC tables follow: Identifiers → retrieved (green) → rates/costs → intermediates → final → Validation.  
INPUT `#0000FF` · LINK `#008000` · CALC `#000000`.

## 8. Capacity / coverage

| Check | Logic |
|---|---|
| CHK-CAP-* | `COUNTA(DATA range) > CALC_CAP` → `CALC_CAPACITY_EXHAUSTED` |
| CHK-COV-* | `SUMPRODUCT((ID<>"")*(Status="Active"))` on rows beyond CALC window |
| Preallocated rows | CALC keyed to first N DATA IDs; DATA_CAP > CALC_CAP so overflow is detectable |

## 9. Model Checks vs acceptance

Fixture expected dollars live only in the independent acceptance report / runner — not in 36_Model Checks.  
Font RGB: in-model NOT EVALUATED; acceptance R1-FONT-METADATA verifies export metadata.
