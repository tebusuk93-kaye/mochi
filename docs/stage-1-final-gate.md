# Stage 1 Final Gate — Complete P0 Remediation Instructions

This instruction clarifies the remaining Stage 1 release requirements. It does not replace the approved master specification or introduce a new architecture.

## 1. Independently verified results — preserve these

The remediated Stage 1 workbook has been independently reviewed and recalculated.

The basic standard product costing architecture is accepted.

The following numerical results have been independently reproduced:

- Mochi skin component batch cost: $1.50.
- Mochi skin component unit cost: $0.15.
- Strawberry Standard Direct Labour: $1.20.
- Strawberry Standard Sellable UPC: $3.322222.
- Matcha Standard Sellable UPC: $2.544444.
- Four-piece box Standard Selling SKU Cost: $12.233333.
- Component labour time mutation correctly updates finished-product DL and UPC.
- Packaging quantity mutations correctly update costs.
- Inactive and out-of-period supplier price records are rejected.

Do not redesign or rebuild these functioning calculation paths.

The remaining Stage 1 gate is limited to input integrity, applicable-record selection, calculation coverage, and propagation of invalid costs.

### P0-1. Propagate invalid and incomplete costs

Confirmed independent mutation:

Change `04_Products!D158` from MAT-BOX to a nonexistent material ID.

Current result:

- Packaging calculation status: INVALID.
- SKU packaging cost: $0.
- Box cost decreases from $12.233333 to $11.733333.
- Final SKU validation remains OK.

This is incorrect.

A required invalid packaging component must invalidate the complete applicable physical product or selling SKU cost.

Apply the same principle to all required ingredient, component, labour, overhead, and SKU composition inputs.

Do not silently omit invalid required records through SUMIF, SUMIFS, or IFERROR.

Validate numeric input ranges.

Confirmed additional mutation:

Changing `02_Materials!E47` from $1 to -$1 produces a negative material cost, reduces Strawberry UPC to $3.10, and returns material validation OK.

Reject negative purchase prices, invalid yields, non-positive required batch outputs, and other invalid quantities.

Distinguish valid numeric zero from missing input.

Independently verify valid zero-cost materials in a compatible spreadsheet calculation engine.

### P0-2. Complete active-status and effective-record selection

Several DATA fields are present but not used by their downstream calculations.

Confirmed failures:

- Setting `04_Products!H158` to Inactive does not exclude the box packaging composition.
- Setting `06_Operating Costs!K4` to Inactive does not exclude the fixed overhead.
- Setting `03_Recipes!K5` to Inactive does not invalidate the selected strawberry recipe.
- Setting a SKU composition record to Inactive does not exclude that composition.

Use active-status conditions consistently throughout the calculation paths.

A deliberately inactive optional record may be excluded.

A missing mandatory active record must invalidate the applicable cost.

The material price applicability calculation now considers dates, scenario and active status, but does not consider the selected Supplier ID.

Confirmed mutation:

Changing `02_Materials!E4` to another supplier leaves the selected price and material cost unchanged.

Complete the approved supplier selection methodology.

Apply the approved effective-date, version, scenario and active-status logic to recipe selection and related recipe lines.

Ensure relevant labour activity records are selected and classified correctly.

Reject ambiguous applicable records.

### P0-3. Use packaging consumption drivers

The current packaging calculation does not use the Consumption Driver field.

Changing `04_Products!G156` from Sellable to Gross leaves production packaging cost and UPC unchanged.

Distinguish:

- Packaging consumed per gross manufactured unit.
- Packaging consumed per sellable unit after inspection.
- Packaging consumed per physical unit sold.
- Packaging consumed per selling SKU.

Apply the correct driver without counting the same packaging twice.

For example, with a 90% production yield and packaging costing $0.10 per gross unit, the packaging cost per sellable unit is $0.111111.

If packaging is applied after inspection, it remains $0.10 per sellable unit.

### P0-4. Complete overhead mapping integrity

The product-to-cost-pool mapping is an improvement. Preserve it.

However:

- `21_OH Calc!A24` contains a hardcoded `POOL-DAIFUKU` identifier.
- Missing or unknown cost pools return zero overhead and OK validation.
- Inactive overhead records remain included.

Use a defined DATA-side cost pool register or a documented generic calculation-row mechanism.

Distinguish an explicit no-overhead designation from an invalid or missing mapping.

Unknown required cost pools must invalidate the applicable complete UPC.

Ensure active overhead records with invalid allocation rates cannot silently disappear from total costs.

### P0-5. Complete calculation coverage validation

The material entity capacity check has improved.

Extend the same genuine coverage validation to every relevant Stage 1 input population, especially:

- Physical products.
- Recipe headers and recipe lines.
- SKU composition.
- Packaging composition.
- Labour activity mappings.
- Cost pool mappings and operating costs.

An active record outside the supported CALC capacity must produce a critical coverage failure.

Do not use a COUNT test whose checked range cannot mathematically exceed the threshold.

Retain the approved preallocated calculation-row architecture.

Do not undertake a broad spreadsheet redesign or introduce additional worksheets merely for these fixes.

## 2. Deferred improvements — do not expand current scope

Record the following as non-blocking implementation improvements for later stages:

- Further simplification of lengthy unit-validation formulas.
- Additional grouped header formatting.
- Full native Excel Table expansion and formatting review.

These items must remain tracked and must not be forgotten during subsequent implementation.

Do not attempt to resolve them as part of the current P0 remediation unless strictly necessary for calculation correctness.

## 3. Preserve approved Excel modeling standards

Continue following the consolidated authoritative specification.

Mandatory requirements:

- Strict DATA / CALC / OUTPUT separation.
- Single source of truth for editable business inputs.
- Dedicated cross-sheet retrieval columns.
- Left-to-right calculation structures.
- Preference for basic arithmetic, XLOOKUP, and simple aggregation functions.
- Explicit intermediate calculation columns.
- Exact font colours: #0000FF, #008000, and #000000.
- Standalone Excel recalculation.
- No hardcoded derived financial outputs.
- No circular references or balancing plugs.
- No re-export requirement after editing existing inputs.

Preserve the existing 14-sheet Stage 1 architecture and functioning calculation paths.

## 4. Final release gate

Recalculate the actual corrected XLSX workbook.

Re-run all previously passing Stage 1 tests and the specific failed mutations documented above.

For each test, report:

- Test ID.
- Input cell or field.
- Baseline input.
- Mutated input.
- Expected result.
- Actual independently recalculated result.
- Affected downstream calculation cells.
- PASS / FAIL / NOT EVALUATED.
- Independent calculation environment used.

Do not claim numerical PASS based only on static formula inspection or separate Python calculations.

A calculation must not be considered correct merely because its immediate validation cell detects an error. Verify that invalid status propagates through all dependent cost calculations.

## 5. Version control and downloadable deliverables

Previous remediated SHA-256:

`96e897a0b001c29b88812fa1c5498353c28bd9e9a40e5511462fb1f5fd757a16`

After completing the five P0 corrections, regenerate under:

`Atelier_Mochi_Reference_Model_V2_Stage1_Final_v1.3.xlsx`

Do not overwrite or reuse the previous downloadable filename. Preserve the previous version for comparison and rollback.

Provide SHA-256, file size, generation timestamp, workbook version in 00_Guide, P0 summary, regression results, and remaining limitations.

### 5.1 Stage 1 Final v1.4 — regression corrections (current release)

Independent v1.3 review confirmed remaining failures in numeric domain validation, Active/effective-date applicability, zero-vs-blank SKU/Tea paths, and `CHK-COV-RA` coverage bounds.

**Do not redesign** accepted frozen calculation architecture (Material Unit Cost through packaging composition costing).

Corrected workbook (unique name; v1.3 preserved):

`Atelier_Mochi_Reference_Model_V2_Stage1_Final_v1.4.xlsx`

| Field | Value |
|---|---|
| SHA-256 | `b6a7431d5add1f409270d00260f288976b9e870c5328efb3030ac8a48a67303e` |
| Size | 109091 bytes |
| Generated (UTC) | 2026-12-02 07:48:04 |
| 00_Guide version | `Stage1_Final_v1.4` |
| Regression report | `docs/stage-1-final-v14-acceptance-results.md` |
| Independent engine | formulas 1.3.4 (Microsoft Excel not available) |
| Result | **21 / 21 PASS** (prior P0 suite + v1.4 mutations) |

v1.4 corrections only:

1. Reject invalid production yields, negative recipe/labour quantities, and negative wages; keep valid zero distinct via `ISNUMBER`.
2. Complete Active + effective-date + scenario applicability for recipe headers; Active gates for recipe lines, labour roles, standard activities, and activity mappings.
3. Prefer `ISNUMBER` over `=""` on numeric calculated costs so Tea UPC `$1.20` and single SKUs remain OK with zero packaging / zero OH.
4. Fix coverage to matching CALC capacities (`CHK-COV-RA` → `ra_first+std_labour` = `A113:A132`); prefer `COUNTIFS` with helper columns.

Deferred DEF-001..003 remain in the decision log.

## 6. Scope restriction

Limited Stage 1 final remediation only. No architecture redesign, Stage 2, financial statements, or web dashboard.

Once the five P0 items have passed independent validation, stop and await owner approval.

**v1.4 status:** Owner conditionally approved (2026-12-02). Architecture frozen as Stage 1 reference. Stage 2 authorized and delivered separately as `Atelier_Mochi_Reference_Model_V2_Stage2_v1.0.xlsx`.
