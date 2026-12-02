# Stage 1 Final v1.4 — Regression Acceptance Results

**Workbook:** `Atelier_Mochi_Reference_Model_V2_Stage1_Final_v1.4.xlsx`  
**SHA-256:** `b6a7431d5add1f409270d00260f288976b9e870c5328efb3030ac8a48a67303e`  
**Size:** 109091 bytes  
**Generated (UTC):** 2026-12-02 07:48:04  
**00_Guide version:** `Stage1_Final_v1.4`  
**Engine:** formulas 1.3.4 (Microsoft Excel not available in this environment)  
**Totals:** 21 PASS / 0 FAIL / 0 NOT EVALUATED

Prior Final_v1.3 preserved: SHA-256 `201bf6a10f0a88dcfe6e2edcb3def08ee8f4be5aeb28a62860e117268c7121b9`.

## Regression matrix

| Test ID | Input cell / field | Baseline | Mutated | Expected | Actual | Affected | Result | Engine |
|---|---|---|---|---|---|---|---|---|
| FG-BASELINE | — | DEMO fixture | — | skin 1.50/0.15; STR DM 1.00; DL 1.20; STR UPC 3.322222; MAT UPC 2.544444; BOX 12.233333 | match | 19B/19/20/22 | PASS | formulas 1.3.4 |
| FG-BASELINE-ZERO-PATHS | — | DEMO | — | SKU-STR 3.322222 OK; SKU-MAT 2.544444 OK; SKU-TEA 1.20 OK; PRD-TEA 1.20 OK | match | 22 UPC/SKU | PASS | formulas 1.3.4 |
| P0-1-INVALID-PACK-PROP | 04_Products!D158 | MAT-BOX | MAT-DOES-NOT-EXIST | pack INVALID; SKU INVALID; total blank | match | 22 | PASS | formulas 1.3.4 |
| P0-1-NEGATIVE-PRICE | 02_Materials!E47 | 1 | -1 | 19A INVALID; PRD-STR INVALID | match | 19A→22 | PASS | formulas 1.3.4 |
| P0-1-ZERO-COST-MATERIAL | PRC-ST price | 0.50 | 0 | batch 1.00; unit 0.10 | match | 19A/19B | PASS | formulas 1.3.4 |
| P0-2-INACTIVE-PACK | 04_Products!H158 | Active | Inactive | pack N/A; BOX 11.733333 | match | 22 | PASS | formulas 1.3.4 |
| P0-2-INACTIVE-FOH | 06_Operating Costs!K4 | Active | Inactive | FOH 0; STR UPC ≈2.766667 | match | 21→22 | PASS | formulas 1.3.4 |
| P0-2-INACTIVE-RECIPE | 03_Recipes!K5 | Active | Inactive | PRD-STR INVALID | match | 22 | PASS | formulas 1.3.4 |
| P0-2-INACTIVE-SKU-COMP | 04_Products!E115 | Active | Inactive | BOX ≈5.588889 | match | 22 | PASS | formulas 1.3.4 |
| P0-2-SUPPLIER-MISMATCH | 02_Materials!E4 | SUP-DEMO | SUP-OTHER | ApplicableCount 0 | match | 19A | PASS | formulas 1.3.4 |
| P0-3-PACK-DRIVER-GROSS | 04_Products!G156 | Sellable | Gross | pack 0.111111; UPC ≈3.333333 | match | 22 | PASS | formulas 1.3.4 |
| P0-4-UNKNOWN-POOL | PCM-001 pool | POOL-DAIFUKU | POOL-UNKNOWN | PRD-STR INVALID | match | 21→22 | PASS | formulas 1.3.4 |
| P0-5-CAPACITY-COVERAGE | fill >20 materials | 10 active | 25 active | CAP exhausted / COV gap | match | 36 | PASS | formulas 1.3.4 |
| FG-PACK-QTY-BOX | 04_Products!E158 | 1 | 2 | BOX 12.733333 | match | 22 | PASS | formulas 1.3.4 |
| V14-1-YIELD-120 | 04_Products!H4 | 0.90 | 1.20 | PRD-STR INVALID (not OK @ 2.516667) | INVALID; not 2.516667 | 22 | PASS | formulas 1.3.4 |
| V14-1-NEG-QTY | 03_Recipes!G41 | 1 | -1 | DM/UPC INVALID (not −0.20 / 1.988889 OK) | INVALID | 19→22 | PASS | formulas 1.3.4 |
| V14-2-RECIPE-FROM-2090 | 03_Recipes!H5 | 2026-01-01 | 2090-01-01 | PRD-STR INVALID; UPC not unchanged | INVALID | 22 | PASS | formulas 1.3.4 |
| V14-2-INACTIVE-RECIPE-LINE | 03_Recipes!J41 | Active | Inactive | STR DM excludes fruit → 0.40 | 0.40 | 19 | PASS | formulas 1.3.4 |
| V14-2-INACTIVE-ACTIVITY | 05_Labour!H61 | Active | Inactive | STR DL excludes assembly → 0.20 | 0.20 | 20 | PASS | formulas 1.3.4 |
| V14-4-COV-RA-OVERFLOW | 05_Labour!A113 | blank | RAM-OVERFLOW Active | CHK-COV-RA FAIL/result>0 | match | 36 | PASS | formulas 1.3.4 |
| V14-4-COV-RA-RANGE | CHK-COV-RA formula | — | — | overflow A113:A132 (not A133:A132) | `COUNTIFS(...A113:A132...)` | 36 | PASS | static formula |

## Corrections shipped in v1.4

1. **Numeric domain validation** — production yield must be `>0` and `<=1`; recipe/labour quantities reject negatives; wages reject negatives; valid numeric zero remains distinct via `ISNUMBER`.
2. **Applicability** — recipe headers require Active + As-Of within Effective From/To + scenario; recipe lines, labour maps, standard activities, and roles gate inclusion.
3. **Zero-cost paths** — UPC/SKU validation uses `ISNUMBER` instead of `=""` so Tea UPC `$1.20` and single SKUs with zero sale packaging remain OK.
4. **Coverage** — `CHK-COV-RA` uses `ra_first+std_labour` (`A113:A132`) with `COUNTIFS`; added `CHK-CAP-RA`; helper capacity columns on `36_Model Checks`.

## Limitations

- Microsoft Excel not available; independent recalculation used formulas 1.3.4.
- Deferred DEF-001..003 unchanged (layout polish; native Excel Tables).
- Stopped after v1.4 corrections; no Stage 2.
