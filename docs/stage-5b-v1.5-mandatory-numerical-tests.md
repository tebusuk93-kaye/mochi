# Stage 5B v1.5 — 14 Mandatory Numerical Tests

**Engine attempted:** formulas 1.3.4 on actual DEMO_v1.5.xlsx  
**Native MS Excel:** unavailable in this environment  
**Full live recalc:** SIGKILL / OOM (~15Gi memcg) after restore of recipe/pack ×month — **NOT EVALUATED** (never PASS; no Python substitute)

Owner-side Excel procedure when desktop Excel is available:
1. Open `Atelier_Mochi_Reference_Model_V2_Stage5B_DEMO_v1.5.xlsx` and force full recalc (Formulas → Calculate Now).
2. Confirm `01_Assumptions!D5=Base`, `D28=2026-01-01`, `D29=36`.
3. Record cells below; PASS only if expected matches within $0.01 money / exact qty.

| # | Test | Cells | Expected | Actual (this env) | Result |
|---|---|---|---|---|---|
| 1 | M1 Revenue | `29_P&L!B4` | 374 | NE (engine OOM) | **NE** |
| 2 | M1 COGS | `29_P&L!B5` | 288 | NE | **NE** |
| 3 | M1 GP | `29_P&L!B6` | 86 | NE | **NE** |
| 4 | M1 NI | `29_P&L!B16` | 56 | NE | **NE** |
| 5 | M1 Cash | `31_Balance Sheet!B4` | 876 | NE | **NE** |
| 6 | M2 Cash | `31_Balance Sheet!C4` | 1024.80 | NE | **NE** |
| 7 | M3 Cash | `31_Balance Sheet!D4` | 923.60 | NE | **NE** |
| 8 | Fixture SKU-BOX | `04_Products!D115:D116` + Active comps | 2 STR + 2 MAT | 2 STR + 2 MAT (structural) | **PASS*** |
| 9 | Month consume criterion | `27_WC Calc` Inventory col I/J | SUMIFS includes forecast month | month `$H$`/`$I$` present | **PASS*** |
| 10 | Zero-production month consume | Inventory I for month with 0 PP | 0 recipe consume | NE live | **NE** |
| 11 | Different qty months (3) | Inventory I across 3 months | scales with production | NE live | **NE** |
| 12 | XLOOKUP dims | Qty/COGS composition XLOOKUP | lookup=return height | 0 mismatches | **PASS*** |
| 13 | COGS recon B57:C57 | `32_Profitability!B57:C57` | XLOOKUP rows ~800–830 | `$A$800:$A$830` | **PASS*** |
| 14 | Incomplete debt ≠ 0 | `34_Funding` / debt window | INCOMPLETE not N()→0 | structural formulas retained | **PASS*** |

\*Structural/formula-presence PASS on actual XLSX — not a live numeric engine PASS.

**Smoke aggregate:** 38 PASS / 0 FAIL / 7 NE (`docs/stage5b-v15-smoke.json`).
