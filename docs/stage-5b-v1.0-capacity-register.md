# Stage 5B v1.0 Capacity Register

| Domain | CALC / DATA capacity (v1.0) | Notes |
|---|---|---|
| Forecast months | 36 | `FORECAST_START` + `HORIZON_MONTHS`; rebuild to change |
| Sales Plan / Revenue Calc | 40 | + overflow pad 20 |
| Production / Shifts / Purchases | 40 / 40 / 40 | Preallocated formula rows |
| Operational Keys | 48 | Scenario×Month×Pool×Product |
| Materials (19A window) | 50 | DATA materials capacity higher on sheet |
| Recipe lines × months | 40 × 36 | Month-aware explosion |
| Packaging × months | 40 × 36 | |
| Cost pools | 12 | × months in OH schedule |
| OPEX plan / Assets / Loans | 40 / 20 / 10 | |
| Overflow pad | 20 | Sparse overflow → CRITICAL FAIL |

**Performance:** formulas 1.3.4 full-workbook recalc ≈ 8–10 minutes on cloud agent VM (~170k cells / ~4245 formula evaluation iterations in smoke). Native Excel performance not measured.

**Extension:** Append DATA rows within capacity; if exhausted, extend preallocated CALC rows per Guide and update this register + Model Checks ranges.
