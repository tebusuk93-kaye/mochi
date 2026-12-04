# Stage 5B v1.1 Capacity Register

| Domain | CALC capacity (practical) | Owner target (DATA expansion) | Notes |
|---|---|---|---|
| Forecast months | 36 | 36 | D28/D29 editable; calendar G40:G75 |
| Sales Plan | 40 | 5000 | Excel Table on seeded rows; auto_filter; overflow pad 20 |
| Production / Shifts / Purchases | 40 / 40 / 40 | 3000 / 3000 / 3000 | Same pattern |
| Operational Keys | 48 | 5000 | No blind Cartesian |
| OPEX Plan | 40 | 1000 | |
| CAPEX assets | 40 | 100 | Raised vs early v1.0 (20); further growth via Table resize |
| Financing loans | 30 | 30 | Meets target |
| Overflow pad | 20 | — | Sparse overflow → CRITICAL FAIL |

**Performance benchmark (cloud agent VM):** formulas 1.3.4 full DEMO recalc ≈ 14 minutes; ~4727 compile units. Native Excel not measured. Oversized empty Excel Tables previously OOMed the formulas engine — Tables limited to seeded DATA extent.

**Expansion without Cursor:** append rows inside Table / auto_filter range; if CALC window exhausted, extend preallocated formula rows in builder or copy pattern rows, then update Model Checks ranges + this register.
