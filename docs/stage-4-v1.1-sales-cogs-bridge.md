# Stage 4 v1.1 — Sales-Level COGS Bridge

**Authority:** `23_COGS Calc` Table D (CALC)  
**Grain:** Scenario × Forecast Month × Sales Plan ID × SKU Composition Line  
**Rule:** No revenue-proportion allocation. Recognize each cost once. Forecast UPC from OpKey — never Standard UPC.

## Columns

| Column | Source |
|---|---|
| Sales Plan ID | 09_Sales Plan |
| Scenario ID | 09 |
| Forecast Month | 09 |
| Selling SKU | 09 |
| Physical Product | 04 composition |
| Composition qty | 04 |
| Approved selling qty | 09 |
| Physical units consumed | approved × composition qty |
| Supply Pool / Activity / Channel | 09 |
| Operational Key | Scenario\|Month\|Pool\|Product → 15 |
| Forecast UPC | 23 Table A / 22 OpKey forecast cost/sellable |
| Sold-product mfg cost | physical units × Forecast UPC |
| Sale-stage pack attributed | Table E Sale stage (SKU pack on slot 1; physical pack on matching product) |
| Direct sales cost | mfg + pack |
| Validation | OK when revenue line OK + OpKey + numeric costs |

## Baseline recon (Active=Base, M1)

| SKU | Sold mfg | Sale pack | Direct |
|---|---:|---:|---:|
| STR | 62.00 | 0 | 62.00 |
| MAT | 30.533333 | 0 | 30.533333 |
| BOX | 112.888889 | 5 | 117.888889 |
| TEA | 7.20 | 1.2 | 8.40 |
| SET | 17.20 | 0.8 | 18.00 |
| **Total** | **229.822222** | **7** | **236.822222** |

| Channel | Rev | Sold mfg | Pack | Direct |
|---|---:|---:|---:|---:|
| Retail | 194 | 116.933333 | 2 | 118.933333 |
| Wholesale | 180 | 112.888889 | 5 | 117.888889 |

**Company:** Direct 236.822222 + disposal 41.177778 + unalloc FOH 10 = COGS 288; GP 86.

## Aggregation

Analytics (32_Profitability) SUMIFS the bridge by SKU / channel / activity / month / scenario. Unallocated FOH and corporate OPEX remain company-level — not duplicated onto channels.
