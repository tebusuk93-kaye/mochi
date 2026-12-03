# Stage 2 — Regression Checklist

**Authority:** Owner Stage 1 conditional approval + Stage 2 authorization (2026-12-02)  
**Stage 1 reference (frozen):** `Atelier_Mochi_Reference_Model_V2_Stage1_Final_v1.4.xlsx`  
**Stage 2 deliverable:** `Atelier_Mochi_Reference_Model_V2_Stage2_v1.0.xlsx`

Do not redesign Stage 1 standard costing paths. Separate Standard UPC from Forecast UPC. Forecast payroll from planned shifts only.

---

## A. Carry-forward verification (Stage 2 initialization)

| ID | Check | Expected | Result |
|---|---|---|---|
| CF-A | Coverage overflow Active ID detection without brittle `?*` | Compatible nonblank criterion returns 1 for Active overflow | **PASS** (`SUMPRODUCT`+`LEN`) |
| CF-B | `04_Products` yield override = 0 | UPC Validation INVALID (not default yield) | **PASS** |
| CF-C | Packaging material unit cost = 0 (explicit) | SKU remains OK; pack extended = 0 | **PASS** |

## B. Frozen Stage 1 baseline (must still PASS)

| Metric | Expected |
|---|---:|
| Skin batch / unit | 1.50 / 0.15 |
| Strawberry DM / DL | 1.00 / 1.20 |
| STR / MAT / TEA sellable UPC | 3.322222 / 2.544444 / 1.20 |
| Box SKU | 12.233333 |

## C. Fixture A Month 1 forecast gate

| Metric | Expected |
|---|---:|
| Revenue | 374.00 |
| Total manufacturing cost incurred | 281.00 |
| Sold-product manufacturing cost | 229.822222 |
| Unsold FG disposal | 41.177778 |
| Unallocated FOH | 10.00 |
| Sale-stage packaging | 7.00 |
| Total COGS | 288.00 |
| Gross Profit | 86.00 |

Quantity recon: STR sold 44 / unsold 10 / defects 6; MAT 32 / 4 / 4; TEA 10 / 0 / 0.  
Manufacturing dep: Stage 2 fixture explicitly **zero** (limited scope).

## D. Scope stop

No Stage 3 statements / dashboard. Await owner approval after Stage 2_v1.0.
