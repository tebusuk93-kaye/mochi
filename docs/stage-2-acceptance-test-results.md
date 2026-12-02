# Stage 2 Acceptance Test Results — v1.0

**Workbook:** `Atelier_Mochi_Reference_Model_V2_Stage2_v1.0.xlsx`  
**SHA-256:** `32fdc3e8c8a5989674180ed93842c97f93ce9266f1285a520df133fec7e71f91`  
**Size:** 126663 bytes  
**Generated (UTC):** 2026-12-02 08:08:51  
**00_Guide version:** `Stage2_v1.0`  
**Engine:** formulas 1.3.4 (Microsoft Excel NOT AVAILABLE)  
**Totals (this gate suite):** 5 / 5 PASS

---

## 1. Fixture A Month 1 forecast gate

| Metric | Expected | Actual | Result |
|---|---:|---:|---|
| Revenue | 374.00 | 374.00 | PASS |
| Total manufacturing cost incurred | 281.00 | 281.00 | PASS |
| Sold-product manufacturing cost | 229.822222 | 229.822222 | PASS |
| Unsold FG disposal | 41.177778 | 41.177778 | PASS |
| Unallocated FOH | 10.00 | 10.00 | PASS |
| Sale-stage packaging | 7.00 | 7.00 | PASS |
| Total COGS | 288.00 | 288.00 | PASS |
| Gross Profit | 86.00 | 86.00 | PASS |
| Mfg identity (sold+disposal+unalloc = incurred) | PASS | PASS | PASS |

Forecast cost/sellable: STR 3.10; MAT 2.544444; TEA 1.20 (from planned payroll / qty / OH — not Standard UPC).

## 2. Quantity reconciliation (POOL-M1)

| Product | Sold | Disposal | Defects | Result |
|---|---:|---:|---:|---|
| PRD-STR | 44 | 10 | 6 | PASS |
| PRD-MAT | 32 | 4 | 4 | PASS |
| PRD-TEA | 10 | 0 | 0 | PASS |

Feasibility: all PASS.

## 3. Manufacturing cost reconciliation

| Product | DM | DL | VOH | FOH | Prod pack | Allocated |
|---|---:|---:|---:|---:|---:|---:|
| STR | 60 | 60 | 12 | 30 | 5.40 | 167.40 |
| MAT | 20 | 40 | 8 | 20 | 3.60 | 91.60 |
| TEA | 2 | 10 | 0 | 0 | 0 | 12.00 |
| Unallocated FOH | | | | 10 | | |
| **Incurred** | | | | | | **281.00** |

## 4. Frozen Stage 1 baseline (still PASS)

| Metric | Expected | Actual |
|---|---:|---:|
| Skin batch / unit | 1.50 / 0.15 | match |
| STR Standard DL | 1.20 | match |
| STR / MAT / TEA Standard sellable UPC | 3.322222 / 2.544444 / 1.20 | match |
| Box Standard SKU | 12.233333 | match |

## 5. Carry-forward verification

| ID | Result | Notes |
|---|---|---|
| CF-A | PASS | Coverage uses `SUMPRODUCT((LEN>0)*Active)`; overflow Active map → result > 0 |
| CF-B | PASS | Yield override 0 → PRD-STR Validation INVALID |
| CF-C | PASS | PRC-BOX price 0 → pack extended 0; COGS 283 (valid zero path) |

## 6. Not evaluated / deferred

| Item | Status |
|---|---|
| Microsoft Excel native recalc | NOT EVALUATED (engine unavailable) |
| Fixture A Month 2 statements | NOT IN SCOPE (Stage 3) |
| Full AR/AP / OPEX / CAPEX schedules | NOT IN SCOPE (Stage 3) |
| Spec T09–T30 full mutation battery | Partial — core M1 gate + CF items run; remainder deferred with Stage 3+ |
