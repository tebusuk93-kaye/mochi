# Stage 2 v1.1 — Independent Acceptance Results

**Engine:** formulas 1.3.4  
**Workbook:** `Atelier_Mochi_Reference_Model_V2_Stage2_v1.1.xlsx`  
**SHA-256:** `06171675f5e2da075ee5445d0516494194e717987dc5b648514df341d7e50d2e`  
**Size:** 174519 bytes  
**Generated (UTC):** 2026-12-02T08:49:51Z  

## Baseline Fixture A M1

| Metric | Expected | Actual | Result |
|---|---:|---:|---|
| Draft / Validated Revenue | 374 | 374 | PASS |
| Sold-product manufacturing cost | 229.822222 | 229.822222 | PASS |
| Unsold FG disposal | 41.177778 | 41.177778 | PASS |
| Unallocated fixed OH | 10 | 10 | PASS |
| Sale-stage packaging | 7 | 7 | PASS |
| Total manufacturing cost incurred | 281 | 281 | PASS |
| Total COGS | 288 | 288 | PASS |
| Gross Profit (validated) | 86 | 86 | PASS |
| Planned payroll | 110 | 110 | PASS |
| M2 Unallocated FOH | 60 | 60 | PASS |
| Qty identity | PASS | PASS | PASS |
| Mfg identity (sold+disposal+unalloc FOH+unabsorbed=incurred) | PASS | PASS | PASS |
| Stage 1 STR standard UPC | 3.322222 | 3.322222 | PASS |
| Stage 1 skin batch cost | 1.5 | 1.5 | PASS |

## Mandatory mutations (§11)

| Test | Expected | Actual | Result |
|---|---|---|---|
| T1 New SP-006 SKU-STR qty1 @ $5 | Draft revenue 379 | 379 | PASS |
| T2 Inactive original STR sale (Active Status) | Draft revenue 274 | 274 | PASS |
| T3 VOH rate 0.20→0.40 | COGS 308 | 308 | PASS |
| T4 Employer burden 0%→10% | Payroll 121; COGS 299 | 121; 299 | PASS |
| T5 PK-003 box qty 1→2 | Sale pack 12; COGS 293 | 12; 293 | PASS |
| T6 MAT-FRUIT purchase → 0 | Inventory SHORTAGE | SHORTAGE | PASS |
| T7 Extra MAT-FRUIT purchase +20 | Closing inventory ↑; COGS unchanged 288 | close 20; COGS 288 | PASS |
| T8 Yield 90%→70% | STR shortage 2; feasibility FAIL; validated blank | 2; FAIL; blank | PASS |
| T9 Zero production (shifts remain) | Payroll 110; incurred 170; validated blank | 110; 170; blank | PASS |
| T10 M2 continuing FOH | Period expense 60 | 60 | PASS |
| Inactive shift SH-001 | Payroll 50 | 50 | PASS |

## Carry-forward CF-A/B/C

| ID | Mutation | Expected | Actual | Result |
|---|---|---|---|---|
| CF-A | Sales DATA beyond capacity 20 | S2-COV-SALES FAIL; SUMPRODUCT(LEN) coverage | FAIL | PASS |
| CF-B | PRD-STR yield override = 0% | Standard UPC Validation INVALID | INVALID | PASS |
| CF-C | PRC-BOX unit price = 0 | Sale-stage pack 2 (cups only); valid | 2 | PASS |

## Notes

- Active Status for sales is column M on `09_Sales Plan` (Scenario is L).
- Unabsorbed manufacturing cost (zero sellable) is recognized separately from COGS; zero-production incurred = payroll + unallocated FOH.
- Manufacturing depreciation remains explicitly zero in this Stage 2 fixture.
- Stage 2 **not** submitted for owner approval until the coordinator confirms this report; Stage 3 not started.
