# Stage 2 v1.2 — Independent Acceptance Results

**Engine:** formulas 1.3.4  
**Workbook:** `Atelier_Mochi_Reference_Model_V2_Stage2_v1.2.xlsx`  
**SHA-256:** `87711ea864acd9eb911164d4b185e874c6be64a79d68681d53d903703f404850`  
**Size:** 193332 bytes  
**Generated (UTC):** 2026-12-02T09:30:54Z  

## Baseline Fixture A M1

| Metric | Expected | Actual | Result |
|---|---:|---:|---|
| Draft / Validated Revenue | 374 | 374 | PASS |
| Sold-product manufacturing cost | 229.822222 | 229.822222 | PASS |
| Unsold FG disposal | 41.177778 | 41.177778 | PASS |
| Unallocated fixed OH | 10 | 10 | PASS |
| Unabsorbed mfg (zero sellable) | 0 | 0 | PASS |
| Sale-stage packaging | 7 | 7 | PASS |
| Total manufacturing cost incurred | 281 | 281 | PASS |
| Total COGS | 288 | 288 | PASS |
| Gross Profit (validated) | 86 | 86 | PASS |
| Planned payroll | 110 | 110 | PASS |
| Feasibility | PASS | PASS | PASS |

## Release-blocking mutations (§11 core)

| Test | Expected | Actual | Result |
|---|---|---|---|
| Split STR production 60→30+30 | COGS 288; incurred 281 | 288; 281 | PASS |
| Zero M1 prod+sales (shifts+FOH remain) | Payroll 110; COGS 170; incurred 170 | 110; 170; 170 | PASS |
| M2 STR sale qty1, no production | Feasibility FAIL; validated blank | FAIL; blank | PASS |
| Opening MAT-FRUIT 60 qty / $60 value + purch 60 | WA issue 0.80; avail 120 / $96; COGS 300 | 0.80; 120; 96; 300 | PASS |
| Employer burden 0%→10% | Payroll 121; COGS 299 | 121; 299 | PASS |

## Remaining limitations

- Multi-month recipe explosion not fully generalized (Fixture A M1-attributed consumption).
- Shared-session multi-product driver stubbed for DEMO (session ID + payroll identity present).
- Manufacturing depreciation explicitly zero.
- Microsoft Excel native recalc: NOT EVALUATED in this pass.
- Stage 3 / dashboard: not started.

**Status:** Ready for owner independent review of v1.2. Do not treat as approved until owner confirmation.
