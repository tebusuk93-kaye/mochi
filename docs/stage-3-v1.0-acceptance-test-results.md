# Stage 3 v1.0 Acceptance Test Results

**Workbook:** `reference-model/Atelier_Mochi_Reference_Model_V2_Stage3_v1.0.xlsx`  
**Engine:** formulas 1.3.4 (actual XLSX recalculation)  
**Tolerance:** $0.02 money  
**Generated UTC:** see smoke JSON  

## Smoke table

| # | Case | Result |
|---|---|---|
| 1 | Stage 2 baseline freeze (rev 374 / COGS 288 / GP 86 / readiness OK) | PASS |
| 2 | Init A failure1 → STR 36 / MAT 64 / TEA 10 / COGS 288 | PASS |
| 3 | Init A failure2 → multi-session COGS 308 | PASS |
| 4 | Init B sparse sales row 24 → readiness FAIL | PASS |
| 5 | Fixture A M1 FS lines | PASS |
| 6 | Fixture A M2 FS lines + BS identities | PASS |
| 7 | Unequal purchase still 294 | PASS |
| 8 | Source recon PASS on baseline | PASS |
| 9 | Native Excel | NOT EVALUATED |

**Blocking:** 8 PASS / 0 FAIL. Native Excel not available in this environment.

## Init A / B

| Test | Expected | Actual |
|---|---|---|
| A1 shared SES-001 + $40 MAT-specific | STR 36, MAT 64, TEA 10, COGS 288 | PASS |
| A2 STR 30+30 two sessions + $20 | COGS 308, payroll 130 | PASS |
| B Sales row 24 overflow | Overall INVALID / NOT READY | PASS |

## Fixture A key lines

### M1

| Line | Expected | Result |
|---|---:|---|
| Revenue | 374 | PASS |
| COGS | 288 | PASS |
| GP | 86 | PASS |
| OPEX | 30 | PASS |
| NI | 56 | PASS |
| AR | 180 | PASS |
| Closing cash | 876 | PASS |
| Total assets | 1056 | PASS |
| Equity | 1056 | PASS |
| BS diff | 0 | PASS |

### M2

| Line | Expected | Result |
|---|---:|---|
| Revenue | 0 | PASS |
| COGS / unalloc FOH | 60 | PASS |
| OPEX excl dep | 30 | PASS |
| Dep | 10 | PASS |
| Interest | 1.20 | PASS |
| NI | −101.20 | PASS |
| CFO | 88.80 | PASS |
| CFI | −60 | PASS |
| CFF | 120 | PASS |
| Closing cash | 1024.80 | PASS |
| Net FA | 50 | PASS |
| Debt | 120 | PASS |
| Equity | 954.80 | PASS |
| Assets = L+E | 1074.80 / diff 0 | PASS |

## Limitations

- Native Microsoft Excel desktop recalculation: NOT EVALUATED.
- Financing fee treatment field present but unused/zero (D-112 deferred).
- Income/sales tax structures present; Fixture A amounts are zero.
- Base scenario only (Stage 4 deferred).
