# Stage 5B v1.0 Numerical Regression

**Engine:** formulas 1.3.4 against DEMO workbook  
**Prior freeze:** Stage 5A Final v1.2 Fixture A (selected Base)

## Selected-scenario Base M1 freeze (must hold)

| Metric | Expected | Actual |
|---|---|---|
| Revenue | 374 | 374 |
| COGS | 288 | 288 |
| Net Income | 56 | 56 |
| Cash M1 / M2 / M3 | 876 / 1024.80 / 923.60 | 876 / 1024.80 / 923.60 |
| Contribution Margin | 256 | 256 |
| Break-even (revenue) | 292.1875 | 292.1875 |
| Payroll (source) | 110 | 110 |
| Fixed (source) | 200 | 200 |
| Operating Profit | 56 | 56 |
| Prof Validation | OK | OK |
| FS Ready | READY | READY |
| Overall | OK | OK |

## Horizon headers

| Month index | Header |
|---|---|
| M12 | 2026-12 |
| M13 | 2027-01 |
| M36 | 2028-12 |
| Annual | Total |

## Stage 5A finalize markers

| Check | Value |
|---|---|
| 35S engine | DISABLED — deferred to web app |
| Simultaneous | DEFERRED — web application phase |
| Selected status | PASS — selected scenario FS linked |

## Mutations (smoke)

- Upside selected → Active P&L follows Upside.  
- Zero output → source fixed OH retained.  
- OPEX explicit zero override ≠ blank.  
- Invalid channel → readiness INVALID / NOT READY.
