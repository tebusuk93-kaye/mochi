# Stage 2 Conditional Approval and Stage 3 Authorization

**Status:** Binding — Stage 2 architecture conditionally approved; Stage 3 v1.0 delivered  
**Prior workbook:** `Atelier_Mochi_Reference_Model_V2_Stage2_Final_v1.4.xlsx` (freeze verified)  
**Deliverable:** `Atelier_Mochi_Reference_Model_V2_Stage3_v1.0.xlsx`  
**Stop:** After Stage 3; no Stage 4 / dashboard  

## Stage 2 freeze (independently verified)

Baseline M1 validated rev 374 / mfg 281 / COGS 288 / GP 86; M2&M3 COGS 60; critical checks PASS. Unequal purchase → COGS 294. Source-cost recon detects omissions.

Do not redesign Stage 1 or Stage 2.

## Stage 3 initialization (complete before FS integration)

### A. Session payroll allocation — DONE

1. Product-specific shifts use **eligible product-session** gross as allocation denominator (Table G0). Shared STR+MAT session with $60 shared + $40 matcha-specific → STR $36, MAT $64, TEA $10, total $110, COGS $288.
2. Multiple production sessions per OpKey via PP/session grain (Table G0) + OpKey SUMIFS rollup (Table G). Split 60 STR into two 30-unit sessions + $20 second-session shift → COGS $308.

Independent source-cost reconciliation retained.

### B. Sparse overflow capacity detection — DONE

`SUMPRODUCT(LEN(...))` on unconsumed DATA ID columns beyond CALC capacity (Sales/Production/Shift/Purchase/OpKeys). Active outside capacity → CRITICAL FAIL → Overall not OK.

## Stage 3 scope — DELIVERED

CAPEX/dep, financing/debt, OPEX, AR/AP, material/WC, sales tax/remittance (zero fixture), channel settlement, openings, P&L, CF, BS. Uses validated monthly revenue/COGS — does not recreate COGS. Accrual ≠ cash. No plugs. Fixture A M1/M2 financial acceptance met (formulas 1.3.4).

**Sheet naming deviation:** Financing is `15F_Financing Plan` because Stage 2 retains `15_Operational Keys` and `16_Opening Balances`.

## Deferred

Stage 4 multi-scenario (Base-only until then). Stage 5 capacity/Tables/polish.
