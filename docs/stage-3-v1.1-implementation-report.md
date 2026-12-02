# Stage 3 v1.1 Implementation Report

**Deliverable:** `Atelier_Mochi_Reference_Model_V2_Stage3_v1.1.xlsx`  
**Builders:** `reference-model/build_stage3_v11.py` + `stage3_v11_fs.py`  
**Smoke:** `reference-model/run_stage3_v11_smoke.py`  
**Prior:** Stage 3 v1.0 (baseline FS accepted; schedule integration incomplete)

## Scope delivered

Complete financial schedule integration without redesigning Stage 1/2 or recreating forecast COGS in P&L (links Stage 2 monthly COGS).

| P0 | Implementation |
|---|---|
| P0-1 OPEX | Plan transaction grain → monthly categories; Confirm Recurring no double-count; Fixed/Qty/Rate overrides; Additional; Selling/Admin → OPEX |
| P0-2 CAPEX | Residual floor; remaining depreciable; purchase≠in-service; Active; Cost Pool ID; required schedule columns |
| P0-3 Mfg dep | Asset→pool SUMIFS into OH; once into COGS/unalloc; CF total-dep add-back once |
| P0-4 AR/AP | Generic lag calendar; cumulative rolls; horizon unpaid retained; supplier terms |
| P0-5 Openings | Cash/AR/AP/FA/AD/Debt/Capital/RE/Tax wired; opening BS identity; no plug |
| P0-6 Debt | Active; fee on draw; over-repay INVALID; opening principal |
| P0-7 Tax | Net/output/gross/remittance/income structure; Fixture A zero unchanged |
| Readiness | Forecast vs FS gates (no rev↔BS circularity); COUNTA overflow; capacity for OPEX/CAPEX/Loan |

## Principles

DATA/CALC/OUTPUT; colours #0000FF/#008000/#000000; XLOOKUP/SUMIFS/COUNTIFS/COUNTA; no plugs/circular; Base-only; 3-month horizon. Fixture A OPEX/CAPEX cash-only unless terms set.

## Results

Smoke blocking cases PASS on formulas 1.3.4 (see acceptance results). Native Excel NOT EVALUATED.

## Limitations

- Replacement Override plan type treated as override-with-replace; full master multi-cost suppression limited
- Equal-payment amortization / current-portion horizon math deferred
- Customer-level AR terms beyond channel lag limited
- Tax recoverability / remittance simplified; income tax = rate × max(EBT,0)
- formulas 1.3.4: COUNTIFS `"?*"` false-positives → COUNTA used for overflow
- Forecast Overall Readiness excludes BS-balance rows (circular with validated revenue); Overall Financial Readiness includes them
