# Stage 3 v1.1 Build Notes

**Workbook:** `Atelier_Mochi_Reference_Model_V2_Stage3_v1.1.xlsx`  
**Builders:** `build_stage3_v11.py` + `stage3_v11_fs.py`  
**Smoke:** `run_stage3_v11_smoke.py` (formulas 1.3.4)  
**Base:** Stage 3 v1.0 / Stage 2 Final v1.4 (no Stage 1/2 redesign)

## Remediations vs v1.0

| P0 | Fix |
|---|---|
| OPEX Plan | Transaction grain → monthly; Confirm Recurring no double-count; Fixed/Qty/Rate overrides; Additional; Selling/Admin payroll → OPEX |
| CAPEX/dep | Residual floor; remaining depreciable; purchase≠in-service; Active filter; required schedule columns; Cost Pool ID |
| Mfg dep | Asset→cost pool SUMIFS into OH; included once in unalloc/COGS; CF add-back total dep once |
| AR/AP | Generic lag via forecast calendar INDEX/MATCH; cumulative Open+Invoices−Collections; unpaid beyond horizon retained; supplier payment terms |
| Openings | Cash/AR/AP/FA/AD/Debt/Capital/RE/Tax connected; opening BS identity; first-month WC uses openings; no equity plug |
| Debt | Active filter; fee Expense Immediately on draw; over-repay → INVALID / not READY; opening principal |
| Tax | Structure (net/output/gross/recoverable/remittance/income); Fixture A rates 0 unchanged |
| Readiness | COUNTA overflow helpers (COUNTIFS `?*` broken in formulas 1.3.4); forecast readiness ≠ FS readiness (avoids rev↔BS circularity); BS imbalance → Financial NOT READY |

## Sheet naming

`15F_Financing Plan` retained (Stage 2 keeps `15_Operational Keys` / `16_Opening Balances`).

## Fixture A cash policy

OPEX and CAPEX treated cash-only unless payment terms set (documented limitation).

## Deferred

Stage 4 multi-scenario; Stage 5 Tables/capacity polish; storable FG; equal-payment amortization; full tax recoverability detail.
