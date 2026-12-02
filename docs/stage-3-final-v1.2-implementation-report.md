# Stage 3 Final v1.2 Implementation Report

**Deliverable:** `Atelier_Mochi_Reference_Model_V2_Stage3_Final_v1.2.xlsx`  
**Builders:** `reference-model/build_stage3_final_v12.py` + `stage3_final_v12_fs.py`  
**Smoke:** `reference-model/run_stage3_final_v12_smoke.py`  
**Prior:** Stage 3 v1.1 (schedule integration accepted as improved, not approved)

## Scope delivered

Financial integration remediation without redesigning Stage 1/2/3 architecture. Base-only; 3-month fixture; 36-sheet layout preserved (`15F_Financing Plan` naming retained).

| P0 | Implementation |
|---|---|
| P0-1 AR/AP | Forecast Month Index helper + XLOOKUP settlement; WITHIN/BEYOND/INVALID_TERMS; gross invoices on AR; supplier payment lags; opening AR/AP outstanding-balance policy |
| P0-2 Openings | CF ΔInv = opening inv − closing; loan-specific Opening Principal; asset-specific Opening Gross/AD |
| P0-3 Tax | Net/output/gross aligned with AR; recoverable purchase tax; remittance lag; ΔTax in CFO; income tax = rate × MAX(EBT,0) from P&L row 14; Fixture A zeros unchanged |
| P0-4 Validation | ISNUMBER OPEX override (0 ≠ missing); unknown OPEX ID INVALID; residual floor only after acquisition; reject negative principal/draw |
| P0-5 Readiness | Operational → Schedule Integrity → Final FS; explicit Month + Scope; contiguous operational block (no rev↔FS circularity); independent AR/cash/debt recons |

## Principles

DATA/CALC/OUTPUT; colours #0000FF/#008000/#000000; XLOOKUP/SUMIFS/COUNTIFS/EDATE/basic arithmetic; no plugs/circular into validated calcs; Base-only.

## Results

See `docs/stage-3-final-v1.2-acceptance-test-results.md`. Native Excel NOT EVALUATED.

## Limitations

- Equal-payment amortization deferred
- Customer-level AR terms beyond channel lag limited
- Purchase-tax recoverable detail uses Assumptions share × rate × net purchases
- formulas 1.3.4: operational readiness uses contiguous COUNTIFS (no wildcards)
- Stage 4/5 deferred
