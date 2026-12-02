# Stage 3 Final v1.2 Build Notes

**Workbook:** `Atelier_Mochi_Reference_Model_V2_Stage3_Final_v1.2.xlsx`  
**Builders:** `build_stage3_final_v12.py` + `stage3_final_v12_fs.py`  
**Smoke:** `run_stage3_final_v12_smoke.py` (formulas 1.3.4)  
**Prior:** Stage 3 v1.1 (schedule integration); no Stage 1/2/3 architecture redesign

## P0 remediations

| P0 | Fix |
|---|---|
| P0-1 AR/AP | Month Index helper on `07_Trading Terms` + XLOOKUP settlement; WITHIN/BEYOND/INVALID_TERMS; gross invoices; lags 0/1/2+; no IFERROR→blank |
| P0-2 Openings | CF ΔInv uses authoritative opening inventory; loan-specific Opening Principal; asset-specific Opening Gross/AD |
| P0-3 Tax | Gross AR invoices; output/recoverable/remittance; income tax from EBT (P&L row 14); ΔTax in CFO; Fixture A rates 0 unchanged |
| P0-4 Validation | Explicit 0 OPEX override via ISNUMBER; unknown OPEX ID INVALID; residual floor only post-acquisition; reject negative principal |
| P0-5 Readiness | Layers: Operational → Schedule Integrity → Final FS; explicit Month + Scope columns; contiguous op block avoids rev↔FS circularity; independent AR/cash/debt recons |

## Opening AR/AP policy

Outstanding-balance policy: opening AR/AP remain until collected/paid via normal lag rules; Fixture A does not force M1 clearance.

## Deferred

Stage 4 multi-scenario; Stage 5 Tables/capacity polish; equal-payment amortization; native Excel evaluation.
