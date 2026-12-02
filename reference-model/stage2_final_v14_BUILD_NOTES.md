# Stage 2 Final v1.4 — Build Notes

**Workbook:** `Atelier_Mochi_Reference_Model_V2_Stage2_Final_v1.4.xlsx`  
**Builder:** `build_stage2_final_v14.py` (copied from `build_stage2_v13.py`)  
**Smoke:** `run_stage2_final_v14_smoke.py` (formulas 1.3.4)  
**Base:** Stage 1 Final v1.4 + Stage 2 v1.3 freeze paths preserved

## Artifact

| Field | Value |
|---|---|
| SHA-256 | `e5976d6ab696ee9016f4253c539f90173ac38f5e5431850eac3d09563e559744` |
| Size | 253702 bytes |
| Generated (file mtime UTC) | 2026-12-02T15:48:11Z |

## P0 remediations

1. **Purchase Transaction Calc** (`27_WC Calc` Table D0) — each active purchase valued independently (qty × effective unit price); Receipt Qty/Value aggregated into Scenario×Month×Material WA. Effective price = override flag ? override : applicable Mat\|Sup\|Month price. No silent MUC fallback → INVALID / readiness FAIL.
2. **Session-true payroll** — `10_Production Plan` Production Session ID; Table G allocates session-only shifts among session participants only (not month-wide gross). Blank/0 product coerced for session detection.
3. **Baseline readiness** — demand coverage uses `COUNTIFS(OK, RegisterHit=0)`; empty expansion rows no longer false-FAIL.
4. **Critical readiness + source recon** — all CRITICAL Model Checks gate Overall Readiness; independent source-side incurred (ingredients + prod pack + payroll + OH) reconciles to sold+disposal+unalloc/unabsorbed (+ FG close=0).

## Smoke (formulas 1.3.4)

16 PASS / 0 FAIL / 1 NOT EVALUATED (native Excel).

## Limitations (deferred)

Stage 3 tax/terms/dep/FG carry-forward; Stage 4 multi-scenario; Stage 5 capacity/Tables/polish — decision-log only.
