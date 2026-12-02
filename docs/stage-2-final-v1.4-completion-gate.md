# Stage 2 Final v1.4 — Completion Gate

**Status:** Delivered — awaiting owner independent review  
**Deliverable:** `Atelier_Mochi_Reference_Model_V2_Stage2_Final_v1.4.xlsx`  
**Stage 1:** Frozen — not redesigned  
**Stop:** Before Stage 3  

## Freeze (still PASS)

M1 draft rev 374 / mfg 281 / COGS 288; M2 COGS 60; M3 COGS 60; cross-pool COGS 288; M2 +10 STR consume month-correct; M2 +9 sales → draft 45 without changing M1; missing M2 purchases → shortage; blank product on paid shift keeps payroll in company COGS.

## P0 final blockers — remediated

1. **Purchase transaction valuation** — Table D0 values each purchase independently; aggregates qty+value into Month×Material WA. No unweighted average of overrides; no silent MUC fallback when required purchase price missing.
2. **Session-true payroll allocation** — PP Production Session ID + Shift Session ID; session-only shifts allocate only to OpKeys in that session. Two distinct sessions same month verified. Missing alloc → unallocated + warning. Incurred = Allocated + Unallocated.
3. **Baseline readiness** — Register Hit uses COUNTIFS on OK rows only. Baseline Overall Readiness OK; validated rev 374; GP 86.
4. **Critical readiness + independent cost recon** — all CRITICAL Model Checks gate Overall Readiness; source-side incurred (ingredients, prod pack, payroll, OH) reconciles to sold+disposal+unalloc/unabsorbed+FG close; omit/duplicate detector PASS.

## Mandatory second operating month

Separate feasible smoke fixture with nonzero M1 and M2 purchases/production/sales/shifts/packaging; different qty and purchase prices; independent expected values; full monthly recon — **PASS** (case 15).

## Explicitly deferred (decision log only — not implemented)

- Stage 3: sales tax/payment terms; mfg depreciation; FG carry-forward before inventory products.
- Stage 4: multi-scenario (enforce Base-only until then).
- Stage 5: expanded calendar/capacity; native Excel Tables; header/colour polish; formula simplification.

## Artifact

| Field | Value |
|---|---|
| SHA-256 | `e5976d6ab696ee9016f4253c539f90173ac38f5e5431850eac3d09563e559744` |
| Size | 253702 bytes |
| UTC timestamp | 2026-12-02T15:48:11Z |
| Smoke | 16 PASS / 0 FAIL / 1 NOT EVALUATED |
