# Stage 5A v1.0 Implementation Report

**Deliverable:** `reference-model/Atelier_Mochi_Reference_Model_V2_Stage5A_v1.0.xlsx`  
**Builders:** `build_stage5a_v10.py`, `stage5a_v10_fs.py`, `stage5a_v10_analysis.py`  
**Smoke:** `run_stage5a_v10_smoke.py` (formulas 1.3.4 on actual XLSX)  
**Prior freeze tip:** Stage 4 Final v1.2 @ `944f59169eddefcf10d12db2cf70dc7154337960`  
**Branch:** `cursor/stage5a-analytical-v10-0d8e`

## What changed (analytics only — FS engine frozen)

### A. Genuine CM & break-even
`32_Profitability` Table A uses cost-behaviour VC (sold mfg + disposal − DL − allocated FOH + sale-stage pack), fixed payroll in capacity range, fixed mfg OH, and fixed OPEX. Fixture expectations (acceptance only, not hardcodes): VC 118; Fixed payroll 110 + FOH 60 + OPEX 30 = 200; CM 256; CM% ≈68.449198%; BE 292.1875; OP 56. Direct sales margin is not labelled CM. Incomplete assumptions → N/A.

### B. Simultaneous scenario comparison
`35_Scenarios` completes formula-driven Base/Upside/Downside via shared masters + inheritance and a live mirror of authoritative FS logic (no hardcoded snapshots; no manual re-export). OPEX 0 ≠ blank uses the same ISNUMBER path as P&L (`24_OPEX` L then K) so comparison matches the engine. Simultaneous status → PASS when mirror live.

### C. Monthly analytical reconciliation
Channel/activity recons are Analysis-Month scoped (`32!B6`). February zeros reconcile PASS; recon/coverage FAIL wires Profitability Validation → INVALID. Corporate OPEX / unallocated FOH stay company-level (not forced into channel/activity).

### D. Financial ratios hygiene
Current debt = contractual principal due next 12 months from schedule; DSCR uses CFO / (principal + interest) once (no double-count); D/E → N/A when equity ≤ 0; incomplete contractual info → incomplete/N/A. Horizon-dependent full maturity deferred to Stage 5B — unsupported figures not labelled validated.

## Engine preservation

Stage 1–3 FS architecture and Stage 4 Final v1.2 freeze paths retained (rev 374 / COGS 288 / GP 86 / NI 56; cash 876 / 1024.80 / 923.60; SKU/channel directs; price-only; OPEX blank/0/positive; funding shortfall 224 at min cash 1100).

## Deferred

Stage 5B (horizon / contractual maturity), Stage 5C (polish), native Excel desktop, dashboard, merge to main.
