# Stage 3 Final v1.2 — Financial Integration Completion Gate

**Status:** Delivered — awaiting owner independent review  
**Prior:** `Atelier_Mochi_Reference_Model_V2_Stage3_v1.1.xlsx` — improved, not approved  
**Deliverable:** `Atelier_Mochi_Reference_Model_V2_Stage3_Final_v1.2.xlsx`  
**Freeze:** Verified v1.1 mutations (OPEX override, payroll reclass, CAPEX life/inactive/acquis, mfg dep, inactive loan, fee, excess repay, opening AR/equity, sparse overflow) — PASS on formulas 1.3.4  
**Stop:** Before Stage 4 / dashboard  
**Smoke:** 29 PASS / 0 FAIL / 1 NOT EVALUATED (native Excel) 

## P0 blockers

1. **AR/AP settlement** — restore baseline cash M2 1024.80 / M3 923.60; AR 180/0/0. Transparent month arithmetic (EDATE or calendar indexes); no IFERROR→blank; lags 0/1/2; unpaid beyond horizon; opening AR/AP policy.
2. **Opening inventory/debt/FA** — CF use authoritative opening inventory (cash stays 876 with opening fruit 60@$60 + capital 1060; COGS 300; BS0). Loan/asset-specific openings — no company-wide duplicate across records.
3. **Tax** — gross invoices/AR/tax liability aligned; inclusive/exclusive; remittance; income tax from EBT (not fee row); zero-tax Fixture A unchanged.
4. **Input validation** — explicit zero OPEX override; unknown OPEX ID invalid; residual floor only after acquisition; reject negative principal; block unsupported methods.
5. **Readiness layers** — Operational → schedule integrity → final FS readiness; explicit Month/Scope; no circular feed into validated calcs; monthly gates fail on global criticals; full recon beyond BS equality.

## Deferred

Stage 4 multi-scenario; Stage 5 capacity/Tables/polish. Base-only. Three-month fixture.
