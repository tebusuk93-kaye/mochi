# Stage 3 v1.0 Implementation Report

**Deliverable:** `Atelier_Mochi_Reference_Model_V2_Stage3_v1.0.xlsx`  
**Builder:** `reference-model/build_stage3_v10.py` (+ `stage3_v10_fs.py`)  
**Smoke:** `reference-model/run_stage3_v10_smoke.py`  
**Base:** Stage 2 Final v1.4 (extend; no Stage 1/2 redesign)

## Phase 0

### A — Session payroll

- **Table G0** (PP / session×pool×product grain): product-specific shifts allocate by product-session gross; session-only by session participant gross.
- **Table G** OpKey rollup: `SUMIFS` across all G0 sessions for the OpKey (no XLOOKUP-first-session-only) + unsessioned product-shift add-on.
- Source-cost reconciliation retained.

### B — Sparse overflow

- DATA sheets preallocate `OVERFLOW_PAD` rows beyond CALC capacity.
- Model Checks: `SUMPRODUCT((LEN(overflow_IDs)>0)*1)>0` → CRITICAL FAIL → Overall INVALID.

## Phase 1 — Integrated FS

| Sheet | Role |
|---|---|
| 13_OPEX Plan | Recurring OPEX confirmations |
| 14_CAPEX Plan | AST-001 $60 non-mfg, in service M2, life 6 |
| 15F_Financing Plan | LN-001 draw 120 @ 12%; fee field unused/zero (**naming deviation**) |
| 15_Operational Keys / 16_Opening Balances | Retained from Stage 2; openings add Cash/Equity 1000 |
| 24_OPEX Calc | $30/mo + non-mfg dep |
| 25_CAPEX Calc | Monthly asset schedule; mfg dep feed to OH (0 in fixture) |
| 26_Debt Calc | Draw / interest / principal |
| 27_WC Calc | + AR (channel settlement) + AP + monthly WC summary |
| 28_Tax Calc | Zero fixture structure |
| 29_P&L / 30_Cash Flow / 31_Balance Sheet | Linked statements; no plugs |

### Principles applied

Accrual ≠ cash; revenue not by cash alone; purchases ≠ COGS; CAPEX ≠ OPEX; loan proceeds ≠ revenue; dep once + CF add-back; monthly AR/AP rolls; channel settlement for box AR; tax separate; no cash/equity plugs; Stage 2 monthly revenue/COGS consumed as-is.

## Results

Smoke 8/8 blocking PASS (formulas 1.3.4). Native Excel NOT EVALUATED.
