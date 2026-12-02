# Stage 2 Implementation Report — v1.1

**Deliverable:** `reference-model/Atelier_Mochi_Reference_Model_V2_Stage2_v1.1.xlsx`  
**Builder:** `reference-model/build_stage2_v11.py`  
**Base:** Stage 1 Final v1.4 (frozen)  
**Stop:** Before Stage 3 / dashboard

## What changed vs v1.0

v1.0 Fixture A arithmetic was accepted but rejected for release because forecast CALC was fixture-hardcoded. v1.1 completes the approved Stage 2 architecture with generic calculation-row expansion:

- SKU×composition demand expansion (`17_Quantity Calc`) via `ParentSKU|Seq` keys
- Revenue from Active sales + effective-dated channel prices / overrides (`18_Revenue Calc`)
- Recipe explosion + packaging drivers + WA inventory issue rates (`27_WC Calc`)
- Shift-based planned payroll with effective wage + blank→default burden (`20_DL Calc`)
- OH from Operating Cost Master / pools / drivers (`21_OH Calc`) — no hardcoded 0.2
- Forecast manufacturing cost per production-plan DATA row (`22_UPC Calc` Table E)
- Draft vs validated revenue; feasibility-gated validated forecast
- Unabsorbed mfg cost when sellable = 0 (paid sessions still recognized)
- Multi-period stub (M2 continuing FOH = 60)
- Stage 2 Model Checks + CF-A SUMPRODUCT(LEN) overflow detection

## Acceptance

See `docs/stage-2-acceptance-test-results.md` (formulas 1.3.4). Baseline + mandatory mutations + CF-A/B/C PASS.

## Limitations (remaining)

- Manufacturing depreciation explicitly zero (Stage 3 dependency)
- No Stage 3 financial statements / dashboard
- CALC capacities are finite; overflow must FAIL coverage checks (demonstrated)
- Daily pool feasibility beyond monthly pools: NOT EVALUATED when no daily pools exist
