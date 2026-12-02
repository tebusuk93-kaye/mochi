# Stage 3 v1.0 Independent Review — Complete Financial Schedule Integration

**Status:** Stage 3 v1.1 delivered (schedule integration remediated)  
**Prior:** `Atelier_Mochi_Reference_Model_V2_Stage3_v1.0.xlsx` — baseline FS accepted, not release-approved  
**Deliverable:** `Atelier_Mochi_Reference_Model_V2_Stage3_v1.1.xlsx`  
**Freeze:** Stage 1/2 + accepted Fixture A M1–M3 FS paths; do not recreate forecast COGS in P&L  
**Stop:** Before Stage 4 / dashboard  

## Freeze (independently verified — formulas 1.3.4)

M1: Rev 374, COGS 288, GP 86, NI 56, AR 180, cash 876, assets=equity 1056.  
M2: NI −101.20, CFO 88.80, CFI −60, CFF 120, cash 1024.80, NFA 50, Debt 120, Equity 954.80, assets 1074.80.  
M3: NI −101.20, principal 10, debt 110, cash 923.60, NFA 40, assets 963.60; BS reconciles.  
Also: mixed session COGS 288; multi-session +$20 → 308; unused inventory purchase shifts cash/inventory only; OPEX master 30→50 responds.

## P0 blockers — REMEDIATED in v1.1

1. **OPEX Plan** — fixed amount / qty / rate overrides, additional vs recurring confirmation, active; non-mfg payroll → OPEX not COGS.
2. **CAPEX/dep** — remaining depreciable value; residual floor; inactive; acquisition vs in-service vs payment; usage %; validations.
3. **Mfg depreciation** — asset→cost pool; once into OH/COGS; EBITDA/CF add-back without double count.
4. **AR/AP** — generic settlement lag (0/1/2+ months); cumulative roll-forwards; unpaid beyond horizon; supplier terms; accrual ≠ cash.
5. **Opening balances** — cash, AR, AP, inventory, FA/AD, debt, capital, RE all connected; opening BS reconcile; no equity plug.
6. **Debt/financing** — Active; no negative principal silent-cap; fees to FS; invalid repayment → not READY; draw≠revenue; principal≠OPEX.
7. **Tax** — nonzero-tax fixture; inclusive/exclusive path retained; remittance timing; zero-tax Fixture A unchanged.
8. **Financial readiness** — BS imbalance / formula errors / sparse overflow prevent Financial READY; separate monthly+overall FS readiness; COUNTA overflow helpers.

## Deferred

Stage 4 multi-scenario; Stage 5 capacity/Tables/polish. Base-only until Stage 4.
