# Stage 5B v1.4 — Input Guide

Selected-scenario only (`01!D5`). No dashboard / simultaneous scenarios / lender-ready claim.

1. Calendar: `D28` start, `D29` horizon 1..36, `D30` FYE. Dated plans do not auto-shift.
2. Append sales within **800** Active CALC rows; composition slots ≤4 per SKU.
3. OpKeys capacity **800**. Prod/Shift/Purch **400**. OPEX **200**.
4. Masters: materials toward 40, recipe lines toward 100, pack toward 50 (BOM-once CALC).
5. Production mode: missing assumptions → `D36` INCOMPLETE → readiness NOT READY.
6. Status lists: Active/Inactive validation on plan sheets.
