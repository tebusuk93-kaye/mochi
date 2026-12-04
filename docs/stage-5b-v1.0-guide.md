# Stage 5B v1.0 User Guide (companion to `00_Guide`)

## What this model is

Standalone Excel reference model for Atelier Mochi: manufacturing costing → inventory → channel settlement → full monthly P&L / Cash Flow / Balance Sheet for one **Active Scenario**, over a configurable **36-month** horizon.

## What changed in Stage 5B

1. Horizon expanded to 36 months (horizontal months + annual totals).  
2. Simultaneous multi-scenario comparison **removed from Excel** (D-109-REV → web app).  
3. `35S` marked DISABLED; selected-scenario path only.  
4. DEMO and Production workbooks from the same builder.  
5. Capacities expanded; Model Checks fail on unsupported active records / overflow.

## Operating steps

See `docs/stage-5b-v1.0-input-instructions.md` and in-workbook `00_Guide`.

## Methodology preserved (do not simplify)

Physical vs SKU; multipacks/bundles; recipes; std vs forecast UPC; shift payroll; session cost allocation; yields; monthly WAC; same-day daifuku disposal; defect/disposal/abnormal loss; incurred mfg costs at zero production; packaging stages; normal-capacity fixed OH; unallocated OH; channel settlement; accrual/cash timing.

## Stop gate

Await owner independent review. **No merge to main. No dashboard.**
