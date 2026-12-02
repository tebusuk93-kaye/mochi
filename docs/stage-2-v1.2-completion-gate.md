# Stage 2 v1.1 Independent Review — Calculation Granularity and Integration Gate

**Status:** Binding Stage 2 remediation requirements (owner review of Stage2_v1.1)  
**Deliverable:** `Atelier_Mochi_Reference_Model_V2_Stage2_v1.2.xlsx`  
**Stage 1:** Frozen Final v1.4 — do not redesign  
**Stop:** Before Stage 3 / dashboard  

Preserve functioning v1.1 paths (baseline 281/288; VOH→308; burden→299; pack qty→293; shortages; inactive shifts; generic sales). Stage 2 not approved until calculation grain and monthly integration are complete.

## Calculation-grain contract

| Level | Unique key | Purpose |
|---|---|---|
| Transaction | Sales/Production/Shift/Purchase/Session ID | Recognize each incurred cost exactly once |
| Operational | Scenario × Month × Supply Pool × Physical Product | Aggregate compatible production before UPC/feasibility/mfg cost |
| Monthly financial | Scenario × Month × Material (inventory); Scenario × Month × Cost Pool (OH); Scenario × Month (totals) | No cross-period/pool summing |

Prefer XLOOKUP / SUMIFS / COUNTIFS / local arithmetic. Transparent helper columns and stable composite keys. No fixture-specific second architecture.

## Release-blocking fixes

1. Production-record split invariance (2×30 STR = same as 1×60): no duplicated DM/DL/pack/demand; COGS stays $288.
2. Demand without production enters feasibility (union of demand+supply keys); validated revenue blank when NOT READY.
3. Periodic WA inventory using opening qty **and** opening value; monthly roll-forward; Scenario × Month × Material.
4. Zero sales+production with payroll+FOH → COGS **$170** (include unabsorbed exactly once).
5. Shared-session labour model (session ID, allocate once, unallocated payroll separate).
6. OH by Scenario × Month × Cost Pool; monthly fixed OH once (not per supply pool).
7. Effective-dated revenue helpers; draft vs validated; readiness on shortages/infeasible.
8. Generic monthly COGS rows (no hardcoded 2026-01/02 only).

## Mandatory new tests (§11)

Split production; second pool no duplicate costs; sale without production shortage; two pools one FOH; WA opening fixture $0.80/$48; inventory roll-forward; zero M1 COGS 170; M2 FOH-only COGS 60; shared session payroll identity; distinct pools; effective-dated price/wage; tax basis; shortage→readiness; split/merge invariance; monthly recon.

Full owner review text retained for coordinator/implementer alignment.
