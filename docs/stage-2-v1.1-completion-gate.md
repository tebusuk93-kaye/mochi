# Stage 2 v1.0 Independent Review — Complete Generic Forecast Integration

**Status:** Binding Stage 2 completion requirements (owner review of Stage2_v1.0)  
**Deliverable:** `Atelier_Mochi_Reference_Model_V2_Stage2_v1.1.xlsx`  
**Stage 1:** Frozen Final v1.4 — do not redesign  
**Stop:** Before Stage 3 / dashboard

Baseline Fixture A M1 arithmetic is **accepted** (Revenue 374 … GP 86). Stage 2 is **not** approved until forecast tables are generic (not fixture-hardcoded).

## Core principle

Reuse Stage 1 masters and calculation logic. DEMO inputs in DATA only. Forecast formulas must work for different products, sales, sessions, pools, and months. No hardcoded DEMO IDs/rates/periods in generic CALC.

## Required workstreams

1. Dynamic sales & quantity (SKU-driven expansion; Active; capacity)
2. Material explosion + WA inventory issue cost (purchases ≠ consumption)
3. Packaging from Packaging Composition + drivers
4. Planned payroll: effective-dated wage, burden, Active, sessions; not Std×Qty
5. OH from Operating Cost Master / pools / maps / drivers (no hardcoded 0.2)
6. Generic Forecast UPC/COGS + qty & mfg reconciliations; infeasible sales not validated
7. Multi-period / multi-pool coverage + capacity failures
8. Model Checks + CF-A/B/C mutation evidence

## Mandatory acceptance mutations

See owner review §11 (new sale → $379; inactive sale → $274; VOH 0.4 → COGS 308; burden 10% → payroll 121 / COGS 299; pack qty 2 → COGS 293; missing purchase → shortage; etc.).

Full text retained in project agent store and decision-log pointer.
