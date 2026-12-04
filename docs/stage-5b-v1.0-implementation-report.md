# Stage 5B v1.0 Implementation Report

## Approach

1. Branched from Stage 5A Final v1.2 tip (`d708873`).  
2. Patched builder (`build_stage5b_v10.py` + FS/analysis modules) — no rebuild from scratch.  
3. Disabled `35S` simultaneous engine; retained Active Scenario selection + inheritance.  
4. Extended MONTHS to 36; FS/CF/BS headers via `get_column_letter`; annual Total.  
5. Gated FOH to Active supply pools per month (blank months do not invent fixed OH).  
6. Expanded capacities; Guide + Model Checks windows.  
7. Built DEMO then Production (inactivate DEMO ops).  
8. Smoke suite on actual XLSX via formulas 1.3.4.

## Key files

- `reference-model/build_stage5b_v10.py`  
- `reference-model/stage5b_v10_fs.py`  
- `reference-model/stage5b_v10_analysis.py`  
- `reference-model/run_stage5b_v10_smoke.py`  
- DEMO / Production XLSX under `reference-model/`

## Proof

See acceptance results + `docs/stage5b-v10-smoke.json`. Baseline freeze held; horizon headers 2026-12 / 2027-01 / 2028-12.
