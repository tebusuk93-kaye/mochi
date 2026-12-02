# Stage 3 v1.0 Build Notes

**Output:** `Atelier_Mochi_Reference_Model_V2_Stage3_v1.0.xlsx`  
**Builder:** `build_stage3_v10.py` (copy of Final v1.4) + `stage3_v10_fs.py`  
**Smoke:** `run_stage3_v10_smoke.py` via formulas 1.3.4  

## How to rebuild

```bash
cd reference-model
python3 build_stage3_v10.py
python3 run_stage3_v10_smoke.py
```

## Key design notes

1. **15F_Financing Plan** — register ID 15 is occupied by Operational Keys; Financing uses `15F_` (documented deviation).
2. **Payroll G0/G** — Session×OpKey via Production Plan rows; OpKey totals SUMIFS all sessions.
3. **Overflow** — DATA sentinel rows `OVERFLOW_PAD=10` beyond each capped table; Model Checks use `SUMPRODUCT(LEN)`.
4. **FS** — P&L/CF/BS link Stage 2 COGS/revenue and Stage 3 OPEX/CAPEX/Debt/WC; no hardcoded Fixture A totals in CALC.
5. **Channel settlement** — `07_Trading Terms` Channel Settlement Terms (retail lag 0, wholesale lag 1) + Sales Plan override column.

## Fixture A cash check (independent)

M1: open 1000 − (purchases+payroll+FOH+VOH+OPEX − cash collections 194) = 876; AR 180; assets 1056.  
M2: NI −101.20 + dep 10 + ΔAR 180 = CFO 88.80; CFI −60; CFF 120; close 1024.80.
