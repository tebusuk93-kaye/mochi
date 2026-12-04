# Stage 5A Final v1.2 Completion Gate

**Status:** Delivered — awaiting owner independent approval  
**Workbook:** `Atelier_Mochi_Reference_Model_V2_Stage5A_Final_v1.2.xlsx`  
**Prior:** Stage 5A Final v1.1 NOT approved (Active-contaminated comparison COGS)  
**Stop:** After Stage 5A Final; Stage 5B/5C deferred; no dashboard; no FS methodology redesign; do not merge to main

## Freeze retained

Base M1: rev 374 / COGS 288 / GP 86 / NI 56; cash 876 / 1024.80 / 923.60.  
CM fixture: VC 118, FC 200, CM 256, BE 292.1875, OP 56.  
Upside price → simultaneous rev 374/394/374 independent of Active.  
Zero-output: COGS 170 / fixed payroll 110 / fixed 200 / op loss 200.  
Month-filtered SKU; corrected DSCR; debt maturity/liquidity INCOMPLETE/N/A.

## Stage 5A Final v1.2 gates

| ID | Gate | Evidence |
|---|---|---|
| P0 | Independent scenario instances; F7 3→4 → Rev 374/374/374, COGS 288/308/288, NI 56/46/36 under **every** Active | smoke 05–07, 18 |
| P0 | Active = presentation only; changing D5 does not change comparison K–N | smoke 02–07 |
| P0 | No Active DL in comparison COGS; Payroll_S from shifts×wage | 35S emitter |
| Fixture | Feb Comparison Month Base NI −101.20 (dep 10 + int 1.2 from schedules, not fixture 0) | smoke 11 |
| SKU | Feb analysis month SKU recon PASS; D39 in ProfVal | smoke 10 |
| P1 | Zero Base prod+sales → COGS 170, pay 110, FOH 60, OPEX 30, fixed 200, OP −200 | smoke 08 |
| Month | Comparison Month Jan/Feb/Mar supported for independent P&L/CF stack | smoke 11–12 |
| Other | Nonselected FS recon blank (not PASS); invalid → NOT READY | smoke 16–17 |

## Architecture

`35S_Scenario Engine`: one emitter → three hardcoded Scenario ID blocks (never `01!D5`).  
COGS_S = NonDL(UPC H/J/K/L + unalloc FOH + sale pack) + Payroll_S.  
Dep/interest/fees/CAPEX/draws from scenario-inherited plan schedules.  
`35_Scenarios` retrieves completed instance results only.  
Company FS 29–31 remain Active presentation.

## Deferred / known limits

- Stage 5B 36-month horizon / maturity / liquidity  
- Stage 5C polish; native Excel; dashboard  
- Independent mini CF cash = opening + Comparison Month net (not full multi-month WC/AR/AP BS substitute; company FS remains Active-scoped for full BS)  
- NonDL volume path still reads Active-scoped UPC quantity rows (stable under DEMO inheritance; equal PP across scenarios)

## Smoke

See `stage5a-final-v12-smoke.json` and `stage-5a-final-v1.2-acceptance-test-results.md`.
