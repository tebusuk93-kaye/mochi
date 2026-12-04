# Stage 5A Final v1.2 — Owner Release Report

**Deliverable:** `Atelier_Mochi_Reference_Model_V2_Stage5A_Final_v1.2.xlsx`  
**Status:** Ready for owner independent approval (5A gate only)  
**Prior:** v1.1 NOT approved — comparison COGS Active-contaminated on F7 payroll mutation

## What changed

Genuine independent scenario instances in `35S` (hardcoded Scenario IDs; Payroll_S from shifts×wage; COGS excludes Active DL). Fixture 0 shortcuts removed for dep/interest. Feb SKU recon month-filtered into readiness. Freeze retained.

## Proof (formulas 1.3.4)

19 PASS / 0 FAIL / 1 NE (native Excel). Critical: F7 3→4 under all three Active selections → simultaneous COGS 288/308/288 and NI 56/46/36. Feb Comparison Month Base NI −101.20.

## Stop conditions honored

No FS methodology redesign. No 36-month / 5B. No dashboard. Stop at 5A gate.

## Ask

Owner independent approval of Stage 5A Final v1.2.

## Download

- URL: https://github.com/tebusuk93-kaye/mochi/raw/82b8dbd971dd3c7f918e3532c07ee0bcdc584ea5/reference-model/Atelier_Mochi_Reference_Model_V2_Stage5A_Final_v1.2.xlsx
- Commit: `82b8dbd971dd3c7f918e3532c07ee0bcdc584ea5`
- SHA256: `e844f2a8a663b068c6d08e1651753ee4868e98d97c7a5a285d26094b723591c2`
- Size: 346803 bytes
- Tests: 19 PASS / 0 FAIL / 1 NOT EVALUATED
- PR: https://github.com/tebusuk93-kaye/mochi/pull/14
