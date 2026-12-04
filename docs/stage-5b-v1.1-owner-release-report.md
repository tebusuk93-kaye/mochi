# Stage 5B v1.1 — Owner Release Report

**Status:** Delivered for owner independent review (v1.0 NOT approved).  
**Do not merge to main. No dashboard. No simultaneous scenarios. No lender-ready claim.**

## Deliverables

| Workbook | Role | SHA-256 | Size (bytes) |
|---|---|---|---|
| `Atelier_Mochi_Reference_Model_V2_Stage5B_DEMO_v1.1.xlsx` | Populated DEMO Fixture A | `44cc277e9163cc1b6f8b65d20da5959e826593cc987604e570a61dc962b66d26` | 2207047 |
| `Atelier_Mochi_Reference_Model_V2_Stage5B_Production_v1.1.xlsx` | Same architecture; DEMO numerics cleared / plans Inactive | `d35fd5be82f95eb3a201e69b04494b98f02f7b4e33b087c56756afce80b701a5` | 2206701 |

## P0 remediations

1. **Production data separation** — opening cash/capital, min cash, tax rates, FOH/OPEX rates, DEMO prices/wages/recipe qtys cleared or inactivated; `D36` → INCOMPLETE when blanks remain. DEMO stays fully populated.
2. **Dynamic forecast calendar** — `01_Assumptions!D28/D29` drive `G40:G75` month keys. FS headers link to calendar. Dated DATA plans do **not** auto-shift; out-of-horizon Active sales → Model Checks FAIL.
3. **Layout** — `32_Profitability` Tables B/C/D below 36-month Table A. `34_Funding` summaries use full horizon `K6:K41` / `F6:F41`.
4. **Capacity** — practical CALC + seeded Excel Tables; owner targets documented for expansion.
5. **Debt/liquidity** — contractual schedules; N/A/INCOMPLETE when incomplete; funding horizon-wide.

## Freeze (DEMO M1, formulas 1.3.4)

Rev 374 / COGS 288 / NI 56; cash 876 / 1024.80 / 923.60; CM 256; BE 292.1875; ProfVal OK.

## Tests

**17 PASS / 0 FAIL / 1 NOT EVALUATED** (native Excel).  
JSON: `docs/stage5b-v11-smoke.json`

## Download

- Branch: `cursor/stage5b-v11-production-excel-0991`
- Tested XLSX commit: `d709edc5f391904d765301d0f4bd7a0f9dd64b4f`
- DEMO file: https://github.com/tebusuk93-kaye/mochi/blob/d709edc5f391904d765301d0f4bd7a0f9dd64b4f/reference-model/Atelier_Mochi_Reference_Model_V2_Stage5B_DEMO_v1.1.xlsx
- DEMO raw: https://github.com/tebusuk93-kaye/mochi/raw/d709edc5f391904d765301d0f4bd7a0f9dd64b4f/reference-model/Atelier_Mochi_Reference_Model_V2_Stage5B_DEMO_v1.1.xlsx
- Production file: https://github.com/tebusuk93-kaye/mochi/blob/d709edc5f391904d765301d0f4bd7a0f9dd64b4f/reference-model/Atelier_Mochi_Reference_Model_V2_Stage5B_Production_v1.1.xlsx
- Production raw: https://github.com/tebusuk93-kaye/mochi/raw/d709edc5f391904d765301d0f4bd7a0f9dd64b4f/reference-model/Atelier_Mochi_Reference_Model_V2_Stage5B_Production_v1.1.xlsx
- Tests: 17 PASS / 0 FAIL / 1 NOT EVALUATED
- PR: https://github.com/tebusuk93-kaye/mochi/pull/16

## Ask

Owner independent approval of Stage 5B DEMO_v1.1 + Production_v1.1. Not lender-ready.
