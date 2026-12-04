# Stage 5B v1.0 — Owner Release Report

**Status:** Delivered — awaiting owner independent review at Stage 5B gate  
**Do not merge to main. No dashboard. Do not repair 35S.**

## Deliverables

| Workbook | Role | SHA-256 | Size (bytes) |
|---|---|---|---|
| `Atelier_Mochi_Reference_Model_V2_Stage5B_DEMO_v1.0.xlsx` | Fixture A DEMO, 36-month | `4902e46e2c3f33137ba436f3ed8a7acf4a9cc5d13d53709ad1af37151c439ddc` | 1935471 |
| `Atelier_Mochi_Reference_Model_V2_Stage5B_Production_v1.0.xlsx` | Same architecture; DEMO ops inactivated | `71539fd3778ea68aff5e919a66658fe6cf8c9e70fb3d3917077aa64c3ddd81ef` | 1935236 |

## Stage 5A finalize (completed first)

- Simultaneous `35S_Scenario Engine` **DISABLED** (owner scope revision → web app).  
- Selected-scenario path only via `01_Assumptions!D5` → authoritative engine 17–34.  
- D-109-REV: shared masters + overrides retained; simultaneous deferred.

## Stage 5B highlights

- Configurable **36-month** horizon; months horizontal on 29–31; annual FY totals.  
- FOH only when Active supply pools exist for the month.  
- Expanded capacities; Guide documents extension / rebuild for start-horizon changes.  
- Debt maturity / ratios: contractual schedule or N/A/INCOMPLETE.  
- Strict DATA/CALC/OUTPUT + colour legend retained.

## Freeze (DEMO M1)

Rev 374 / COGS 288 / NI 56; cash 876 / 1024.80 / 923.60; CM 256; fixed 200; OP 56; BE 292.1875; ProfVal OK; READY.

## Tests

**33 PASS / 0 FAIL / 1 NOT EVALUATED** (native Excel).  
Machine JSON: `docs/stage5b-v10-smoke.json`  
Human table: `docs/stage-5b-v1.0-acceptance-test-results.md`

## Docs pack

Guide, decision log, worksheet register, input instructions, capacity register, numerical regression, formula-colour audit, known limitations, failed/NE tests (this folder + store mirror).

## Download

- Branch: `cursor/stage5b-production-excel-34e2`
- Tested XLSX commit (exact smoke bytes): `64aeca097591acdf6fcffa6423fd57a9dbfa43af`
- Tip docs may advance after this commit; XLSX blobs remain identical to the tested commit.
- DEMO file: https://github.com/tebusuk93-kaye/mochi/blob/64aeca097591acdf6fcffa6423fd57a9dbfa43af/reference-model/Atelier_Mochi_Reference_Model_V2_Stage5B_DEMO_v1.0.xlsx
- DEMO raw: https://github.com/tebusuk93-kaye/mochi/raw/64aeca097591acdf6fcffa6423fd57a9dbfa43af/reference-model/Atelier_Mochi_Reference_Model_V2_Stage5B_DEMO_v1.0.xlsx
- Production file: https://github.com/tebusuk93-kaye/mochi/blob/64aeca097591acdf6fcffa6423fd57a9dbfa43af/reference-model/Atelier_Mochi_Reference_Model_V2_Stage5B_Production_v1.0.xlsx
- Production raw: https://github.com/tebusuk93-kaye/mochi/raw/64aeca097591acdf6fcffa6423fd57a9dbfa43af/reference-model/Atelier_Mochi_Reference_Model_V2_Stage5B_Production_v1.0.xlsx
- DEMO SHA256: `4902e46e2c3f33137ba436f3ed8a7acf4a9cc5d13d53709ad1af37151c439ddc` · 1935471 bytes
- Production SHA256: `71539fd3778ea68aff5e919a66658fe6cf8c9e70fb3d3917077aa64c3ddd81ef` · 1935236 bytes
- Tests: 33 PASS / 0 FAIL / 1 NOT EVALUATED
- PR: https://github.com/tebusuk93-kaye/mochi/pull/15

## Ask

Owner independent approval of Stage 5B DEMO + Production workbooks.
