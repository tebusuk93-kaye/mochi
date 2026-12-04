# Stage 5B v1.0 Input Instructions

## Quick start (new user)

1. Open `00_Guide` — confirm workbook mode (DEMO or Production), colour legend, capacities.  
2. Set **Active Scenario** on `01_Assumptions!D5` (`Base` / `Upside` / `Downside`). Only one scenario is calculated/displayed.  
3. Confirm forecast start / horizon months documented on Assumptions (changing them requires a Python rebuild — do not edit MONTHS by hand).  
4. Edit masters `02`–`08` and plans `09`–`15F` / openings `16`.  
5. Review `36_Model Checks` → `READY` before relying on `29`–`31` FS or `32`–`34` analysis.

## Scenario path (D-109 + D-109-REV)

- Shared masters + explicit scenario overrides / inheritance retained.  
- `35S_Scenario Engine` is **DISABLED** (simultaneous comparison deferred to web).  
- Do not attempt to drive three independent FS stacks in Excel.

## Colour / layer rules

| Colour | Meaning | Where |
|---|---|---|
| Blue `#0000FF` | Editable input | DATA / CONTROL |
| Green `#008000` | Cross-sheet retrieval | CALC |
| Black `#000000` | Local calculation | CALC / OUTPUT |

Layers: DATA → CALC (17–28) → OUTPUT (29–36). No macros.

## Capacity / overflow

Append DATA rows within documented capacities (`docs/stage-5b-v1.0-capacity-register.md`). Exhaustion or sparse overflow → Model Checks **CRITICAL FAIL**.

## DEMO vs Production

| Workbook | Use |
|---|---|
| `…_Stage5B_DEMO_v1.0.xlsx` | Fixture A demo ops; training / regression |
| `…_Stage5B_Production_v1.0.xlsx` | Same architecture; DEMO ops inactivated — replace with real business data |

Do not invent real business data in Production for lender use.

## Debt / ratios

Enter contractual principal schedules for maturity/current-portion. Missing contractual info → ratios show **N/A** or **INCOMPLETE** (no invented amortization).
