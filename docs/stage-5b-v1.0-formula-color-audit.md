# Stage 5B v1.0 Formula Colour Audit

**Standard (D-108 / Guide):** INPUT `#0000FF` · LINK `#008000` · CALC `#000000`

## Sample (smoke T27)

| Cell | Expected | Observed |
|---|---|---|
| `09_Sales Plan!H4` (plan input) | blue `#0000FF` | PASS |
| `29_P&L!B4` (local calc / presentation) | black `#000000` | PASS |

## Policy retained

1. Blue only on editable DATA / CONTROL inputs.  
2. Green on pure cross-sheet retrieval into CALC (XLOOKUP / SUMIFS / COUNTIFS pulls).  
3. Black on local arithmetic after retrieval (L→R).  
4. No macros, circular refs, plugs, or hardcoded derived FS totals.

## Scope note

Full-workbook colour crawl of all ~170k formula cells is not re-run each build; Stage 5B inherits Stage 1–4 colouring for unchanged paths and applies the same writer helpers for new 36-month FS/analysis columns. Spot audit + smoke T27 gate the release.
