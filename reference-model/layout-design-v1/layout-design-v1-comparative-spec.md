# Layout Design v1 — Comparative Spec + Owner Review Gate

**Status:** FIRST DELIVERABLE ONLY — comparative design + layout prototype. **STOP for owner review.**  
**Not in scope:** migrating all 41 sheets; changing accounting policies / capacities / scenario scope; dashboards; replacing the financial engine.  
**Prototype ≠ replacement financial engine.**

## References opened

| Role | Path | Notes |
|---|---|---|
| Original (IA / usability authority) | `/cursor/stores/bc-3c8878e9-fc31-40e3-a0a6-f0e1b3d92244/reference/Financialsssss(3).xlsx` | Also at `uploads/`. `Financialsssss(3)(3).xlsx` not found; `(3)` used. |
| V2 functional / accounting | `reference-model/Atelier_Mochi_Reference_Model_V2_Stage5B_Production_v1.5.4.xlsx` | Tip `2225a19`. Production shell. |
| Normative standards | `docs/04_EXCEL_WORKBOOK_SPEC.md` §§2–7 | DATA/CALC/OUTPUT, colours, register, masters, plans |

## Principles A–D (applied in prototype)

| ID | Principle | Prototype application |
|---|---|---|
| **A** | Table orientation | One Excel Table-ready block per responsibility; one header row inside the table; no merged cells inside data rows. |
| **B** | Grouped headers | Multi-level visual headings **above** the table (category → subcategory → column → unit). Units on a dedicated row. |
| **C** | Transparent ID → retrieve → calc → result → validate | Left→right: IDs/names → green retrievals → black intermediates → black finals → validation. |
| **D** | Exact colours | INPUT `#0000FF` · LINK `#008000` · CALC `#000000` · labels/headers neutral. |

Sheet-specific guidance from §§4–7 is reflected in design notes below; **implemented only** on the five prototype areas listed by the owner.

---

## 1. Sheet-by-sheet: Original vs V2

### Original (9 sheets)

| # | Original sheet | State | Modeling role |
|---|---|---|---|
| 1 | Ingredients Master | Names + IDs; qty/price placeholders (`a`/`b`) | DATA — ingredients |
| 2 | Recipe master | Component/finished lines; name→ID XLOOKUP assist | DATA — recipes |
| 3 | Material unit cost | Green retrieve from Ingredients; black `E/D` | CALC — unit cost |
| 4 | Direct Materials | Headers only | Unfinished CALC |
| 5 | Direct Labour | Empty | Unfinished CALC |
| 6 | Unit Production Cost | Grouped DM / DL / VOH / FOH / total + `/unit` | CALC presentation |
| 7 | COGS | Grouped sold (box vs pieces) + packaging + waste = COGS | CALC / OUTPUT presentation |
| 8 | Calc | Empty | Omit |
| 9 | Raw | Empty | Omit |

### V2 Production v1.5.4 (41 sheets)

CONTROL: `00_Guide`, `01_Assumptions`  
DATA masters: `02_Materials` … `07_Trading Terms`  
DATA plans: `08_Activities` … `16_Opening Balances`, `15F_Financing Plan`, `15_Operational Keys`  
CALC: `17_Quantity` … `28_Tax`, plus `19A` / `19B`  
OUTPUT: `29_P&L` … `36_Model Checks`, `35S` (disabled), `35_Scenarios`

### Mapping (Original responsibility → V2)

| Original | V2 sheet(s) | UX gap to close in final layout |
|---|---|---|
| Ingredients Master | `02_Materials` (Entity + Price Records) | V2 is denser/effective-dated; Original clearer name-first + unit row |
| Recipe master | `03_Recipes` (Headers + Lines) | Keep name→ID assist; batch qty in header (not “for 10pc”) |
| Material unit cost | `19A_Material Unit Cost` | Preserve retrieve-then-divide; add yield path; fix unit to CAD/base |
| *(none)* | `19B_Component Cost` | Explicit intermediate stage (good; keep) |
| Direct Materials | `19_DM Calc` | Needs Original-style readable columns, not only engine keys |
| Direct Labour | `20_DL Calc` | Same |
| Unit Production Cost | `22_UPC Calc` | Restore grouped DM/DL/VOH/FOH presentation strip |
| COGS | `23_COGS Calc` | Restore sold + packaging + waste hierarchy; keep full recon |
| Calc / Raw | *(omit)* | — |

### Comparative verdict (for owner)

- **Keep from Original:** human scan path, grouped headers, unit row, green retrieve / black arithmetic, COGS = sold + waste presentation, recipe name→ID assist.
- **Keep from V2:** stable ID system, entity vs effective-dated prices, physical product vs SKU, scenario/horizon, full financial stack, validation/readiness.
- **Do not change in this deliverable:** accounting policies, capacities, scenario scope, or the 41-sheet engine.

---

## 2. Proposed final worksheet register

Unchanged from approved D-106 / Stage 0 register (39 logical + Stage 5B operational keys / financing as already shipped). Prototype does **not** migrate sheets.

| Sheet | Layer | Purpose |
|---|---|---|
| 00_Guide | CONTROL | Nav, colour legend, readiness |
| 01_Assumptions | CONTROL/DATA | Global assumptions, active scenario |
| 02_Materials | DATA — Master | Ingredients/pack/consumables + prices |
| 03_Recipes | DATA — Master | Recipe headers + lines |
| 04_Products | DATA — Master | Physical products, SKUs, compositions, pack |
| 05_Labour | DATA — Master | Roles, wages, standard tasks |
| 06_Operating Costs | DATA — Master | OH/OPEX register |
| 07_Trading Terms | DATA — Master | Suppliers, customers, channels, tax |
| 08_Activities | DATA — Plan | Activities, supply pools |
| 09_Sales Plan | DATA — Plan | Requested/approved sales + overrides |
| 10_Production Plan | DATA — Plan | Gross production |
| 11_Shift Plan | DATA — Plan | Sessions, staffing, allocation inputs |
| 12_Purchase Plan | DATA — Plan | Purchases |
| 13_OPEX Plan | DATA — Plan | Expense plans |
| 14_CAPEX Plan | DATA — Plan | Assets |
| 15 / 15F | DATA — Plan | Operational keys / financing |
| 16_Opening Balances | DATA — Plan | Openings |
| 17–28 | CALC | Quantity → revenue → costs → tax |
| 19A / 19B | CALC | Material unit cost; component cost |
| 29–34 | OUTPUT | P&L, CF, BS, profitability, ratios, funding |
| 35 / 35S | OUTPUT | Scenarios (engine disabled in Production) |
| 36_Model Checks | OUTPUT | Validation / readiness |

**Prototype sheets (illustrative only):** see §5 workbook.

---

## 3. Complete ID dictionary (design)

| Family | Pattern | Created on | Assigned / selected / derived | References |
|---|---|---|---|---|
| Material | `MAT-…` | 02_Materials Entity | Assigned by user | Recipes, prices, purchases, pack |
| Price record | `PRC-…` | 02_Materials Price Records | Assigned; **selected** by date×scenario in 19A | 19A |
| Recipe | `RCP-…` | 03_Recipes Headers | Assigned | Products, DM, UPC |
| Recipe line | `RL-…` | 03_Recipes Lines | Assigned | 19B / 19_DM |
| Component output | `CMP-…` | via Recipe Output ID | Assigned | Nested recipe lines |
| Physical product | `PRD-…` | 04_Products | Assigned | Production, UPC, COGS, SKU comps |
| Selling SKU | `SKU-…` | 04_Products | Assigned | Sales Plan, revenue, comps |
| Channel | `CH-…` | 07_Trading Terms | Assigned | Sales, prices |
| Customer | `CUST-…` | 07 | Assigned | Sales |
| Supplier | `SUP-…` | 07 | Assigned | Materials, purchases |
| Activity | `ACT-…` | 08 | Assigned | Plans |
| Supply pool | `POOL-…` | 08 | Assigned | Sales/production compatibility |
| Sales plan line | `SP-…` | 09 | Assigned | Revenue Calc |
| Production plan | `PP-…` | 10 | Assigned | Quantity Calc |
| Shift | `SH-…` | 11 | Assigned | DL Calc |
| Labour role | `LAB-…` | 05 | Assigned | Shifts |
| Session | `SES-…` | 11 | Assigned | Shifts, OH |
| Purchase | `PU-…` | 12 | Assigned | WC/DM |
| Operational key | `OK-…` | 15 | Assigned / keyed | Quantity, COGS |
| Scenario | `Base` / `Upside` / `Downside` | 01 | **Selected** active scenario | All plans/prices |
| Calendar month | `YYYY-MM` | 01 derived keys | **Derived** from start+horizon | Plans, FS |
| Validation | `OK` / `INVALID` / `N/A` / `FAIL` | CALC | **Derived** | Readiness |

**Field classes:** INPUT (blue) · LINK (green) · CALC (black) · METADATA (labels/IDs as structural) · OUTPUT (presentation links).

---

## 4. End-to-end user input workflow

```
1. CONTROL     Confirm scenario, calendar, burden/yield, tax, min cash
2. MASTERS     Materials (+prices) → Recipes → Products/SKUs → Labour → OH → Trading Terms
3. PLANS       Activities/Pools → Sales → Production → Shifts → Purchases → OPEX/CAPEX/Financing → Openings
4. ENGINE      (existing V2 CALC — not redesigned here) Quantity → Revenue → 19A→19B→DM→DL→OH→UPC→COGS → WC/Tax
5. OUTPUT      P&L / CF / BS / Profitability / Ratios / Funding / Model Checks
6. VALIDATE    Fix INVALID/INCOMPLETE; do not treat missing as zero
```

**Prototype path (illustrative DEMO only):**  
Ingredients Master → Material Unit Cost → Recipe Master → Unit Production Cost → Sales Plan → COGS  
(Uses Fixture-A-style demo numbers; does not drive the Production engine.)

---

## 5. Prototype workbook

| File | Purpose |
|---|---|
| `reference-model/Atelier_Mochi_Layout_Prototype_v1.xlsx` | Illustrative layout only |
| Store copy | `docs/Atelier_Mochi_Layout_Prototype_v1.xlsx` |
| SHA-256 | `2f899d794d3cdd5f2b98464477e9d6e31f9130c59a58da70f121e5cd42890048` |
| Bytes | 16796 |

Sheets: `00_Prototype_Guide`, `Ingredients Master`, `Material Unit Cost`, `Recipe Master`, `Unit Production Cost`, `Sales Plan`, `COGS`.

### Design notes (§§4–7 → prototype only)

| Sheet | Spec cue | Layout choice |
|---|---|---|
| Ingredients Master | §6 Materials entity | Name + ID first; unit row for qty/price; blue inputs |
| Material Unit Cost | §2.3 local calc; §6→19A | Green retrieve qty+price; black `price/qty`; unit CAD/base (not g/CAD) |
| Recipe Master | §6 Recipes; name→ID assist | Component type + Components name (blue); ID via XLOOKUP (green); qty blue; batch size note in header |
| Unit Production Cost | §2.6 UPC hierarchy | Grouped DM \| DL \| Allocated OH (V/F) \| total; `/unit` row; illustrative blacks |
| Sales Plan | §7 Sales | Plan IDs + qty inputs only; no revenue arithmetic |
| COGS | §2.6 COGS hierarchy | Unit UPC (green) → sold (box/pieces) → packaging → waste → COGS; left→right |

---

## 6. Owner review checklist

- [ ] Principles A–D acceptable as stated  
- [ ] Original→V2 mapping accepted  
- [ ] Register remains D-106 (no sheet migration this step)  
- [ ] ID dictionary complete enough  
- [ ] Workflow order acceptable  
- [ ] Prototype column order / colours / grouped headers approved or markups provided  
- [ ] Confirm next step **after** approval (layout pass on live V2 sheets vs rebuild)

**STOP.** No further migration until owner review.
