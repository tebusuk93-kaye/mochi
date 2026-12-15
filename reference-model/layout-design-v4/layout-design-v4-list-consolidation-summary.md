# Atelier Mochi Layout Prototype v4 - List Consolidation Summary

Workbook: `Atelier_Mochi_Layout_Prototype_v4.xlsx` (SHA-256 `935e84a7438393dda385183bcfa58ba1fc2a3805dd4c79b69cb531e5d5010de3`).

## Five List sheets: three became purposeful masters or a calendar, two were removed

| v3 sheet | v4 outcome | Why |
|---|---|---|
| List Codes | **Category Master** (SUPPORT) | Allowed values of enumerations with a Description, one row per allowed value, grouped in contiguous category blocks addressed by `Cat_*` names |
| List Units | **Unit Conversion Master** (SUPPORT) | Unit, dimension, base unit, conversion factor. Package units carry no conversion (a package conversion is per ingredient). Base unit and factor are the single source of truth for every unit conversion |
| List Months | **Forecast Calendar** (CALC, derived only) | 36 months generated from `Ctl_Start`, `Ctl_Horizon`, `Ctl_FYStart`; no typed month list; fiscal year and active flag derived |
| List Recipe Inputs | **Removed** | Replaced by a type-dependent dropdown on Recipe Composition Input ID |
| List Packaging Targets | **Removed** | Replaced by a type-dependent dropdown on Packaging Composition Target ID |

## Type-dependent references (no helper table)

| Sheet | Column | Data validation list source |
|---|---|---|
| Recipe Composition | Input ID | `IF($D11="Ingredient", Rng_MaterialID, Rng_RecipeID)` (row-relative to Input Type) |
| Packaging Composition | Target ID | `IF($B10="Physical Product", Rng_ProductID, Rng_SKUID)` (row-relative to Target Type) |

Both are ordinary data-validation list formulas evaluated against the Master ID ranges, so a new master record appears in the dropdown immediately. The verifier evaluates the IF source row by row against the actual cell values (17 type-dependent cells) and checks the type-change cases (type changed alone, type and ID changed together).

**No dropdown-helper table was added.** The Names, IDs, types and derived stage/driver are all in their own masters or compositions. Nothing in the workbook exists only to feed a dropdown.

### Known limitations of this approach

- A type-dependent dropdown cannot exclude ineligible items on its own: the Recipe Composition list for `Component Recipe` shows every Recipe ID, including Finished Product recipes. An ineligible choice is rejected by the Validation column (`INPUT NOT ELIGIBLE`), never silently costed.
- Dropdowns list every ID in the master, including Inactive records, because filtering would require a helper list. An inactive record that is still referenced is flagged `INACTIVE ...` in Validation (see the deactivation rules in the acceptance report).
- The named ID ranges span the table body including spare rows, so Excel can show blank entries at the end of a list (NE3 in the acceptance report, not testable without Excel).
- Changing Input Type without changing Input ID leaves a stale ID in the cell; it is flagged `INPUT ID NOT FOUND FOR TYPE` / `TARGET ID NOT VALID FOR TYPE`.

## Support sheets retained and why they cannot be a direct Master reference

| Sheet | Class | Purpose | Why it cannot be replaced by a direct reference to an existing Master |
|---|---|---|---|
| Assumptions | SUPPORT | Seven business controls (scenario, as-of, forecast start, reporting month, horizon, fiscal-year start, reporting key) addressed by `Ctl_*` names | Controls are single global values with no entity, no ID master and no natural home on any business Master; they are the one place a user changes the period or scenario |
| Category Master | SUPPORT | Allowed values and descriptions for 15 enumerations | Enumerations are not business entities and have no Master of their own; one table with a Category column is the smallest design (v3 needed the same list inside List Codes) and keeps dropdowns controlled |
| Unit Conversion Master | SUPPORT | Unit symbols, dimension, base unit, conversion factor | Units are a controlled vocabulary shared by ingredients, recipes, packaging and prices. The conversion factor must live once; storing it on each ingredient or recipe line would duplicate it |
| Forecast Calendar | CALC | The 36 forecast months, fiscal year and active flag | Derived only (formulas from the controls). It is the source for month dropdowns and for validating that every plan month and the reporting month is a real forecast period; a typed month list would be a redundant input |

The four GUIDE sheets (Start Here, User Guide, Navigation, ID Dictionary) are documentation tables, not dropdown sources and not calculation inputs.

## Redundant inputs eliminated

| Where (v3) | v3 input | v4 treatment |
|---|---|---|
| Every cross-reference column | Typed or picked `Name [ID]` label and a Pick-list Label column | The ID alone is selected; the name is a green retrieved cell next to it |
| Ingredients Master | Base unit | Derived from the Unit Conversion Master (dimension of the purchase unit or package content unit) |
| Ingredients Master | Base units per purchase unit | Derived: unit factor, or package content quantity x content-unit factor for package units |
| Ingredients Master | Package content quantity/unit | Entered only when the purchase unit is a Package-dimension unit (verified: kg/L/g purchase units carry none) |
| Supplier Price Master | Price record ID | Derived key from material, supplier, scenario and effective date |
| Recipe Composition | Recipe line ID | Derived key from parent recipe, input type and input |
| SKU Composition | Composition ID | Derived key |
| Packaging Composition | Packaging composition ID | Derived key |
| Packaging Composition | Application stage | Derived from Target Type (Physical Product = Production, Selling SKU = Sale) |
| Packaging Composition | Consumption driver | Derived from Target Type (Per sellable unit / Per selling unit sold) |
| Selling SKU Master | SKU type | Derived from SKU Composition (Bundle when the SKU has more than one composition line, otherwise Single) |
| Labour Master | Loaded hourly wage | Derived: Base Wage x (1 + Employer Burden) |
| Production Plan, Sales Plan | Plan line ID | Derived key |
| Forecast months | Typed month list | Forecast Calendar derived from Ctl_Start |
| Assumptions | Assumption ID, unit, data status, purpose columns typed per row | One static control table: Control ID, Setting, Value (the only input), Unit, Meaning |

## Counts

- Worksheets: v3 41, v4 40.
- Columns across all tables: 418; by class: Manual business input 53; Controlled dropdown input 59; Cross-sheet retrieval 145; Local calculation 81; Automatically derived classification 17; Validation result 31; Static structural data 32.
- Typed/picked `Name [ID]` or pick-list label columns: v3 196 detector findings, v4 0 (negative control X2 rejects v3).
