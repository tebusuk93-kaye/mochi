# Stage 5B v1.1 Input Guide

1. Open `00_Guide`. Confirm DEMO vs PRODUCTION banner.  
2. Set Active Scenario `01_Assumptions!D5`.  
3. Edit forecast start `D28` (YYYY-MM) and horizon `D29` (1–36). Calendar `G40:G75` updates by formula — **no Python rebuild**. Dated plan rows do **not** move; out-of-horizon Active plans fail Model Checks.  
4. DEMO: Fixture A already loaded. PRODUCTION: enter real openings, rates, prices, wages, recipes, plans; until then readiness stays INCOMPLETE/NOT READY.  
5. Use Excel Tables / filters on plan sheets; append within capacity.  
6. Review `36_Model Checks` → FS 29–31 → analysis 32–34.

Colour: INPUT `#0000FF` · LINK `#008000` · CALC `#000000`.
