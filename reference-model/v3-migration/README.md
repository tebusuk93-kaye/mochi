# Atelier Mochi Financial Model V3

Requires Python 3.12, xlsxwriter, openpyxl and LibreOffice.

```
python3 cache.py        # build DEMO and Production and store recalculated results
python3 structural.py   # structural checks
python3 tests.py        # numerical checks (pass test IDs to run a subset)
python3 docs.py         # documentation in docs/
```

`python3 build.py` builds the workbooks without stored results. `split.py` separates retrieval from local calculation, and `audit.py` holds the audited field mapping.
