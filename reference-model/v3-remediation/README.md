# Atelier Mochi Financial Model V3 v1.1

Targeted remediation of `../v3-migration` (v1.0), which is left unchanged. Requires Python 3.12, xlsxwriter, openpyxl and LibreOffice with python3-uno.

```
python3 cache.py        # build DEMO and Production and store recalculated results
python3 structural.py   # static inspection of the exported workbooks
python3 tests.py        # numerical cases (pass test IDs to run a subset)
python3 perf.py         # timing and save-and-reopen for v1.0 and v1.1
python3 compare.py      # compare v1.0 and v1.1 results
```

`ids.py` holds the ID families and the v1.0 to v1.1 mapping. `layout.py` assigns colours, technical column groups and sheet groups.
