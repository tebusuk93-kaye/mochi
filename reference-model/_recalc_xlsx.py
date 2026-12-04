#!/usr/bin/env python3
"""Child-process formulas recalc helper (releases RSS on exit)."""
import sys
from pathlib import Path

import formulas


def main(path: str, outdir: str) -> None:
    p = Path(path)
    out = Path(outdir)
    out.mkdir(parents=True, exist_ok=True)
    xl = formulas.ExcelModel().loads(str(p)).finish()
    xl.calculate()
    xl.write(dirpath=str(out))


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
