#!/usr/bin/env python3
import json
import sys
from pathlib import Path

import formulas
from openpyxl import Workbook, load_workbook


def main(outdir: str, out_json: str) -> None:
    case = Path(outdir)
    case.mkdir(parents=True, exist_ok=True)
    micro = case / "calendar_micro.xlsx"
    mwb = Workbook()
    s = mwb.active
    s.title = "01_Assumptions"
    s["D28"] = "2026-01"
    s["D29"] = 12
    for i in range(36):
        r = 40 + i
        s.cell(r, 7).value = (
            f'=IF({i + 1}>$D$29,"",'
            f'TEXT(EDATE(DATE(VALUE(LEFT($D$28,4)),VALUE(RIGHT($D$28,2)),1),{i}),"yyyy-mm"))'
        )
    mwb.save(micro)
    xl = formulas.ExcelModel().loads(str(micro)).finish()
    xl.calculate()
    xl.write(dirpath=str(case / "out"))
    mout = next((case / "out").glob("*.XLSX"))
    mrb = load_workbook(mout, data_only=True)
    # formulas writer may alter sheet title casing/spaces
    sheet = next(iter(mrb.sheetnames))
    ms = mrb[sheet]
    out = {"G40": ms["G40"].value, "G51": ms["G51"].value, "G52": ms["G52"].value, "sheet": sheet}
    Path(out_json).write_text(json.dumps(out))
    print(out, flush=True)


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
