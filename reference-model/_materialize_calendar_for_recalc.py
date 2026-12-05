#!/usr/bin/env python3
"""Create a recalc twin: evaluate D28/D29 calendar, materialize month-key formulas as values.

Keeps all other formulas intact. Used only for formulas 1.3.4 numerical evidence when the
fully live-calendar workbook OOMs the memcg. Delivered DEMO/Production keep live links.
"""

from __future__ import annotations

import re
import sys
from pathlib import Path

import formulas
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

FONT_CALC = Font(color="000000", name="Calibri", size=11)


def eval_calendar(start: str, horizon: int) -> list[str | None]:
    """Evaluate G40:G75 formulas for given D28/D29 via a tiny workbook."""
    micro = Path("/tmp/_cal_micro.xlsx")
    mwb = Workbook()
    s = mwb.active
    s.title = "01_Assumptions"
    s["D28"] = start
    s["D29"] = horizon
    for i in range(36):
        r = 40 + i
        s.cell(r, 7).value = (
            f'=IF({i + 1}>$D$29,"",'
            f'TEXT(EDATE(DATE(VALUE(LEFT($D$28,4)),VALUE(RIGHT($D$28,2)),1),{i}),"yyyy-mm"))'
        )
    mwb.save(micro)
    outdir = Path("/tmp/_cal_micro_out")
    if outdir.exists():
        import shutil

        shutil.rmtree(outdir)
    outdir.mkdir(parents=True)
    xl = formulas.ExcelModel().loads(str(micro)).finish()
    xl.calculate()
    xl.write(dirpath=str(outdir))
    mout = next(outdir.glob("*.XLSX"))
    mrb = load_workbook(mout, data_only=True)
    ms = mrb[next(iter(mrb.sheetnames))]
    keys = [ms.cell(40 + i, 7).value for i in range(36)]
    mrb.close()
    return keys


def materialize(src: Path, dst: Path, start: str = "2026-01", horizon: int = 36) -> None:
    keys = eval_calendar(start, horizon)
    idx_of = {f"BR{40 + i}": keys[i] for i in range(36)}
    # also bare forms
    cal_re = re.compile(
        r"^=(?:'01_Assumptions'!\$G\$(\d+)|'01_Assumptions'!G(\d+)|BR(\d+))$",
        re.I,
    )
    wb = load_workbook(src)
    converted = 0
    for sheet in wb.sheetnames:
        if sheet in (
            "09_Sales Plan",
            "10_Production Plan",
            "11_Shift Plan",
            "12_Purchase Plan",
            "13_OPEX Plan",
            "14_CAPEX Plan",
            "15_Operational Keys",
            "15F_Financing Plan",
            "16_Opening Balances",
            "02_Materials",
            "03_Recipes",
            "04_Products",
            "05_Labour",
            "06_Operating Costs",
            "07_Trading Terms",
            "08_Activities",
        ):
            continue
        ws = wb[sheet]
        for row in ws.iter_rows(
            min_row=1,
            max_row=min(ws.max_row or 1, 8000),
            max_col=min(ws.max_column or 1, 70),
        ):
            for cell in row:
                v = cell.value
                if not isinstance(v, str) or not v.startswith("="):
                    continue
                m = cal_re.match(v.strip())
                if not m:
                    continue
                g = m.group(1) or m.group(2) or m.group(3)
                gi = int(g)
                if 40 <= gi <= 75:
                    cell.value = keys[gi - 40]
                    cell.font = FONT_CALC
                    converted += 1
    # Keep Assumptions G40:G75 live (small)
    wb.save(dst)
    print(f"wrote {dst} materialized_month_keys={converted}", flush=True)


if __name__ == "__main__":
    materialize(Path(sys.argv[1]), Path(sys.argv[2]))
