#!/usr/bin/env python3
"""Continue Stage 5B v1.2 patches after partial apply."""

from __future__ import annotations

import ast
import re
from pathlib import Path

BUILD = Path(__file__).resolve().parent / "build_stage5b_v12.py"
FS = Path(__file__).resolve().parent / "stage5b_v12_fs.py"
AN = Path(__file__).resolve().parent / "stage5b_v12_analysis.py"


def main() -> None:
    b = BUILD.read_text()

    bad = (
        "    prod_gate = (\n"
        "        'IF(AND('01_Assumptions'!D31=\"PRODUCTION\",\n"
        "        'ISNUMBER(SEARCH(\"INCOMPLETE\",'01_Assumptions'!D36&\"\"))),'\n"
        "        '\"NOT READY\",\n"
        "    )"
    )
    # Exact broken text from file:
    bad = """    prod_gate = (
        'IF(AND('01_Assumptions'!D31="PRODUCTION",'
        'ISNUMBER(SEARCH("INCOMPLETE",'01_Assumptions'!D36&"")),'
        '"NOT READY",'
    )"""
    good = """    prod_gate = (
        "IF(AND('01_Assumptions'!D31=\\"PRODUCTION\\","
        "ISNUMBER(SEARCH(\\"INCOMPLETE\\",'01_Assumptions'!D36&\\"\\")),"
        "\\"NOT READY\\","
    )"""
    if bad not in b:
        i = b.find("prod_gate")
        raise SystemExit("prod_gate missing:\n" + repr(b[i : i + 220]))
    b = b.replace(bad, good, 1)
    print("fixed prod_gate")

    old_d36 = """    meta(ws, 36, 1, "Production assumption completeness")
    calc(
        ws,
        36,
        4,
        f'=IF(OR(D27="",D20="",D21="",{cash_cell}="",{equity_cell}="",'
        f'\\'06_Operating Costs\\'!H4="",'\\'06_Operating Costs\\'!H6=""),'
        f'"INCOMPLETE — enter real assumptions","OK")',
    )"""
    new_d36 = """    meta(ws, 36, 1, "Production assumption completeness")
    # Missing ≠ explicit zero: blanks required for tax/liquidity/openings/FOH/OPEX
    calc(
        ws,
        36,
        4,
        f'=IF(OR(D27="",D20="",D21="",D22="",D23="",D24="",D25="",'
        f'{cash_cell}="",{equity_cell}="",'
        f'\\'06_Operating Costs\\'!H4="",'\\'06_Operating Costs\\'!H6=""),'
        f'"INCOMPLETE — missing required: min cash / tax rates / openings / FOH-OPEX rates",'
        f'"OK")',
    )"""
    if old_d36 not in b:
        i = b.find("Production assumption completeness")
        raise SystemExit("d36 missing:\n" + repr(b[i - 20 : i + 400]))
    b = b.replace(old_d36, new_d36, 1)
    print("fixed d36")

    if "def apply_formula_color_audit" not in b:
        audit = '''
def apply_formula_color_audit(wb) -> None:
    """Blue inputs / green cross-sheet retrieval / black local calc."""
    import re as _re
    for sheet in wb.sheetnames:
        ws = wb[sheet]
        max_r = min(ws.max_row or 1, 8000)
        max_c = min(ws.max_column or 1, 60)
        for row in ws.iter_rows(min_row=1, max_row=max_r, max_col=max_c):
            for cell in row:
                v = cell.value
                if not isinstance(v, str) or not v.startswith("="):
                    continue
                has_cross = ("'" in v and "!" in v) or _re.search(r"[A-Za-z_][A-Za-z0-9_ ]*!", v)
                rgb = None
                try:
                    if cell.font and cell.font.color and cell.font.color.rgb:
                        rgb = str(cell.font.color.rgb)[-6:].upper()
                except Exception:
                    rgb = None
                if has_cross:
                    if rgb != "008000":
                        cell.font = Font(
                            color="008000",
                            name=(cell.font.name if cell.font else None) or "Calibri",
                            size=(cell.font.size if cell.font else None) or 11,
                            bold=bool(cell.font.bold) if cell.font else False,
                        )
                else:
                    if rgb == "008000":
                        cell.font = Font(
                            color="000000",
                            name=(cell.font.name if cell.font else None) or "Calibri",
                            size=(cell.font.size if cell.font else None) or 11,
                            bold=bool(cell.font.bold) if cell.font else False,
                        )


'''
        b = b.replace(
            "def finalize_usability(wb) -> None:\n",
            audit + "def finalize_usability(wb) -> None:\n",
            1,
        )
        print("added apply_formula_color_audit")

    fin_body = b.split("def finalize_usability")[1].split("def style_header")[0]
    if "apply_formula_color_audit(wb)" not in fin_body:
        old = (
            '            f"overflow pad {OVERFLOW_PAD} → CRITICAL if exceeded"\n'
            "        )\n"
        )
        new = old + "\n    apply_formula_color_audit(wb)\n"
        idx = b.find("def finalize_usability")
        idx2 = b.find(old, idx)
        if idx2 < 0:
            raise SystemExit("finalize end marker missing")
        b = b[:idx2] + new + b[idx2 + len(old) :]
        print("wired color audit call")

    if "OK — DEMO populated" not in b:
        m = re.search(r"write_forecast_calendar\([^\n]+\)\n", b)
        if not m:
            raise SystemExit("write_forecast_calendar call missing")
        insert = (
            m.group(0)
            + '    meta(wb["01_Assumptions"], 36, 1, "Production assumption completeness")\n'
            + "    calc(wb[\"01_Assumptions\"], 36, 4, '=\"OK — DEMO populated\"')\n"
        )
        b = b.replace(m.group(0), insert, 1)
        print("added DEMO D36")

    b = b.replace("Stage5B_DEMO_v1.1", "Stage5B_DEMO_v1.2")
    b = b.replace("Stage5B_PRODUCTION_v1.1", "Stage5B_PRODUCTION_v1.2")
    BUILD.write_text(b)
    print("BUILD written")

    # --- FS ---
    f = FS.read_text()

    old = """    for i, month in enumerate(MONTHS):
        r = r0 + 3 + i
        inp(ws, r, 1, month)
        inp(ws, r, 2, i + 1)
        # Store as date serial via formula DATE() — derived from month key YYYY-MM
        y_s, m_s = month.split("-")
        _g("calc")(ws, r, 3, f"=DATE({int(y_s)},{int(m_s)},1)")
"""
    new = """    for i, month in enumerate(MONTHS):
        r = r0 + 3 + i
        _g("link")(ws, r, 1, f"={_cal(i)}")
        _g("calc")(ws, r, 2, f'=IF(A{r}="","",{i + 1})')
        _g("calc")(
            ws,
            r,
            3,
            f'=IF(A{r}="","",DATE(VALUE(LEFT(A{r},4)),VALUE(RIGHT(A{r},2)),1))',
        )
"""
    if old not in f:
        raise SystemExit("FS month helper not found")
    f = f.replace(old, new, 1)
    print("FS month helper")

    lines = f.splitlines(keepends=True)
    out = []
    loop_var = "i"
    for line in lines:
        m = re.search(r"for (\w+), month in enumerate\(MONTHS\)", line)
        if m:
            loop_var = m.group(1)
        stripped = line.strip()
        if stripped == "inp(ws, r, 1, month)":
            indent = line[: len(line) - len(line.lstrip())]
            line = f'{indent}_g("link")(ws, r, 1, f"={{_cal({loop_var})}}")\n'
        elif stripped == "inp(ws, r, 2, month)":
            indent = line[: len(line) - len(line.lstrip())]
            line = f'{indent}_g("link")(ws, r, 2, f"={{_cal({loop_var})}}")\n'
        out.append(line)
    f = "".join(out)
    print("FS inp→link month keys")

    old_fy = """    ws.cell(row=3, column=1, value="Line Item")
    for i, m in enumerate(MONTHS):
        ws.cell(row=3, column=2 + i, value=m)
    ws.cell(row=3, column=total_col, value="Total")
    # Annual year columns
    years = sorted({int(m[:4]) for m in MONTHS})
    year_cols = {}
    for yi, y in enumerate(years):
        c = total_col + 1 + yi
        year_cols[y] = c
        ws.cell(row=3, column=c, value=f"FY{y}")
    style_header(ws, 3, total_col + len(years))
"""
    new_fy = """    ws.cell(row=3, column=1, value="Line Item")
    for i, m in enumerate(MONTHS):
        _g("link")(ws, 3, 2 + i, f"={_cal(i)}")
    ws.cell(row=3, column=total_col, value="Total")
    # Annual year columns — formula-driven from calendar (not hardcoded FY2026–28)
    year_cols = {}
    for yi in range(3):
        c = total_col + 1 + yi
        year_cols[yi] = c
        idx = min(yi * 12, n_m - 1)
        _g("calc")(
            ws,
            3,
            c,
            f'=IF({_cal(idx)}="","",'
            f'IF(AND({yi}>0,LEFT({_cal(idx)},4)=LEFT({_cal(max(idx-12,0))},4)),"",'
            f'"FY"&LEFT({_cal(idx)},4)))',
        )
    style_header(ws, 3, total_col + 3)
"""
    if old_fy not in f:
        raise SystemExit("P&L FY block missing")
    f = f.replace(old_fy, new_fy, 1)
    print("P&L FY headers")

    wraps = [
        (
            'calc(ws, r, c, f"=\'23_COGS Calc\'!C{mr}")',
            "calc(ws, r, c, f'=IF({_cal(mi)}=\"\",\"\",N(\\'23_COGS Calc\\'!C{mr}))')",
        ),
        (
            'calc(ws, r, c, f"=\'23_COGS Calc\'!J{mr}")',
            "calc(ws, r, c, f'=IF({_cal(mi)}=\"\",\"\",N(\\'23_COGS Calc\\'!J{mr}))')",
        ),
        (
            'calc(ws, r, c, f"=N({opex[\'excl_by_month\'][month]})")',
            "calc(ws, r, c, f'=IF({_cal(mi)}=\"\",\"\",N({opex[\"excl_by_month\"][month]}))')",
        ),
        (
            'calc(ws, r, c, f"=N({opex[\'nonmfg_by_month\'][month]})")',
            "calc(ws, r, c, f'=IF({_cal(mi)}=\"\",\"\",N({opex[\"nonmfg_by_month\"][month]}))')",
        ),
        (
            'calc(ws, r, c, f"=N({opex[\'total_by_month\'][month]})")',
            "calc(ws, r, c, f'=IF({_cal(mi)}=\"\",\"\",N({opex[\"total_by_month\"][month]}))')",
        ),
        (
            'calc(ws, r, c, f"=N({debt[\'interest_by_month\'][month]})")',
            "calc(ws, r, c, f'=IF({_cal(mi)}=\"\",\"\",N({debt[\"interest_by_month\"][month]}))')",
        ),
        (
            'calc(ws, r, c, f"=N({debt[\'fee_by_month\'][month]})")',
            "calc(ws, r, c, f'=IF({_cal(mi)}=\"\",\"\",N({debt[\"fee_by_month\"][month]}))')",
        ),
        (
            'calc(ws, r, c, f"=\'28_Tax Calc\'!J{tax_first+mi}")',
            "calc(ws, r, c, f'=IF({_cal(mi)}=\"\",\"\",N(\\'28_Tax Calc\\'!J{tax_first+mi}))')",
        ),
    ]
    # File uses double quotes with nested single for sheet names
    wraps = [
        (
            "calc(ws, r, c, f\"='23_COGS Calc'!C{mr}\")",
            "calc(ws, r, c, f'=IF({_cal(mi)}=\"\",\"\",N(\\'23_COGS Calc\\'!C{mr}))')",
        ),
        (
            "calc(ws, r, c, f\"='23_COGS Calc'!J{mr}\")",
            "calc(ws, r, c, f'=IF({_cal(mi)}=\"\",\"\",N(\\'23_COGS Calc\\'!J{mr}))')",
        ),
        (
            'calc(ws, r, c, f"=N({opex[\'excl_by_month\'][month]})")',
            "calc(ws, r, c, f'=IF({_cal(mi)}=\"\",\"\",N({opex[\"excl_by_month\"][month]}))')",
        ),
        (
            'calc(ws, r, c, f"=N({opex[\'nonmfg_by_month\'][month]})")',
            "calc(ws, r, c, f'=IF({_cal(mi)}=\"\",\"\",N({opex[\"nonmfg_by_month\"][month]}))')",
        ),
        (
            'calc(ws, r, c, f"=N({opex[\'total_by_month\'][month]})")',
            "calc(ws, r, c, f'=IF({_cal(mi)}=\"\",\"\",N({opex[\"total_by_month\"][month]}))')",
        ),
        (
            'calc(ws, r, c, f"=N({debt[\'interest_by_month\'][month]})")',
            "calc(ws, r, c, f'=IF({_cal(mi)}=\"\",\"\",N({debt[\"interest_by_month\"][month]}))')",
        ),
        (
            'calc(ws, r, c, f"=N({debt[\'fee_by_month\'][month]})")',
            "calc(ws, r, c, f'=IF({_cal(mi)}=\"\",\"\",N({debt[\"fee_by_month\"][month]}))')",
        ),
        (
            "calc(ws, r, c, f\"='28_Tax Calc'!J{tax_first+mi}\")",
            "calc(ws, r, c, f'=IF({_cal(mi)}=\"\",\"\",N(\\'28_Tax Calc\\'!J{tax_first+mi}))')",
        ),
    ]
    for old_w, new_w in wraps:
        if old_w in f:
            f = f.replace(old_w, new_w)
            print("wrapped", old_w[:48])
        else:
            print("MISSING wrap", old_w[:60])

    old_ann = """        for y, yc in year_cols.items():
            idxs = [mi for mi, m in enumerate(MONTHS) if int(m[:4]) == y]
            if not idxs:
                calc(ws, r, yc, '=""')
            else:
                calc(
                    ws,
                    r,
                    yc,
                    "=" + "+".join(f"N({col_letter(mi)}{r})" for mi in idxs),
                )
"""
    new_ann = """        for yi, yc in year_cols.items():
            last_m = col_letter(n_m - 1)
            yc_l = get_column_letter(yc)
            calc(
                ws,
                r,
                yc,
                f'=IF({yc_l}$3="","",'
                f'SUMPRODUCT((LEFT($B$3:{last_m}$3,4)=RIGHT({yc_l}$3,4))*'
                f'(IF(ISNUMBER(B{r}:{last_m}{r}),N(B{r}:{last_m}{r}),0))))',
            )
"""
    print("annual sum occurrences", f.count(old_ann))
    f = f.replace(old_ann, new_ann)

    f = f.replace(
        "ws.cell(row=3, column=2 + i, value=m)",
        '_g("link")(ws, 3, 2 + i, f"={_cal(i)}")',
    )

    pattern = """    years = sorted({int(m[:4]) for m in MONTHS})
    year_cols = {}
    for yi, y in enumerate(years):
        c = total_col + 1 + yi
        year_cols[y] = c
        ws.cell(row=3, column=c, value=f"FY{y}")
    style_header(ws, 3, total_col + len(years))
"""
    new_pat = """    year_cols = {}
    for yi in range(3):
        c = total_col + 1 + yi
        year_cols[yi] = c
        idx = min(yi * 12, n_m - 1)
        _g("calc")(
            ws,
            3,
            c,
            f'=IF({_cal(idx)}="","",'
            f'IF(AND({yi}>0,LEFT({_cal(idx)},4)=LEFT({_cal(max(idx-12,0))},4)),"",'
            f'"FY"&LEFT({_cal(idx)},4)))',
        )
    style_header(ws, 3, total_col + 3)
"""
    print("CF/BS FY blocks", f.count(pattern))
    f = f.replace(pattern, new_pat)

    old_der = """    for mi in range(n_m):
        cl = col_letter(mi)
        calc(
            ws,
            6,
            mi + 2,
            f'=IF(OR(NOT(ISNUMBER({cl}4)),NOT(ISNUMBER({cl}5))),"",N({cl}4)-N({cl}5))',
        )
"""
    new_der = """    for mi in range(n_m):
        cl = col_letter(mi)
        calc(
            ws,
            6,
            mi + 2,
            f'=IF({_cal(mi)}="","",IF(OR(NOT(ISNUMBER({cl}4)),NOT(ISNUMBER({cl}5))),"",N({cl}4)-N({cl}5)))',
        )
"""
    if old_der in f:
        f = f.replace(old_der, new_der, 1)
        print("wrapped GP blanking")

    FS.write_text(f)
    print("FS written")

    # --- Analysis ---
    a = AN.read_text()
    old_cur = """        # Current debt = contractual principal due within next 12 months from debt schedule (col H)
        # Horizon <12m: sum remaining scheduled principal in model months only — do not invent repayments.
        # Contractual maturity uses financing custom principal schedule; incomplete → N/A/INCOMPLETE.
        calc(
            wf,
            r,
            14,
            f"=SUMIFS('26_Debt Calc'!$H${debt_first}:$H${debt_last},"
            f"'26_Debt Calc'!$B${debt_first}:$B${debt_last},A{r})",
        )
"""
    new_cur = """        # Current debt = next-12-month contractual principal (not current-month only).
        # Horizon <12m: sum remaining in-horizon scheduled principal only — no invented repayments.
        nxt = "+".join(
            f"SUMIFS('26_Debt Calc'!$H${debt_first}:$H${debt_last},"
            f"'26_Debt Calc'!$B${debt_first}:$B${debt_last},{cal_cell(j)})"
            for j in range(i, min(i + 12, len(MONTHS)))
        ) or "0"
        calc(
            wf,
            r,
            14,
            f'=IF(OR($B$4="INVALID",A{r}=""),"INCOMPLETE",'
            f'IF(COUNTIF(\\'15F_Financing Plan\\'!$M$4:$M$33,"Active")=0,0,{nxt}))',
        )
"""
    if old_cur not in a:
        raise SystemExit("funding current debt block missing")
    a = a.replace(old_cur, new_cur, 1)
    print("funding next-12 current portion")
    AN.write_text(a)
    print("AN written")

    for p in (BUILD, FS, AN):
        try:
            ast.parse(p.read_text())
            print("SYNTAX OK", p.name)
        except SyntaxError as e:
            print("SYNTAX FAIL", p.name, e)
            raise


if __name__ == "__main__":
    main()
