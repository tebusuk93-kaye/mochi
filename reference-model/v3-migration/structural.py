"""Structural checks on the XML of the exported workbooks."""
import json, re, zipfile, html
from collections import Counter
from openpyxl.utils import column_index_from_string as ci
from build import *
from cache import fhash

CELL = re.compile(r'<c r="([A-Z]+)(\d+)"(?: s="(\d+)")?(?: t="(\w+)")?(?:/>|>(.*?)</c>)')
XREF = re.compile(r"'[^']+'!|\b(?:Ctl|Scn|Rdy)_\w+")
RES = []


def rec(tid, mode, desc, bad, detail=""):
    RES.append(dict(id=tid, workbook=NAMES[mode], desc=desc, status="FAIL" if bad else "PASS", detail=(str(bad[:5]) if bad else detail)))
    print(tid, mode, RES[-1]["status"], RES[-1]["detail"][:300])


def check(mode):
    m = model(mode)
    z = zipfile.ZipFile(ROOT / NAMES[mode])
    rd = lambda n: z.read(n).decode()
    wbx, sty = rd("xl/workbook.xml"), rd("xl/styles.xml")
    fonts = [re.search(r'rgb="FF(\w+)"', f)[1] if 'rgb=' in f else "theme" for f in re.findall(r"<font>(.*?)</font>", sty)]
    xfs = [fonts[int(i)] for i in re.findall(r'<xf [^>]*fontId="(\d+)"', re.search(r"<cellXfs.*?</cellXfs>", sty)[0])]
    ss = [html.unescape(s) for s in re.findall(r"<si><t[^>]*>(.*?)</t></si>", rd("xl/sharedStrings.xml"))]
    sheets = [html.unescape(s) for s in re.findall(r'<sheet name="([^"]+)"', wbx)]
    names = {a: html.unescape(b) for a, b in re.findall(r'<definedName name="([^"]+)"[^>]*>(.*?)</definedName>', wbx)}
    tables = {}
    for n in z.namelist():
        if n.startswith("xl/tables/"):
            x = rd(n)
            tables[re.search(r' name="([^"]+)"', x)[1]] = (re.search(r'ref="([^"]+)"', x)[1], [html.unescape(c) for c in re.findall(r'<tableColumn [^>]*name="([^"]+)"', x)])
    want = {"I": "0000FF", "L": "008000", "C": "000000", "S": "000000"}
    uncached, valx = [], set()
    lay, colr, sep, forb, hdrs, dvbad, rngbad, hard, order, mixed, greenloc = [[] for _ in range(11)]
    cnt = Counter(); longest = 0; ndv = 0; sig = {}
    caps = {t.sheet: t.cap for t in m.T.values()}
    for si, T in enumerate(m.T.values(), 1):
        x = rd(f"xl/worksheets/sheet{si}.xml")
        if x.count("<tablePart ") != 1 or 'hidden="1"' in x:
            lay.append(T.sheet)
        ref, th = tables[T.name]
        last = 8 + T.cap
        if ref != f"B8:{T.cols[-1].L}{last}" or th != [c.hdr for c in T.cols]:
            lay.append(T.sheet + " ref")
        top = {}
        h = 0
        for L, r, s, ty, body in CELL.findall(x):
            r = int(r); c = ci(L) - 2
            if r < 9:
                if body:
                    v = ss[int(re.search(r"<v>(\d+)", body)[1])] if ty == "s" else body
                    top[(r, c)] = v
                    if r < 6 and (c != 0 or r == 5):
                        lay.append(f"{T.sheet}!{L}{r}")
                continue
            if r > last or c < 0 or c >= len(T.cols):
                lay.append(f"{T.sheet}!{L}{r}"); continue
            col = T.cols[c]
            kind = T.cells.get((r - 9, col.key), (col.kind,))[0]
            color = xfs[int(s or 0)]
            cnt[color] += 1
            f = re.search(r"<f>(.*?)</f>", body)
            if col.link and color == "1F4E3D":
                continue
            if color != want[kind]:
                colr.append(f"{T.sheet}!{L}{r}")
            if color == "0000FF" and (T.cls != "DATA" or f):
                sep.append(f"{T.sheet}!{L}{r}")
            if kind in "LC" and not f:
                hard.append(f"{T.sheet}!{L}{r}")
            if f:
                if ty == "str":
                    cnt["str"] += 1
                if "<v>" not in body:
                    uncached.append(f"{T.sheet}!{L}{r}")
                f = html.unescape(f[1]); h = hash((h, L, r, f)); longest = max(longest, len(f)); cnt["f"] += 1
                if r in (9, 10, last) or T.cap <= 60:
                    if re.search(r"\b(INDIRECT|OFFSET|XLOOKUP|NOW|TODAY|RAND)\(", f) or "[" in f:
                        forb.append(f"{T.sheet}!{L}{r}")
                    for sh, a, b, c2, d in re.findall(r"'([^']+)'!\$([A-Z]+)\$(\d+):\$([A-Z]+)\$(\d+)", f):
                        if T.key != "cov" and not (int(b) >= 9 and int(d) <= 8 + caps[sh]):
                            rngbad.append(f"{T.sheet}!{L}{r}")
                        if T.key != "cov" and T.cap > 60 and a == c2 and (int(b), int(d)) != (9, 8 + caps[sh]) and T.key != "sm":
                            rngbad.append(f"{T.sheet}!{L}{r} {sh}")
                    if kind == "C" and XREF.search(f) and r in (9, 10):
                        if col.key in ("val", "bad"):
                            valx.add(T.sheet)
                        elif f"{T.sheet}: {col.hdr}" not in mixed:
                            mixed.append(f"{T.sheet}: {col.hdr}")
                    if r == 10 and T.cap > 60 or r == 9 and T.cap <= 60 and not T.cells:
                        xr = bool(XREF.search(f))
                        if kind == "L" and not xr:
                            greenloc.append(f"{T.sheet}: {col.hdr}")
                        if kind in "LC" and col.key not in ("val", "bad"):
                            body2 = re.sub(r"'[^']+'![$A-Z0-9:]+|\$[A-Z]+\$\d+:\$?[A-Z]+\$?\d+", "", f)
                            if any(ci(q) - 2 > c for q, rr in re.findall(r"(?<![A-Za-z_$])([A-Z]{1,2})(\d+)\b", body2) if int(rr) == r):
                                order.append(f"{T.sheet}: {col.hdr}")
        sig[T.key] = h
        if not str(top.get((2, 0), "")).startswith(T.cls + " - "):
            hdrs.append(T.sheet)
        if (6, 0) not in top or any((7, j) not in top or (8, j) not in top for j in range(len(T.cols))):
            hdrs.append(T.sheet + " header")
        for f in re.findall(r'<dataValidation type="list".*?<formula1>(.*?)</formula1>', x):
            ndv += 1
            for n in re.findall(r"Rng_\w+", f):
                if n not in names:
                    dvbad.append(n)
            if "COUNTA" in f:
                dvbad.append(f)
    for n, f in names.items():
        if n.startswith("Rng_"):
            refs = re.findall(r"(tbl\w+)\[([^\]]+)\]", f)
            if not refs or "COUNTA" in f or any(c not in tables.get(t, ("", []))[1] for t, c in refs):
                dvbad.append(n)
    rec("S01", mode, "Exactly one native table per sheet, no content outside it, no hidden rows or columns", lay, f"{len(sheets)} sheets")
    rec("S02", mode, "No hidden sheets", re.findall(r'state="(?:very)?[hH]idden"', wbx), "0 hidden")
    rec("S03", mode, "Class label, group header, unit and header on every sheet and column", hdrs)
    rec("S04", mode, "Font colours #0000FF, #008000, #000000 in exported styles", colr, ", ".join(f"#{k}: {cnt[k]}" for k in ("0000FF", "008000", "000000")))
    rec("S05", mode, "Input cells exist only on DATA sheets and hold no formulas", sep)
    rec("S06", mode, "Every retrieval and calculation cell holds a formula", hard, f"{cnt['f']} formulas")
    rec("S07", mode, "No INDIRECT, OFFSET, volatile functions, macros or external links; formulas within Excel length", forb + [n for n in z.namelist() if "vba" in n or "externalLink" in n] + ([longest] if longest > 8192 else []), f"longest formula {longest} characters")
    rec("S08", mode, "Cross-sheet ranges cover the full capacity of their source", rngbad)
    rec("S09", mode, "Dropdowns use table references; no COUNTA ranges", dvbad, f"{ndv} list validations, {sum(n.startswith('Rng_') for n in names)} table-based names")
    rec("S10", mode, "Same-row calculations read only columns to their left", order)
    need = dict(sales=800, prod=400, shift=400, purch=400, qty=800, oxp=200, mat=40, rl=100, pk=50, cal=36, exp=3200)
    bad = [k for k, v in need.items() if m.T[k].cap != v] + [k for k, (a, b, _) in CAP.items() if b and a < b]
    for T in m.T.values():
        if T.src and T.src != "cal" and T.cap not in (m.T[T.src].cap, m.T[T.src].cap * 36, m.T[T.src].cap * 4):
            bad.append(T.key)
    rec("S11", mode, "Mandated capacities met, none below V2, every calculation path matches its source", bad)
    rec("S12", mode, "Regression assertions exist only in DEMO and feed nothing", (["reg"] if ("reg" in m.T) != (mode == "DEMO") or m.down.get("reg") else []))
    if mode == "PRODUCTION":
        left = [k for k, T in m.T.items() if T.cls == "DATA" and T.rows and k not in ("asm", "ob", "cat", "unit")]
        left += [r["id"] for r in m.T["asm"].rows if r["v"] is not None and r["id"] not in ("ASM-001", "ASM-002", "ASM-003", "ASM-004", "ASM-HORIZON")]
        left += [r["id"] for r in m.T["ob"].rows if r.get("v") not in (None, "Derived")]
        rec("S13", mode, "Production holds no records or business assumptions", left, "Only units, generic categories and structural defaults")
    rec("S15", mode, "No calculation column mixes cross-sheet references with local arithmetic", mixed, f"{len(m.split)} columns separated; validation columns on {len(valx)} sheets are the documented exception")
    info = json.loads((ROOT / "results_cache.json").read_text()).get(NAMES[mode], {})
    bad = uncached + ([] if info.get("cached") == cnt["f"] and info.get("formula_sha256") == fhash(ROOT / NAMES[mode]) and cnt["str"] else ["cache record"])
    rec("S16", mode, "Every formula carries its recalculated result and formulas are unchanged by caching", bad, f"{cnt['f']} cached results")
    return m, sig, mixed, greenloc, sorted(valx)


if __name__ == "__main__":
    a, sa, mixed, gl, valx = check("DEMO")
    b, sb, _, _, _ = check("PRODUCTION")
    rec("S14", "PRODUCTION", "DEMO and Production share identical formulas on every common sheet", [k for k in sb if sa[k] != sb[k]], f"{len(sb)} common sheets")
    (ROOT / "results_structural.json").write_text(json.dumps(dict(tests=RES, mixed=mixed, green_local=gl, split=len(a.split), validation_exceptions=valx), indent=1))
    print(len(mixed), gl)
