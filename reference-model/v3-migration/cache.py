"""Store the results of a full LibreOffice recalculation in the exported workbooks. Formulas are left untouched."""
import hashlib, json, re, shutil, sys, zipfile
from concurrent.futures import ThreadPoolExecutor
from build import ROOT, NAMES, build
from harness import recalc, TMP

SRC = re.compile(r'<c r="([A-Z]+\d+)"( s="\d+")?><f>(.*?)</f><v>[^<]*</v></c>')
CALC = re.compile(r'<c r="([A-Z]+\d+)"[^>]*?(?: t="(\w+)")?[^>]*><f[^>]*?(?:/>|>.*?</f>)(?:<v>(.*?)</v>|<v/>)?</c>')
ANYF = re.compile(r"<f>(.*?)</f>")


def fhash(path):
    h = hashlib.sha256()
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if n.startswith("xl/worksheets/sheet"):
                h.update("\n".join(ANYF.findall(z.read(n).decode())).encode())
    return h.hexdigest()


def cache(mode, slot):
    path = ROOT / NAMES[mode]
    build(mode)
    before = fhash(path)
    res, _, _ = recalc(path, slot)
    zc, zi = zipfile.ZipFile(res), zipfile.ZipFile(path)
    tmp = TMP / f"cached{slot}.xlsx"
    n = 0
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zo:
        for it in zi.infolist():
            b = zi.read(it.filename)
            if it.filename.startswith("xl/worksheets/sheet"):
                vals = {}
                for g in CALC.finditer(zc.read(it.filename).decode()):
                    t = re.search(r' t="(\w+)"', g[0][:g[0].index(">")])
                    vals[g[1]] = (t[1] if t else "n", g[3] or "")

                def rep(g):
                    nonlocal n
                    t, v = vals[g[1]]
                    n += 1
                    assert t in ("n", "str", "b"), (it.filename, g[1], t, v)
                    ty = "" if t == "n" else f' t="{t}"'
                    return f'<c r="{g[1]}"{g[2] or ""}{ty}><f>{g[3]}</f><v>{v}</v></c>'
                x = b.decode()
                y, k = SRC.subn(rep, x)
                assert k == x.count("<f>")
                b = y.encode()
            zo.writestr(zipfile.ZipInfo(it.filename, it.date_time), b, zipfile.ZIP_DEFLATED)
    assert fhash(tmp) == before
    shutil.copy(tmp, path)
    return NAMES[mode], dict(cached=n, formula_sha256=before)


if __name__ == "__main__":
    TMP.mkdir(exist_ok=True, parents=True)
    with ThreadPoolExecutor(2) as ex:
        out = dict(ex.map(lambda a: cache(*a), [(k, 10 + i) for i, k in enumerate(NAMES)]))
    (ROOT / "results_cache.json").write_text(json.dumps(out, indent=1))
    print(out)
