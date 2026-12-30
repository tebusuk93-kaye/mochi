"""Recalculate exported workbooks with LibreOffice and patch input cells in place."""
import datetime as dt, json, os, re, shutil, subprocess, time, zipfile, resource
from pathlib import Path
from xml.sax.saxutils import escape
import openpyxl
from core import R0
from ids import mig

TMP = Path(os.environ.get("V3TMP", "/tmp/v3run"))
XCU = '''<?xml version="1.0" encoding="UTF-8"?><oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item></oor:items>'''


def serial(d):
    return (d - dt.date(1899, 12, 30)).days


def recalc(path, slot=0):
    prof = TMP / f"prof{slot}"
    (prof / "user").mkdir(parents=True, exist_ok=True)
    (prof / "user" / "registrymodifications.xcu").write_text(XCU)
    out = TMP / f"out{slot}"
    out.mkdir(exist_ok=True)
    (out / Path(path).name).unlink(missing_ok=True)
    t = time.time()
    p = subprocess.Popen(["soffice", f"-env:UserInstallation=file://{prof}", "--headless", "--calc", "--convert-to", "xlsx", "--outdir", str(out), str(path)], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    peak = 0
    while p.poll() is None:
        for pid in os.listdir("/proc"):
            if pid.isdigit():
                try:
                    cmd = open(f"/proc/{pid}/cmdline").read()
                    if str(prof) + "\0" in cmd:
                        for line in open(f"/proc/{pid}/status"):
                            if line.startswith("VmHWM"):
                                peak = max(peak, int(line.split()[1]))
                except OSError:
                    pass
        time.sleep(0.5)
        if time.time() - t > 900:
            p.kill(); raise TimeoutError(path)
    res = out / Path(path).name
    if p.returncode or not res.exists():
        raise RuntimeError(f"LibreOffice failed on {path}")
    return res, time.time() - t, peak / 1024


class Book:
    """Editable copy of the input cells of an exported workbook."""

    def __init__(self, m, src):
        self.m, self.src = m, src
        self.idx = {k: i + 1 for i, k in enumerate(m.T)}
        self.data = {k: [dict(r) for r in t.rows] for k, t in m.T.items() if t.cls == "DATA"}
        self.touched = set()
        self.raw = []
        self.force = {}

    def rows(self, k):
        self.touched.add(k)
        return self.data[k]

    def get(self, k, i):
        return next(r for r in self.rows(k) if r and r.get("id") == i)

    def set(self, k, i, **kw):
        self.get(k, i).update(kw)

    def add(self, k, at=None, **kw):
        R = self.rows(k)
        kw.setdefault("st", "Active") if "st" in self.m.T[k].col else None
        if at is None:
            R.append(kw)
        else:
            R.extend([{}] * (at + 1 - len(R)))
            R[at] = kw

    def asm(self, k, v):
        self.set("asm", k, v=v)

    def save(self, dst):
        zin = zipfile.ZipFile(self.src)
        patch = {}
        for k in self.touched:
            T = self.m.T[k]
            cells = {}
            for i in range(T.cap):
                r = self.data[k][i] if i < len(self.data[k]) else {}
                for c in T.cols:
                    if T.cells.get((i, c.key), (c.kind,))[0] == "I" or (k in ("asm", "ob") and c.kind == "S"):
                        cells[f"{c.L}{R0+i}"] = r.get(c.key)
            patch[f"xl/worksheets/sheet{self.idx[k]}.xml"] = (cells, "")
        for (k, addr), v in self.force.items():
            patch.setdefault(f"xl/worksheets/sheet{self.idx[k]}.xml", ({}, ""))[0][addr] = v
        extra = {}
        for k, addr, v in self.raw:
            rr = re.sub(r"[A-Z]", "", addr)
            extra.setdefault(k, {}).setdefault(rr, []).append(f'<c r="{addr}" t="inlineStr"><is><t>{v}</t></is></c>')
        for k, rows in extra.items():
            f = f"xl/worksheets/sheet{self.idx[k]}.xml"
            patch[f] = (patch.get(f, ({}, ""))[0], "".join(f'<row r="{rr}">{"".join(cs)}</row>' for rr, cs in sorted(rows.items(), key=lambda x: int(x[0]))))

        def cell(a, s, v):
            if isinstance(v, dt.date):
                v = serial(v)
            if v is None or v == "":
                return f'<c r="{a}"{s}/>'
            if isinstance(v, (int, float)):
                return f'<c r="{a}"{s}><v>{v}</v></c>'
            return f'<c r="{a}"{s} t="inlineStr"><is><t>{escape(v)}</t></is></c>'
        with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED, compresslevel=1) as z:
            for it in zin.infolist():
                b = zin.read(it.filename)
                if it.filename in patch:
                    cells, extra = patch[it.filename]
                    x = b.decode()
                    x = re.sub(r'<c r="([A-Z]+\d+)"( s="\d+")?(?: t="\w+")?(?:/>|>.*?</c>)', lambda g: cell(g[1], g[2] or "", cells[g[1]]) if g[1] in cells else g[0], x)
                    x = x.replace("</sheetData>", extra + "</sheetData>")
                    b = x.encode()
                z.writestr(it.filename, b)
        return dst


# Former V2 key IDs used by the regression cases.
ALIAS = {a: mig(f"Base|2026-{mo:02d}|POOL-{pool}|PRD-{p}").replace("|POOL-", "|SPOOL-") for a, mo, pool, p in (
    ("OK-001", 1, "M1", "STR"), ("OK-002", 1, "M1", "MAT"), ("OK-003", 1, "M1", "TEA"), ("OK-008", 1, "M1", "CUS"), ("OK-009", 1, "M1", "BLK"),
    ("OK-M4-01", 4, "M4", "STR"), ("OK-X2", 2, "X2", "TEA"), ("OK-D2", 1, "D2", "STR"))}


class Res:
    def __init__(self, m, path):
        self.m = m
        self.v, self.err = {}, None
        if isinstance(path, dict):
            self.v, self.err = path["v"], path["err"]
        else:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            for k, T in m.T.items():
                self.v[k] = [list(r[1:]) for r in wb[T.sheet].iter_rows(min_row=R0, max_row=R0 + T.cap - 1, max_col=len(T.cols) + 1, values_only=True)]
        self.ci = {k: {c.key: j for j, c in enumerate(T.cols)} for k, T in m.T.items()}

    def __call__(self, k, c, i=0):
        return self.v[k][i][self.ci[k][c]]

    def col(self, k, c):
        return [r[self.ci[k][c]] for r in self.v[k]]

    def find(self, k, c, val, **more):
        for i, r in enumerate(self.v[k]):
            if r[self.ci[k][c]] == val and all(r[self.ci[k][a]] == b for a, b in more.items()):
                return i
        raise KeyError((k, c, val, more))

    def at(self, k, idv, c, **more):
        idv = ALIAS.get(idv, idv)
        return self(k, c, self.find(k, "id", idv, **more))

    def fs(self, k, line, j=0):
        return self(k, f"p{j}", self.m.T[k].pos[line])

    def ready(self):
        return self("rdy", "v", 0) == "READY"

    def fails(self):
        out = []
        for k, T in self.m.T.items():
            if "bad" in T.col:
                for i, b in enumerate(self.col(k, "bad")):
                    if b not in (0, None, ""):
                        out.append((k, i, self.v[k][i][0], self(k, "val", i) if "val" in T.col else b))
        return out

    def errors(self):
        if self.err is not None:
            return self.err
        out = {}
        for k, rows in self.v.items():
            for i, r in enumerate(rows):
                for j, x in enumerate(r):
                    if isinstance(x, str) and (x.startswith("#") or x.startswith("Err:")):
                        out.setdefault((k, self.m.T[k].cols[j].key), (i, x))
        return out
