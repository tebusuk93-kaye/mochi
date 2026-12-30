"""Drive a live LibreOffice Calc session over UNO."""
import os, subprocess, time
from pathlib import Path
import uno
from com.sun.star.beans import PropertyValue
from harness import XCU, TMP


def pv(**k):
    out = []
    for a, b in k.items():
        p = PropertyValue(); p.Name = a; p.Value = b; out.append(p)
    return tuple(out)


class Live:
    def __init__(self, slot=20, recalc=True):
        prof = TMP / f"live{slot}"
        (prof / "user").mkdir(parents=True, exist_ok=True)
        (prof / "user" / "registrymodifications.xcu").write_text(XCU if recalc else XCU.replace("<value>0", "<value>1"))
        pipe = f"v3live{slot}_{os.getpid()}"
        self.p = subprocess.Popen(["soffice", f"-env:UserInstallation=file://{prof}", "--headless", "--norestore", f"--accept=pipe,name={pipe};urp;"], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        ctx = uno.getComponentContext()
        res = ctx.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", ctx)
        for _ in range(100):
            try:
                self.ctx = res.resolve(f"uno:pipe,name={pipe};urp;StarOffice.ComponentContext"); break
            except Exception:
                time.sleep(.3)
        self.desk = self.ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", self.ctx)

    def open(self, path):
        t = time.time()
        self.doc = self.desk.loadComponentFromURL(Path(path).resolve().as_uri(), "_blank", 0, pv(Hidden=True))
        return time.time() - t

    def cell(self, sheet, addr):
        return self.doc.Sheets.getByName(sheet).getCellRangeByName(addr)

    def calc(self, hard=False):
        t = time.time()
        self.doc.calculateAll() if hard else self.doc.calculate()
        return time.time() - t

    def save(self, path):
        t = time.time()
        self.doc.storeToURL(Path(path).resolve().as_uri(), pv(FilterName="Calc MS Excel 2007 XML", Overwrite=True))
        return time.time() - t

    def close(self):
        self.doc.close(True)

    def quit(self):
        try:
            self.desk.terminate()
        except Exception:
            pass
        try:
            self.p.wait(20)
        except subprocess.TimeoutExpired:
            self.p.kill()


def snapshot(L, m):
    """Read every table of the open document after a forced full recalculation."""
    from core import R0
    v, err = {}, {}
    sheets = L.doc.Sheets
    for k, T in m.T.items():
        rng = sheets.getByName(T.sheet).getCellRangeByPosition(1, R0 - 1, len(T.cols), R0 - 2 + T.cap)
        rows = [[None if x == "" else x for x in r] for r in rng.getDataArray()]
        v[k] = rows
        if any(x is None for r in rows for x in r) and any(x is None for r in rng.getDataArray() for x in r):
            for a in rng.queryFormulaCells(4).RangeAddresses:
                c = sheets.getByName(T.sheet).getCellByPosition(a.StartColumn, a.StartRow)
                err.setdefault((k, T.cols[a.StartColumn - 1].key), (a.StartRow - R0 + 1, c.String))
    return dict(v=v, err=err)


def listing(L, name):
    """Values a dropdown name currently offers."""
    sh = L.doc.Sheets.getByName(L.doc.Sheets.ElementNames[0])
    c = sh.getCellRangeByName("A2000")
    c.Formula = f"=ROWS({name})"
    n = int(c.Value)
    out = []
    for i in range(1, n + 1):
        c.Formula = f'=INDEX({name};{i})&""'
        out.append(c.String)
    c.Formula = ""
    return out
