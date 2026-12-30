"""Timing, save-and-reopen and v1.0 comparison, measured in a live LibreOffice session."""
import json, re, subprocess, sys, zipfile, statistics, os
from pathlib import Path
TMP = Path(os.environ.get("V3TMP", "/tmp/v3run"))

HERE = Path(__file__).resolve().parent
OLD = HERE.parent / "v3-migration"


def probe(folder, ver):
    """Runs inside one version's folder so that its own builder describes the layout."""
    sys.path[0] = str(folder)
    from build import model, NAMES
    sys.path.append(str(HERE))
    import importlib.util
    spec = importlib.util.spec_from_file_location("live11", HERE / "live.py"); live = importlib.util.module_from_spec(spec); spec.loader.exec_module(live)
    out = {}
    for mode, fn in NAMES.items():
        m = model(mode)
        path = folder / fn
        addr = lambda k, c, i=0: (m.T[k].sheet, f"{m.T[k].col[c].L}{9 + i}")
        get = lambda L, k, c, i=0: L.cell(*addr(k, c, i))
        pl = lambda L, line, j=0: get(L, "pl", f"p{j}", m.T["pl"].pos[line]).Value
        z = zipfile.ZipFile(path)
        xml = "".join(z.read(n).decode() for n in z.namelist() if n.startswith("xl/worksheets/sheet"))
        F = re.findall(r"<f>(.*?)</f>", xml)
        d = dict(size_mb=round(path.stat().st_size / 1e6, 2), formulas=len(F), sheets=len(m.T),
                 multi_criteria=sum(len(re.findall(r"\b(?:SUMIFS|COUNTIFS|MINIFS|MAXIFS|SUMPRODUCT)\(", f)) for f in F),
                 sumif=sum(len(re.findall(r"\b(?:SUMIF|COUNTIF)\(", f)) for f in F),
                 whole_column_formulas=sum("1048576" in f for f in F))
        del xml, F
        L = live.Live(40, recalc=False)
        try:
            d["open_s"] = round(L.open(path), 2)
            d["full_recalc_s"] = round(statistics.median(L.calc(True) for _ in range(3)), 2)
            if mode == "DEMO":
                before = pl(L, "cogs")
                snap = live.snapshot(L, m)
                (TMP / f"snap_{ver}.json").write_text(json.dumps({k: {"cols": [c.key for c in m.T[k].cols], "rows": v, "pos": getattr(m.T[k], "pos", None)} for k, v in snap["v"].items()}))
                d["errors"] = len(snap["err"])
                import time
                t = time.time(); get(L, "shift", "h").Value = 4; L.calc(); d["input_change_s"] = round(time.time() - t, 2)
                d["input_change_effect"] = [before, pl(L, "cogs")]
                get(L, "shift", "h").Value = 3; L.calc()
                t = time.time(); get(L, "asm", "v", 1).String = "Downside"; L.calc(); d["scenario_change_s"] = round(time.time() - t, 2)
                d["scenario_change_effect"] = pl(L, "ox")
                saved = TMP / f"saved_{ver}.xlsx"
                d["save_s"] = round(L.save(saved), 2)
                L.close()
                d["reopen_s"] = round(L.open(saved), 2)
                L.calc(True)
                s2 = live.snapshot(L, m)
                d["reopen_errors"] = len(s2["err"])
                d["reopen_state"] = [get(L, "rdy", "v").String, get(L, "ssum", "v").String, pl(L, "ox")]
                d["reopen_names"] = len(L.doc.NamedRanges.ElementNames)
                get(L, "asm", "v", 1).String = "Base"; L.calc()
                s3 = live.snapshot(L, m)
                diff = []
                for k, rows in snap["v"].items():
                    for i, (a, b) in enumerate(zip(rows, s3["v"][k])):
                        for j, (x, y) in enumerate(zip(a, b)):
                            if x != y and not (isinstance(x, float) and isinstance(y, float) and abs(x - y) < 1e-6):
                                diff.append((k, i, m.T[k].cols[j].key, x, y))
                d["roundtrip_differences"] = len(diff); d["roundtrip_sample"] = diff[:5]
                saved.unlink()
            L.close()
        finally:
            L.quit()
        out[mode] = d
        print(ver, mode, d, flush=True)
    return out


if __name__ == "__main__":
    TMP.mkdir(exist_ok=True, parents=True)
    if len(sys.argv) > 1:
        ver = sys.argv[1]
        (TMP / f"perf_{ver}.json").write_text(json.dumps(probe(OLD if ver == "v1.0" else HERE, ver)))
    else:
        for ver in ("v1.0", "v1.1"):
            subprocess.run([sys.executable, __file__, ver], check=True, cwd=OLD if ver == "v1.0" else HERE)
        (HERE / "results_performance.json").write_text(json.dumps({v: json.loads((TMP / f"perf_{v}.json").read_text()) for v in ("v1.0", "v1.1")}, indent=1))
