"""Table-oriented workbook builder for the Atelier Mochi V3 model."""
import datetime as dt
import re
import xlsxwriter
from xlsxwriter.utility import xl_col_to_name as L

HDR = 8          # header row (1-based)
R0 = 9           # first data row
FMT = {"CAD": '#,##0.00;(#,##0.00);0.00', "rate": '#,##0.0000;(#,##0.0000);0.0000', "qty": '#,##0.##;(#,##0.##);0',
       "pct": '0.0%', "date": 'yyyy-mm-dd', "month": 'mmm yyyy', "int": '0', "x": '0.00'}
TOK = re.compile(r"\{([^{}]+)\}")
NAME = r"\b((?:Ctl|Scn|Rdy|Ob)_[A-Za-z0-9_]+)"
GROUPS = {"Start & Control": "#1F4E3D", "Master Data": "#2F5597", "Operating Plans": "#00A0C6", "Calculation Engine": "#7F7F7F",
          "Output & Analysis": "#C55A11", "Checks": "#C00000"}
TECH = "Technical"


class Col:
    def __init__(self, key, hdr, unit="text", kind="I", f=None, g="", fmt=None, dv=None, w=None, wrap=True, link=False):
        self.key, self.hdr, self.unit, self.kind, self.f, self.g = key, hdr, unit, kind, f, g
        self.fmt, self.dv, self.w, self.wrap, self.link = fmt, dv, w, wrap, link
        self.tech, self.fk = False, None
        if fmt is None:
            u = unit
            self.fmt = ("rate" if u.startswith("CAD/") else "CAD" if u == "CAD" else "pct" if u == "%" else
                        "date" if u == "date" else "month" if u == "month" else "int" if u in ("index", "0/1", "count", "row") else
                        "qty" if kind in "LC" and u not in ("text", "ID", "status", "key", "enum", "unit") else None)


class Table:
    def __init__(self, key, sheet, cls, purpose, gran, pk, cap, cols, gate=None, note="", name=None, src=None):
        assert len(sheet) <= 31, sheet
        self.key, self.sheet, self.cls, self.purpose, self.gran, self.pk = key, sheet, cls, purpose, gran, pk
        self.cap, self.cols, self.gate, self.note, self.src = cap, cols, gate, note, src
        self.name = name or "tbl" + re.sub(r"\W", "", sheet.replace("&", "and"))
        self.rows = []
        self.col = {}
        seen = set()
        for i, c in enumerate(cols):
            assert c.key not in self.col and c.key != "n", (key, c.key)
            assert c.hdr.lower() not in seen, (key, c.hdr)
            assert not re.search(r"[\[\]#'@]", c.hdr), c.hdr
            seen.add(c.hdr.lower())
            c.L = L(i + 1)
            self.col[c.key] = c
        self.deps = set()
        self.cells = {}   # (i, key) -> (kind, fmt) overrides
        self.group, self.sref = None, False


class Model:
    def __init__(self):
        self.T = {}
        self.names = {}      # name -> (table, key, i) or raw
        self.lists = {}      # name -> (table, key)
        self.namedeps = {}
        self.rawnames = {}   # name -> formula template
        self.listf = {}

    def add(self, t):
        assert t.key not in self.T
        self.T[t.key] = t
        return t

    def rng(self, t, k, here=None):
        T = self.T[t]
        if k not in T.col:
            raise KeyError(f"{here}: {t}.{k}")
        c = T.col[k].L
        if T.sref and t != here and not re.search(r"[^A-Za-z0-9 ]", T.col[k].hdr):
            return f"{T.name}[{T.col[k].hdr}]"
        p = "" if t == here else f"'{T.sheet}'!"
        return f"{p}${c}${R0}:${c}${R0 + T.cap - 1}"

    def cell(self, t, k, i, here=None, absolute=False):
        T = self.T[t]
        c = T.col[k].L
        p = "" if t == here else f"'{T.sheet}'!"
        d = "$" if absolute else ""
        return f"{p}{d}{c}{d}{R0 + i}"

    def sub(self, T, tpl, i):
        def rep(m):
            s = m.group(1)
            if s == "n":
                return str(i + 1)
            if "." in s:
                t, rest = s.split(".", 1)
                if t != T.key:
                    T.deps.add(t)
                if "#" in rest:
                    k, j = rest.split("#")
                    return self.cell(t, k, int(j), T.key, True)
                if "@" in rest:
                    k, j = rest.split("@")
                    return self.cell(t, k, i + int(j), T.key)
                if "~" in rest:   # block mirror: ~size
                    k, j = rest.split("~")
                    return self.cell(t, k, i // int(j), T.key)
                if "%" in rest:
                    k, j = rest.split("%")
                    return self.cell(t, k, i % int(j), T.key, True)
                return self.rng(t, rest, T.key)
            if s.endswith("^"):
                c = T.col[s[:-1]].L
                return f"${c}${R0}:{c}{R0 + i}"
            if s.endswith("*"):
                return self.rng(T.key, s[:-1], T.key)
            if "@" in s:
                k, j = s.split("@")
                return self.cell(T.key, k, i + int(j), T.key)
            if "#" in s:
                k, j = s.split("#")
                return self.cell(T.key, k, int(j), T.key, True)
            try:
                return f"{T.col[s].L}{R0 + i}"
            except KeyError:
                raise KeyError(f"{T.key}: unknown token {s} in {tpl}")
        out = TOK.sub(rep, tpl)
        out = re.sub(r":('[^']+'!)", ":", out)
        out = re.sub(r"\b(MINIFS|MAXIFS)\(", r"_xlfn.\1(", out)
        if i == 0:
            for n in re.findall(NAME, out):
                if n not in self.names:
                    raise KeyError(f"{T.key}: unknown name {n}")
                if self.names[n][0] != T.key and self.names[n][0] in self.T:
                    T.deps.add(self.names[n][0])
        return out

    def formula(self, T, c, i):
        f = c.f(i) if callable(c.f) else c.f
        if f is None:
            return None
        if T.gate and c.wrap and c.key != T.gate:
            f = f'IF({{{T.gate}}}="","",{f})'
        return "=" + self.sub(T, f, i)

    # ------------------------------------------------------------------ writer
    def write(self, path, banner):
        wb = xlsxwriter.Workbook(path, {"strings_to_numbers": False, "strings_to_urls": False})
        wb.set_properties({"title": "Atelier Mochi Financial Model V3 v1.1", "created": dt.datetime(2026, 12, 30)})
        wb.set_calc_mode("auto")
        cache = {}

        def F(**k):
            base = {"font_name": "Calibri", "font_size": 11}
            base.update(k)
            key = tuple(sorted(base.items()))
            if key not in cache:
                cache[key] = wb.add_format(base)
            return cache[key]
        color = {"I": "#0000FF", "L": "#008000", "C": "#000000", "S": "#000000"}
        bd = {"border": 1, "border_color": "#CCCCCC"}

        def cf(kind, fmt, wrap=False):
            k = dict(bd, font_color=color[kind])
            if fmt:
                k["num_format"] = FMT[fmt]
            if kind == "I":
                k["bg_color"] = "#FFFDF2"
            if wrap:
                k.update(text_wrap=True, valign="top")
            return F(**k)
        title = F(bold=True, font_size=14, font_color="#1F4E3D")
        note = F(italic=True, font_size=10, font_color="#666666")
        nav = F(italic=True, font_size=10, underline=1, font_color="#1F4E3D")
        grp = F(bold=True, bg_color="#D6E8D6", align="center", valign="vcenter", text_wrap=True, font_color="#000000", **bd)
        hdr = F(bold=True, bg_color="#E8F0E8", align="center", valign="vcenter", text_wrap=True, font_color="#000000", **bd)
        unit = F(italic=True, font_size=9, font_color="#666666", align="center", text_wrap=True, **bd)
        link = F(underline=1, font_color="#1F4E3D", **bd)
        red = wb.add_format({"bg_color": "#FFC7CE"})
        tgrp = F(bold=True, bg_color="#D9D9D9", align="center", valign="vcenter", text_wrap=True, font_color="#000000", **bd)
        thdr = F(bold=True, bg_color="#EDEDED", align="center", valign="vcenter", text_wrap=True, font_color="#000000", **bd)
        nform = 0
        for T in self.T.values():
            ws = wb.add_worksheet(T.sheet)
            ws.hide_gridlines(2)
            ws.set_tab_color(GROUPS[T.group])
            ws.set_column(0, 0, 2)
            ws.write_string(0, 1, T.sheet, title)
            ws.write_string(1, 1, f"{T.cls} - {T.purpose}", note)
            ws.write_string(2, 1, f"{banner} | {T.group} | Blue = input | Green = direct retrieval | Black = calculation" + (f" | {T.note}" if T.note else ""), note)
            back = "Start Here" if T.sheet == "Navigation" else "Navigation"
            ws.write_url(3, 1, f"internal:'{back}'!A1", nav, f"<< Back to {back}")
            i = 0
            while i < len(T.cols):
                j = i
                while j + 1 < len(T.cols) and T.cols[j + 1].g == T.cols[i].g:
                    j += 1
                gf = tgrp if T.cols[i].g.startswith(TECH) else grp
                if j > i:
                    ws.merge_range(HDR - 3, i + 1, HDR - 3, j + 1, T.cols[i].g, gf)
                else:
                    ws.write_string(HDR - 3, i + 1, T.cols[i].g, gf)
                i = j + 1
            for j, c in enumerate(T.cols):
                ws.write_string(HDR - 2, j + 1, c.unit, unit)
                w = c.w or (22 if "Name" in c.hdr or c.hdr == "Notes" else 20 if c.unit in ("status", "key") or c.fk else 18 if c.unit == "ID" and T.cls == "DATA" else 14)
                if T.cls == "DATA" and c.unit == "ID" and w < 18:
                    w = 20
                ws.set_column(j + 1, j + 1, w, None, {"level": 1} if c.tech else {})
            ws.set_row(HDR - 1, 48)
            ws.add_table(HDR - 1, 1, HDR - 1 + T.cap, len(T.cols), {
                "name": T.name, "style": "Table Style Light 1", "banded_rows": False,
                "columns": [{"header": c.hdr, "header_format": thdr if c.tech else hdr} for c in T.cols]})
            guide = T.cls == "GUIDE"
            fm = [cf(c.kind, c.fmt, guide and (c.w or 0) >= 30) for c in T.cols]
            for i in range(T.cap):
                row = T.rows[i] if i < len(T.rows) and T.rows[i] else {}
                r = R0 - 1 + i
                for j, c in enumerate(T.cols):
                    f_ = fm[j]
                    ov = T.cells.get((i, c.key))
                    if ov:
                        f_ = cf(*ov)
                    v = row.get(c.key)
                    if c.f is not None and v is None:
                        v = self.formula(T, c, i)
                    elif isinstance(v, str) and v.startswith("="):
                        v = "=" + self.sub(T, v[1:], i)
                    if v is None or v == "":
                        ws.write_blank(r, j + 1, None, f_)
                    elif isinstance(v, str) and v.startswith("="):
                        ws.write_formula(r, j + 1, v, f_)
                        nform += 1
                    elif isinstance(v, (dt.date, dt.datetime)):
                        ws.write_datetime(r, j + 1, dt.datetime(v.year, v.month, v.day), f_)
                    elif isinstance(v, (int, float)):
                        ws.write_number(r, j + 1, v, f_)
                    elif c.link and v in self.sheets():
                        ws.write_url(r, j + 1, f"internal:'{v}'!A1", link, v)
                    else:
                        ws.write_string(r, j + 1, v, f_)
            last = R0 + T.cap - 1
            for c in T.cols:
                a = f"{c.L}{R0}:{c.L}{last}"
                if c.dv:
                    self._dv(wb, ws, T, c.dv, a)
                if c.unit == "status" and c.kind in "LC":
                    x = f"{c.L}{R0}"
                    ok = ",".join(f'{x}<>"{s}"' for s in ("OK", "PASS", "READY", "N/A", "CURRENT", "HISTORICAL", "CONFIRMED ZERO", "INHERITS BASE", "OWN PLAN", "BASE", "NOT EVALUATED", "INACTIVE", "CONFIRMED ZERO ACTIVITY", "ACTIVITY ENTERED", "NO ACTIVITY PLANNED"))
                    ws.conditional_format(a, {"type": "formula", "criteria": f'=AND({x}<>"",{ok})', "format": red})
            for (addr, dv) in getattr(T, "celldv", []):
                self._dv(wb, ws, T, dv, addr)
            ws.freeze_panes(HDR, getattr(T, "freeze", 2))
        for n, (t, k, i) in self.names.items():
            wb.define_name(n, "=" + self.namef(n))
        for n, (t, k) in self.lists.items():
            wb.define_name(n, "=" + self.listform(n))
        wb.close()
        return nform

    def sref(self, t, k):
        T = self.T[t]
        return f"{T.name}[{T.col[k].hdr}]"

    def namef(self, n):
        """Defined names find their value by the ID stored on the same row."""
        t, k, i = self.names[n]
        T = self.T[t]
        idk = T.cols[0].key
        if T.cols[0].kind != "S":   # monthly sheet: the overall gate is the same on every row
            return f"INDEX({self.sref(t, k)},{i + 1})"
        return f'INDEX({self.sref(t, k)},MATCH("{T.rows[i][idk]}",{self.sref(t, idk)},0))'

    def listform(self, n):
        t, k = self.lists[n]
        if n in self.listf:
            return self.listf[n]
        return self.sref(t, k)

    def sheets(self):
        if not hasattr(self, "_s"):
            self._s = {t.sheet for t in self.T.values()}
        return self._s

    def _dv(self, wb, ws, T, dv, a):
        if isinstance(dv, (list, tuple)):
            d = {"validate": "list", "source": list(dv)}
        elif dv.startswith("Rng_"):
            d = {"validate": "list", "source": "=" + dv}
        elif dv.startswith("IF"):
            d = {"validate": "list", "source": "=" + self.sub(T, dv, 0)}
        elif dv == "date":
            d = {"validate": "date", "criteria": "between", "minimum": dt.date(2000, 1, 1), "maximum": dt.date(2100, 12, 31)}
        elif dv == "pos":
            d = {"validate": "decimal", "criteria": ">=", "value": 0}
        elif dv == "ratio":
            d = {"validate": "decimal", "criteria": "between", "minimum": 0, "maximum": 1}
        elif dv.startswith("int:"):
            _, lo, hi = dv.split(":")
            d = {"validate": "integer", "criteria": "between", "minimum": int(lo), "maximum": int(hi)}
        else:
            raise ValueError(dv)
        d["ignore_blank"] = True
        ws.data_validation(a, d)
