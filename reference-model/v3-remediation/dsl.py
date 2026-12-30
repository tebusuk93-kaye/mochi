from core import Col, Table, Model

STATUS = ["Active", "Inactive"]
DSTATUS = ["DEMO", "CONFIRMED", "ESTIMATED", "TBD"]


def idx(d):
    """Month index of a date; 0 while the forecast start is missing."""
    return f"IF(Ctl_HasStart=1,(YEAR({d})-Ctl_Y)*12+MONTH({d})-Ctl_M+1,0)"


def chain(conds, ok='"OK"'):
    s = ok
    for c, msg in reversed(conds):
        s = f'IF({c},"{msg}",{s})'
    return f'IFERROR({s},"ERROR")'


def miss(k):
    return f"NOT(ISNUMBER({{{k}}}))"


def neg(k):
    return f"OR(NOT(ISNUMBER({{{k}}})),{{{k}}}<0)"


def nonpos(k):
    return f"OR(NOT(ISNUMBER({{{k}}})),{{{k}}}<=0)"


def badratio(k):
    return f"OR(NOT(ISNUMBER({{{k}}})),{{{k}}}<0,{{{k}}}>1)"


def badyield(k):
    return f"OR(NOT(ISNUMBER({{{k}}})),{{{k}}}<=0,{{{k}}}>1)"


def notin(k, vals):
    return "AND(" + ",".join(f'{{{k}}}<>"{v}"' for v in vals) + ")"


def find(t, k, x):
    return f"IFERROR(MATCH({x},{{{t}.{k}}},0),0)"


def at(t, k, r, d='""'):
    return f"IF({r}=0,{d},INDEX({{{t}.{k}}},{r}))"


def atn(t, k, r, d='""'):
    """Retrieve preserving blanks."""
    return f'IF({r}=0,{d},IF(INDEX({{{t}.{k}}},{r})="",{d},INDEX({{{t}.{k}}},{r})))'


def sumifs(t, k, *crit):
    if len(crit) == 1:
        return f"SUMIF({{{t}.{crit[0][0]}}},{crit[0][1]},{{{t}.{k}}})"
    return f"SUMIFS({{{t}.{k}}}," + ",".join(f"{{{t}.{a}}},{b}" for a, b in crit) + ")"


def cntifs(t, *crit):
    return "COUNTIFS(" + ",".join(f"{{{t}.{a}}},{b}" for a, b in crit) + ")"


def selcode(t, key, m):
    return sumifs(t, "code", ("key", key), ("f", f'"<="&{m}'), ("to", f'">="&{m}'))


def decode(x):
    return f"IF({x}>=1000,INT({x}/1000),{x})"


class B:
    """Fluent table builder."""

    def __init__(self, model, key, sheet, cls, purpose, gran, pk, cap, src=None, note=""):
        self.m, self.a = model, (key, sheet, cls, purpose, gran, pk, cap)
        self.src, self.note, self.cols, self.g, self.gate = src, note, [], "Identification", None

    def grp(self, g):
        self.g = g
        return self

    def _c(self, *a, **k):
        self.cols.append(Col(*a, g=self.g, **k))
        return self

    def i(self, k, h, u="text", dv=None, **kw):
        if dv is None:
            dv = "date" if u in ("date", "month") else None
        return self._c(k, h, u, "I", dv=dv, **kw)

    def s(self, k, h, u="text", **kw):
        return self._c(k, h, u, "S", **kw)

    def l(self, k, h, f, u="text", **kw):
        return self._c(k, h, u, "L", f, **kw)

    def c(self, k, h, f, u="text", **kw):
        return self._c(k, h, u, "C", f, **kw)

    # retrieval of same-row source cell
    def r(self, k, h=None, u=None, src=None, sk=None, mode="@0", **kw):
        src = src or self.src
        sc = self.m.T[src].col[sk or k]
        ref = f"{{{src}.{sk or k}{mode}}}"
        u = u or sc.unit
        if sc.kind == "I":
            f = f'IF({ref}="","",{ref})'
        else:
            f = ref
        return self.l(k, h or sc.hdr, f, u, **kw)

    def v(self, conds, ok='"OK"', h="Validation"):
        self.grp("Validation")
        self.c("val", h, chain(conds, ok), "status")
        return self.c("bad", "Failure Flag", 'IF({val}="OK",0,1)', "0/1")

    def done(self):
        return self.m.add(Table(*self.a, self.cols, gate=self.gate, note=self.note, src=self.src))
