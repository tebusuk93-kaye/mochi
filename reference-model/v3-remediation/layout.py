"""Colour classification, readable headers, technical column groups and sheet groups."""
import re
from core import TECH, L

REF = r"(?:\{\w+\.\w+(?:[@#~%]-?\d+)?\}|(?:Ctl|Scn|Rdy)_\w+)"
RNG = r"\{\w+\.\w+\}"
LIT = r'(?:"[^"]*"|-?\d+(?:\.\d+)?)'
ARG = r"(?:\{(?:\w+\.)?\w+(?:@0)?\}|\d+)"
IDX = rf"INDEX\({RNG},{ARG}\)"
LOOK = rf'INDEX\({RNG},MATCH\((?:\{{\w+\}}|"[^"]*"),{RNG},0\)\)'


def close(s, i):
    d, q = 0, False
    for j in range(i, len(s)):
        ch = s[j]
        if ch == '"':
            q = not q
        elif not q:
            if ch == "(":
                d += 1
            elif ch == ")":
                d -= 1
                if d == 0:
                    return j
    raise ValueError(s)


def args(s):
    out, d, q, a = [], 0, False, 0
    for j, ch in enumerate(s):
        if ch == '"':
            q = not q
        elif not q:
            if ch == "(":
                d += 1
            elif ch == ")":
                d -= 1
            elif ch == "," and d == 0:
                out.append(s[a:j]); a = j + 1
    return out + [s[a:]]


def call(s, fn):
    if s.startswith(fn + "(") and close(s, len(fn)) == len(s) - 1:
        return args(s[len(fn) + 1:-1])


def lit(s):
    return re.fullmatch(LIT, s) is not None


def direct(s):
    """True when s only carries one value from another sheet, optionally guarded for blanks, absence or readiness."""
    s = s[2:] if s.endswith('&""') else s
    if re.fullmatch(rf"{REF}|{IDX}|{LOOK}", s):
        return True
    a = call(s, "IFERROR")
    if a and len(a) == 2:
        return direct(a[0]) and lit(a[1])
    a = call(s, "IF")
    if a and len(a) == 3:
        c, x, y = a
        if re.fullmatch(r"(?:Rdy_\w+|\{mr\.fin(?:@0|#\d+)\})=1", c):
            return y == '"NOT READY"' and direct(x)
        if re.fullmatch(r"\{cal\.on(?:@0|#\d+)\}=0", c) or re.fullmatch(r"\{p\d+#0\}=\"\"", c):
            return y and x in ('""', '"NOT READY"') and direct(y)
        g = re.fullmatch(rf"({ARG})=0", c)
        if g and lit(x) and direct(y) and f",{g[1]})" in y:
            return True
        g = re.fullmatch(r'(.+)=""', c)
        if g and lit(x) and direct(y) and (y.startswith(g[1]) or y.startswith(f"IF({g[1]}")):
            return True
        g = re.fullmatch(r"ISNUMBER\((.+)\)", c)
        if g and x == g[1] and y == '""':
            return direct(x)
    return False


def kind(f):
    return "L" if direct(f) else "C"


TECH_UNITS = ("row", "code", "key", "0/1")
TECH_HDR = re.compile(r"(Index|Key|Grain|Count$|Marker|Order$|Failures|In Force|Is |Has |Applies at|Purchase Lines|Recipe Lines|Packaging Lines|Target Used|Rows$|Missing Normal|Supply Key)")
KEEP = {"Order Count", "Component Count", "Line Count", "Overhead Driver", "Actual Driver", "Normal Driver per Month", "Price Basis", "Channel Price Basis",
        "Cost Driver", "Consumption Driver"}


def technical(T, c):
    if c.kind not in "LC" or c.g in ("Identification", "Gates") or c.key == T.gate:
        return False
    if T.key in ("chk", "cov", "scn", "ctl", "obc", "mr", "cal", "catx", "ddl", "reg"):
        return c.key in ("bad", "row", "ev", "nf")
    if c.g.startswith(TECH):
        return True
    if c.key in ("bad", "oth", "scope", "pscn"):
        return True
    if T.cls == "DATA":
        return False
    if c.hdr in KEEP and not (c.hdr == "Line Count" and T.key == "rdm") and not (c.hdr == "Recipe Lines" and T.key == "rvc"):
        return False
    if c.unit in ("row", "code", "key") or c.hdr in ("Window Start", "Window End"):
        return True
    if c.unit == "0/1":
        return True
    if T.cls == "OUTPUT":
        return c.hdr in ("First Gap Index", "Payback Marker", "Entries")
    if c.unit == "index" and c.key != "i":
        return True
    return c.unit == "count" and bool(TECH_HDR.search(c.hdr))


def classify(m):
    for T in m.T.values():
        if T.cls == "GUIDE":
            continue
        for c in T.cols:
            if c.kind in "LC" and c.f is not None:
                fs = [c.f(i) for i in sorted({0, 1, T.cap - 1})] if callable(c.f) else [c.f]
                fs = [f for f in fs if not lit(f)]
                c.kind = "L" if fs and all(direct(f) for f in fs) else "C"
                if c.key == "id" and T.gate == "id" and T.src and T.cls == "CALC" and T.key not in ("exp", "lsc"):
                    c.kind = "L"   # the record's own ID carried over from its source row
                if c.fk and any(t != T.key for t in c.fk[1]):
                    c.kind = "L"
            c.tech = technical(T, c)
        for i, r in enumerate(T.rows):
            if not r:
                continue
            for k, v in r.items():
                if isinstance(v, str) and v.startswith("=") and k in T.col:
                    c = T.col[k]
                    old, fmt = T.cells.get((i, k), (c.kind, c.fmt))
                    if c.kind in "LC" or (i, k) in T.cells:
                        T.cells[(i, k)] = (kind(v[1:]), fmt)
        cluster(T)


def deps(T, c):
    fs = [c.f(i) for i in sorted({0, 1, T.cap - 1})] if callable(c.f) else [c.f or ""]
    return {re.split(r"[@#*^]", t)[0] for f in fs for t in re.findall(r"\{([^{}.]+)\}", f)} - {c.key}


def cluster(T):
    """Gather technical columns of each group together without moving a column ahead of what it reads."""
    if T.cls not in ("CALC", "DATA") or any(isinstance(v, str) and v.startswith("=") for r in T.rows[:2] if r for v in r.values()):
        for c in T.cols:
            if c.tech and not c.g.startswith(TECH):
                c.g = f"{TECH}: {c.g}"
        return
    out, i = [], 0
    while i < len(T.cols):
        j = i
        while j < len(T.cols) and T.cols[j].g == T.cols[i].g:
            j += 1
        run = T.cols[i:j]
        if run[0].g == "Validation" or T.cls == "DATA":
            # keep Validation first and put helper flags after it
            val = [c for c in run if not c.tech]
            tech = [c for c in run if c.tech]
            if run[0].g == "Validation":
                for c in tech:
                    c.g = TECH
                out += val + tech
                i = j
                continue
        left = list(run)
        at_ = {c.key: n for n, c in enumerate(run)}
        D = {c.key: {d for d in deps(T, c) if d in at_ and at_[d] < at_[c.key]} for c in run}
        placed, mode = set(), True
        while left:
            ready = [c for c in left if D[c.key] <= placed]
            pick = next((c for c in ready if c.tech == mode), None)
            if pick is None:
                mode = not mode
                pick = next(c for c in ready if c.tech == mode)
            if not mode:
                # business columns keep their original relative order
                first = next(c for c in left if not c.tech)
                if first not in ready:
                    if any(c.tech for c in ready):
                        mode = True
                        continue
                    first = pick
                pick = first
            left.remove(pick); placed.add(pick.key); out.append(pick)
            if pick.tech:
                pick.g = f"{TECH}: {pick.g}"
        i = j
    T.cols = out
    T.col = {}
    for n, c in enumerate(out):
        c.L = L(n + 1)
        T.col[c.key] = c


START = ("asm", "ovr", "cat", "unit", "catx", "ddl", "rdy", "ctl", "cal", "scn")
PLANS = ("act", "pool", "ses", "sales", "prod", "shift", "purch", "disp", "oxp", "asset", "loan", "sched", "own", "tadj", "icf", "oic_d", "wo", "oinv", "ob", "obo")
CHECKS = ("chk", "cov", "mr", "reg")


def group(T):
    if T.cls == "GUIDE" or T.key in START:
        return "Start & Control"
    if T.key in CHECKS:
        return "Checks"
    if T.cls == "DATA":
        return "Operating Plans" if T.key in PLANS else "Master Data"
    return "Calculation Engine" if T.cls == "CALC" else "Output & Analysis"
