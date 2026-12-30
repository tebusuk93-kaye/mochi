"""Separate cross-sheet retrieval from local calculation.

Every cross-sheet reference inside a calculation column is moved to its own retrieval column
to the left of its first use. The calculation column then reads only local cells.
"""
import re
from core import Col, L

X = re.compile(r"\{([a-z_0-9]+)\.([^{}]+)\}|\b((?:Ctl|Scn|Rdy)_\w+)")
AGG = ("SUMIFS", "SUMIF", "COUNTIFS", "COUNTIF", "MINIFS", "MAXIFS", "MATCH", "INDEX")
CALL = re.compile(r"(?<![A-Za-z_.{])(SUMIFS|SUMIF|COUNTIFS|COUNTIF|MINIFS|MAXIFS|MATCH|INDEX|SUM|N|IFERROR|IF)\(")


def close(s, i):
    """Index of the parenthesis closing the one at i."""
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


def find_pieces(s, here):
    """Return non-overlapping (start, end) spans of retrieval expressions."""
    def hasx(t):
        return any(g[1] != here for g in X.finditer(t))
    spans, i = [], 0
    while i < len(s):
        if s[i] == '"':
            i = s.index('"', i + 1) + 1
            continue
        g = CALL.match(s, i)
        if g:
            fn, o = g[1], g.end() - 1
            e = close(s, o)
            inner = s[o + 1:e]
            take = False
            if hasx(inner):
                a = args(inner)
                if fn in AGG:
                    take = True
                elif fn in ("SUM", "N"):
                    take = bool(re.fullmatch(r"\{[^{}]+\}(:\{[^{}]+\})?", inner))
                elif fn == "IFERROR":
                    take = len(a) == 2 and a[0].startswith("MATCH(") and close(a[0], 5) == len(a[0]) - 1
                elif fn == "IF" and len(a) == 3:
                    r = re.fullmatch(r"(\{\w+\})=0", a[0])
                    if r and not hasx(a[1]) and (re.fullmatch(r"INDEX\(\{[^{}]+\}," + re.escape(r[1]) + r"\)", a[2]) or a[2].startswith("IF(INDEX(") and a[2].endswith(f',{a[1]},' + a[2].split(",")[0][3:-2] + "))")):
                        take = True
            if take:
                spans.append((i, e + 1)); i = e + 1
                continue
            i = o + 1
            continue
        g = X.match(s, i)
        if g and g[1] != here:
            spans.append((i, g.end())); i = g.end()
            continue
        i += 1
    return spans


def describe(m, p, here=None, use=None):
    g = X.search(p)
    loc = re.match(r"(?:INDEX|SUMIF)\(\{(\w+)\*\}", p)
    if g[3] and loc and here is not None:
        c = here.col[loc[1]]
        return f"{c.hdr} Lookup", c.unit
    if g[3]:
        t, k, i = m.names[g[3]]
        if t == "mr":
            return m.T[t].col[k].hdr, "0/1"
        row = m.T[t].rows[i]
        name = row.get("name") or row.get("fam") or g[3]
        return re.sub(r"\s*\(.*\)", "", name.replace("Derived control: ", "")), "value"
    T = m.T[g[1]]
    c = T.col[re.split(r"[@#~%]", g[2])[0]]
    if p.startswith("IFERROR(MATCH") or p.startswith("MATCH"):
        return f"{T.sheet} Row", "row"
    if p.startswith("COUNTIF"):
        return f"{T.sheet} Count", "count"
    if "#" in g[2] and g[1] in ("obc",):
        return f"Opening {m.T['ob'].rows[int(g[2].split('#')[1])]['name']}" + (" Settlement" if c.key == "lag" else ""), c.unit
    if use and here.key in ("wc", "mox", "tx", "anl") and p.startswith("SUMIFS"):
        return f"{use}: {T.sheet}", c.unit
    return c.hdr, c.unit


def outer_guard(s):
    """Arguments of an IF that wraps the whole formula, so retrievals keep their guard."""
    if s.startswith("IF(") and close(s, 2) == len(s) - 1:
        a = args(s[3:-1])
        if len(a) == 3 and all(g[3] for g in X.finditer(a[0])):
            return a
    return None


def local_refs(p):
    return {re.split(r"[@#*^]", t)[0] for t in re.findall(r"\{([^{}.]+)\}", p)}


def split_table(m, T):
    if T.cls not in ("CALC", "OUTPUT") or T.key in ("ctl", "scn", "cov", "chk", "pl", "cf", "bs", "pla", "cfa", "bsa", "rat", "ratc", "ssum", "rdy", "reg"):
        return []
    pos = {c.key: i for i, c in enumerate(T.cols)}
    sample = sorted({0, 1, T.cap - 1, min(T.cap - 1, 36)})
    have = {c.f: c.key for c in T.cols if c.kind == "L" and isinstance(c.f, str)}
    hdrs = {c.hdr.lower() for c in T.cols}
    out, done = [], []
    n = 0
    for ci, c in enumerate(T.cols):
        if c.kind != "C" or c.f is None or c.key in ("val", "bad"):
            out.append(c); continue
        variants = [c.f(i) for i in sample] if callable(c.f) else [c.f]
        pieces = []
        for v in variants:
            for a, e in find_pieces(v, T.key):
                if v[a:e] not in pieces:
                    pieces.append(v[a:e])
        pieces = [p for p in pieces if any(g[1] != T.key for g in X.finditer(p))]
        if not pieces:
            out.append(c); continue
        rowdep = callable(c.f) and len(set(variants)) > 1
        if len(variants) == 1 and variants[0] in pieces:
            c.kind = "L"; out.append(c); done.append((T.sheet, c.hdr)); continue
        rep = {}
        guard = None if callable(c.f) else outer_guard(c.f)
        for p in pieces:
            if any(pos.get(r, -1) >= ci for r in local_refs(p)):
                continue
            if p in have and pos[have[p]] < ci:
                rep[p] = have[p]; continue
            if rowdep:
                # a row-specific piece: only safe to share when identical on every row that uses it
                f0 = c.f
                if all(p in f0(i) for i in range(T.cap)):
                    f = p
                elif re.fullmatch(r"\{\w+\.\w+#\d+\}|(Ctl|Scn|Rdy)_\w+", p):
                    f = p
                else:
                    f = (lambda i, f0=f0, p=p: p if p in f0(i) else "0")
            elif not callable(c.f) and re.search(r'IF\((AND\(\{\w+\}="\w+",\{\w+\}>0\)),' + re.escape(p) + ',', c.f):
                f = f'IF({re.search(r"IF[(](AND[(][^)]*[)])," + re.escape(p), c.f)[1]},{p},"")'
            elif guard and guard[0] not in p and p in guard[2] and p not in guard[1]:
                f = f'IF({guard[0]},0,{p})'
            elif guard and p in guard[1] and p not in guard[2] and "INDEX(" in p:
                f = f'IF({guard[0]},{p},0)'
            else:
                f = p
                g = re.fullmatch(r"(?:INDEX\()?\{(\w+)\.(\w+)(?:[@~#%]\d+)?\}(?:,\{\w+\}\))?", p)
                if g and m.T[g[1]].col[g[2]].kind == "I":
                    f = f'IF({p}="","",{p})'
            if isinstance(f, str) and f in have and pos[have[f]] < ci:
                rep[p] = have[f]; continue
            n += 1
            k = f"x{n}"
            h, u = describe(m, p, T, c.hdr)
            base = h = f"{h} (retrieved)"
            j = 2
            while h.lower() in hdrs:
                h = f"{base} {j}"; j += 1
            hdrs.add(h.lower())
            col = Col(k, h, u, "L", f, g=c.g, wrap=c.wrap)
            out.append(col)
            if isinstance(f, str):
                have[f] = k; pos[k] = ci - .5
            rep[p] = k

        def rw(v, rep=rep):
            for a, e in reversed(find_pieces(v, T.key)):
                if v[a:e] in rep:
                    v = v[:a] + "{" + rep[v[a:e]] + "}" + v[e:]
            return v
        c.f = (lambda i, f0=c.f, rw=rw: rw(f0(i))) if callable(c.f) else rw(c.f)
        out.append(c)
        done.append((T.sheet, c.hdr))
    T.cols = out
    T.col = {}
    for i, c in enumerate(out):
        c.L = L(i + 1)
        T.col[c.key] = c
    return done


def split_all(m):
    m.split = []
    for T in m.T.values():
        m.split += split_table(m, T)
