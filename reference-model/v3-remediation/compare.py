"""Compare every shared numeric result of the v1.0 and v1.1 DEMO workbooks after full recalculation."""
import json, os
from collections import Counter
from pathlib import Path
from ids import mig
import fixture

TMP = Path(os.environ.get("V3TMP", "/tmp/v3run"))
HERE = Path(__file__).resolve().parent
a, b = (json.loads((TMP / f"snap_{v}.json").read_text()) for v in ("v1.0", "v1.1"))
num = lambda x: isinstance(x, (int, float))
n, diffs = 0, []


def cmp(k, where, x, y):
    global n
    if num(x) or num(y):
        n += 1
        if not (num(x) and num(y) and abs(x - y) <= 1e-6 * max(1, abs(x))):
            diffs.append(dict(sheet=k, cell=where, v10=x, v11=y))


for k in a:
    if k not in b or k in ("wf", "ug", "nav", "idd"):
        continue
    A, B = a[k], b[k]
    ca, cb = A["cols"], B["cols"]
    shared = [c for c in ca if c in cb]
    if A["pos"]:
        for line, i in A["pos"].items():
            for c in shared:
                cmp(k, f"{line}.{c}", A["rows"][i][ca.index(c)], B["rows"][B["pos"][line]][cb.index(c)])
        continue
    key = "dst" if k == "cov" else "id" if "id" in ca and k not in ("exp", "scogs") else ca[0] if k in ("ssum", "rdy", "rat", "ratc", "chk", "scn") else None
    if key:
        def index(T, cols, f):
            seen, out = Counter(), {}
            for r in T["rows"]:
                v = f(r[cols.index(key)])
                if k == "cov":
                    v = f"{r[cols.index('src')]} > {v}"
                if v in (None, ""):
                    continue
                seen[v] += 1
                out[(v, seen[v])] = r
            return out
        ia, ib = index(A, ca, mig), index(B, cb, lambda v: v)
        pairs = [(f"{v[0]}", ia[v], ib[v]) for v in ia if v in ib]
    else:
        pairs = [(str(i + 1), x, y) for i, (x, y) in enumerate(zip(A["rows"], B["rows"]))]
    for where, x, y in pairs:
        for c in shared:
            cmp(k, f"{where}.{c}", x[ca.index(c)], y[cb.index(c)])



def get(S, k, c):
    j = S[k]["cols"].index(c)
    return [r[j] for r in S[k]["rows"]]


F = fixture.demo()
lines = Counter(r["rv"] for r in F["rl"] if r["st"] == "Active")
flows = [r["amt"] for r in F["icf"]]
cum = [sum(flows[:j + 1]) for j in range(36)]
pay = next(j + 1 for j in range(36) if cum[j] >= 0)
irr = (flows[1] / -flows[0]) ** 12 - 1
inv = {"cnt": [len(flows)] * 36, "cf": flows + [0] * 34, "cum": cum, "pb": [0] + [pay] * 35, "init": [-flows[0]], "pay": [pay], "irr": [irr]}


def explain(d):
    k, (w, c), x, y = d["sheet"], d["cell"].rsplit(".", 1), d["v10"], d["v11"]
    if k == "rdm" and c in ("d1", "d2") and x == 0 and y is None:
        return "Zero date shown blank when there is no production"
    if k == "rdm" and c == "nl" and x == 1 and y == lines[w]:
        return "Line count shows the actual number of recipe lines in idle months"
    if k in ("ssku", "cpc") and c in ("ro_", "now") and y - 10000 == x - 1000:
        return "Internal reference-price ordering code rescaled; same record chosen"
    if k == "obc" and c == "base" and x == 0 and y is None:
        return "Derived opening accounts left blank"
    if k == "inv_a" and abs(y - inv[c][int(w) - 1]) < 1e-6:
        return "New illustrative investment case"
    if k == "scn" and w == "Investment Cash Flows" and y == len(flows):
        return "New illustrative investment case"
    if k == "ovr" and y == F["ovr"][0]["v"]:
        return "New illustrative Downside override"
    return "UNEXPLAINED"


by = Counter(explain(d) for d in diffs)
cols = Counter(f"{d['sheet']}.{d['cell'].rsplit('.', 1)[1]}" for d in diffs)
# Values that moved from Model Readiness to Scenario Summary.
old, new = dict(a["rdy"]["rows"]), dict(b["ssum"]["rows"])
moved = {o: [old[o], new[n]] for o, n in (("First Funding Gap Month", "First Funding Gap Month"), ("Lowest Cash", "Lowest Cash (full horizon)"), ("Peak Funding Gap", "Peak Funding Gap (full horizon)"))}
# Independent recomputation of the headline figures from the inputs.
price = {(r["sku"], r["chn"]): r["p"] for r in F["cprice"] if r["scen"] == "Base"}
rev = sum(r["aq"] * price[r["sku"], r["chn"]] for r in F["sales"] if r["scen"] == "Base" and r["st"] == "Active")
wage = {r["lab"]: r["w"] for r in F["wage"]}
payroll = sum(r["e"] * r["h"] * r["rep"] * wage[r["lab"]] for r in F["shift"] if r["scen"] == "Base" and r["st"] == "Active")
mat = {r["mat"]: r["p"] / r["q"] for r in F["price"] if r["st"] == "Active"}
bought = sum(r["q"] * mat[r["mat"]] for r in F["purch"] if r["scen"] == "Base" and r["st"] == "Active")
fixed = sum(r["amt"] for r in F["oc"] if r["cls"] == "FOH")
var = sum(r["amt"] for r in F["oc"] if r["cls"] == "VOH") * sum(r["q"] for r in F["prod"] if r["st"] == "Active" and r["prd"] != "PRD-TEA")
ox = sum(r["amt"] for r in F["oc"] if r["cls"] not in ("FOH", "VOH"))
cogs = payroll + bought + fixed + var
interest = sum(120 * .01 for _ in range(1)) + sum((120 - 10 * j) * .01 for j in range(12))
ni = rev - cogs - 2 * (fixed + ox) - ox - 60 - interest
recon = {"Revenue": [rev, new["Revenue (full horizon)"]], "COGS": [cogs + 2 * fixed, new["COGS (full horizon)"]], "Net income": [ni, new["Net Income (full horizon)"]], "Closing cash": [1000 + ni, new["Closing Cash (full horizon)"]]}
(HERE / "results_comparison.json").write_text(json.dumps(dict(compared=n, differences=len(diffs), reasons=by, by_column=cols, moved=moved, independent=recon,
    sample=[next(d for d in diffs if f"{d['sheet']}.{d['cell'].rsplit('.', 1)[1]}" == c) for c in cols]), indent=1))
print(n, len(diffs), by, cols, moved, recon)
