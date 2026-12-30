"""Identifier families and the migration of v1.0 identifiers to the v1.1 convention."""
import re

MASTER = "Master"
DATED = "Dated record"
LINE = "Line record"
TXN = "Transaction"
FIXED = "Fixed system ID"

# table: (entity, prefix, class, example)
FAM = {
    "asm": ("Assumption", "ASM-", FIXED, "ASM-FORECAST-START"),
    "terms": ("Payment terms", "PT-", MASTER, "PT-NET30"),
    "tax": ("Tax treatment", "TAX-", MASTER, "TAX-HST"),
    "txc": ("Tax rate change", "TRC-", TXN, "TRC-0001"),
    "sup": ("Supplier", "SUP-", MASTER, "SUP-RICEMILL"),
    "chn": ("Sales channel", "CH-", MASTER, "CH-RETAIL"),
    "cust": ("Customer", "CUST-", MASTER, "CUST-WALKIN"),
    "mat": ("Material", "MAT-", MASTER, "MAT-SHIRATAMAKO"),
    "price": ("Supplier price record", "PRC-", DATED, "PRC-SHIRATAMAKO-1"),
    "rm": ("Recipe", "RCP-", MASTER, "RCP-GYUHI"),
    "rv": ("Recipe version", "RCP-", DATED, "RCP-GYUHI-v1"),
    "rl": ("Recipe line", "RL-", LINE, "RL-0001"),
    "lab": ("Labour role", "LAB-", MASTER, "LAB-BAKER"),
    "wage": ("Wage record", "WAGE-", DATED, "WAGE-BAKER-1"),
    "sa": ("Standard labour activity", "SACT-", MASTER, "SACT-MIXING"),
    "ram": ("Recipe labour map", "RAM-", LINE, "RAM-0001"),
    "cpool": ("Cost pool", "CPOOL-", MASTER, "CPOOL-DAIFUKU"),
    "oc": ("Operating cost", "COST-", MASTER, "COST-KITCHEN-RENT"),
    "prd": ("Physical product", "PRD-", MASTER, "PRD-STRAWBERRY"),
    "sku": ("Selling SKU", "SKU-", MASTER, "SKU-STRAWBERRY-SINGLE"),
    "sc": ("SKU composition line", "SC-", LINE, "SC-0001"),
    "cprice": ("Channel price record", "CP-", DATED, "CP-STRAWBERRY-RETAIL"),
    "pk": ("Packaging line", "PK-", LINE, "PK-0001"),
    "act": ("Activity", "ACT-", MASTER, "ACT-VALENTINE"),
    "pool": ("Supply pool", "SPOOL-", MASTER, "SPOOL-20270115"),
    "ses": ("Production session", "SES-", TXN, "SES-0001"),
    "sales": ("Sales line", "SP-", TXN, "SP-0001"),
    "prod": ("Production line", "PP-", TXN, "PP-0001"),
    "shift": ("Shift", "SH-", TXN, "SH-0001"),
    "purch": ("Purchase", "PU-", TXN, "PU-0001"),
    "disp": ("Material disposal", "DSP-", TXN, "DSP-0001"),
    "oxp": ("OPEX plan line", "OX-", TXN, "OX-0001"),
    "asset": ("Asset", "AST-", TXN, "AST-0001"),
    "loan": ("Loan", "LN-", TXN, "LN-0001"),
    "sched": ("Loan schedule line", "LS-", TXN, "LS-0001"),
    "own": ("Owner transaction", "OF-", TXN, "OF-0001"),
    "tadj": ("Income tax adjustment", "TA-", TXN, "TA-0001"),
    "icf": ("Investment cash flow", "ICF-", TXN, "ICF-0001"),
    "oic_d": ("Opening invoice", "OI-", TXN, "OI-0001"),
    "wo": ("Receivable write-off", "WO-", TXN, "WO-0001"),
    "ob": ("Opening account", "OA-", FIXED, "OA-CASH"),
    "obo": ("Opening balance override", "OBO-", TXN, "OBO-0001"),
}

CONVENTION = {
    MASTER: "{p}NAME: prefix plus a short meaningful word in capitals",
    DATED: "{p}NAME-n: prefix, the item it prices and a sequence or channel tag",
    LINE: "{p}####: prefix plus a four-digit running number",
    TXN: "{p}####: prefix plus a four-digit running number",
    FIXED: "{p}NAME: assigned by the model; users cannot add or rename",
}

MATS = dict(GF="SHIRATAMAKO", ST="STARCH", FILL="FILLING", FRUIT="STRAWBERRY", MATCHA="MATCHA", MFILL="MATCHAFILLING", MSK="MATCHASKIN",
            WRAP="WRAPPER", BOX="BOX4", TEA="TEA", CUP="CUP", CUS="CUSTARD", BLK="BLACKSESAME", CSK="CUSTARDSKIN", BSK="SESAMESKIN")
PRDS = dict(STR="STRAWBERRY", **{"STR-BATCH": "STRAWBERRY-BATCH"}, MAT="MATCHA", TEA="TEA", CUS="CUSTARD", BLK="BLACKSESAME")
SKUS = dict(STR="STRAWBERRY-SINGLE", MAT="MATCHA-SINGLE", BOX="ASSORTED-BOX4", TEA="TEA-SINGLE", SET="STRAWBERRY-TEA-SET")
ACTS = ["JANUARY-MARKET", "FEBRUARY-CLOSURE", "MARCH-CLOSURE", "APRIL-MARKET"]


def _map():
    M = {"ASM-001": "ASM-CURRENCY", "ASM-002": "ASM-SCENARIO", "ASM-003": "ASM-CLASSIFICATION", "ASM-004": "ASM-COSTING",
         "ASM-005": "ASM-BURDEN", "ASM-006": "ASM-YIELD", "ASM-011": "ASM-ASOF",
         "TAX-DEMO-0": "TAX-EXEMPT", "TAX-DEMO-13": "TAX-HST13", "TAX-INACTIVE": "TAX-RETIRED", "SUP-DEMO": "SUP-RICEMILL",
         "CUST-BOX": "CUST-BOXBUYER", "CMP-SKIN": "RCP-GYUHI", "RCP-SKIN-DEMO": "RCP-GYUHI", "RCP-STR-FIN": "RCP-STRAWBERRY",
         "RCP-STR-BATCH": "RCP-STRAWBERRY-BATCH", "RCP-MAT-FIN": "RCP-MATCHA", "RCP-CUS-FIN": "RCP-CUSTARD", "RCP-BLK-FIN": "RCP-BLACKSESAME",
         "LAB-PROD": "LAB-BAKER", "WAGE-PROD-1": "WAGE-BAKER-1", "ACT-SKIN": "SACT-MIXING", "ACT-ASM": "SACT-ASSEMBLY",
         "POOL-DAIFUKU": "CPOOL-DAIFUKU", "POOL-NONE": "CPOOL-NONE", "COST-FOH-KIT": "COST-KITCHEN-RENT", "COST-VOH-VAR": "COST-CONSUMABLES",
         "COST-OPEX": "COST-ADMIN", "PRC-GF-OLD": "PRC-SHIRATAMAKO-0", "AST-001": "AST-0001", "AST-DN1": "AST-0002", "LN-001": "LN-0001", "LN-D01": "LN-0002"}
    for a, b in MATS.items():
        M["MAT-" + a] = "MAT-" + b
        M["PRC-" + a] = f"PRC-{b}-1"
    for a, b in PRDS.items():
        M["PRD-" + a] = "PRD-" + b
    for a, b in SKUS.items():
        M["SKU-" + a] = "SKU-" + b
        ch, ch2 = ("WH", "WHOLESALE") if a == "BOX" else ("RET", "RETAIL")
        for s, s2 in (("", ""), ("-U", "-UPSIDE"), ("-D", "-DOWNSIDE")):
            M[f"CP-{a}-{ch}{s}"] = f"CP-{a if a in ('BOX', 'SET') else b.split('-')[0]}-{ch2}{s2}".replace(f"CP-{a}-", {"BOX": "CP-BOX4-", "SET": "CP-TEASET-"}.get(a, f"CP-{a}-"))
    for i, a in enumerate(ACTS, 1):
        M[f"ACT-M{i}"] = "ACT-" + a
        M[f"POOL-M{i}"] = f"SPOOL-20260{i}01"
    for p, n in (("RL", 16), ("RAM", 5), ("SC", 9), ("PK", 6)):
        for i in range(1, n + 1):
            M[f"{p}-{i:03d}"] = f"{p}-{i:04d}"

    def seq(p, olds):
        for i, o in enumerate(olds, 1):
            M[f"{p}-{o}"] = f"{p}-{i:04d}"
    seq("SP", [f"{i:03d}" for i in range(1, 6)] + [f"{s}{i:02d}" for s in "UD" for i in range(1, 6)] + ["M4-01", "M4-02"])
    pp = [f"{i:03d}" for i in range(1, 6)] + ["M4-01", "M4-02"]
    seq("SES", pp); seq("PP", pp); seq("SH", pp + [f"{s}0{i}" for s in "UD" for i in range(1, 4)])
    seq("PU", [f"{i:03d}" for i in range(1, 16)] + [f"U{i:02d}" for i in range(1, 12)] + [f"M4-{i:02d}" for i in range(1, 9)])
    seq("OX", [f"{i:03d}" for i in range(1, 4)] + [f"{s}{i:02d}" for s in "UD" for i in range(1, 4)])
    return M


MAP = _map()
_RX = re.compile(r"(?<![A-Za-z0-9-])(" + "|".join(sorted(map(re.escape, MAP), key=len, reverse=True)) + r")(?=(-v\d+)?(?![A-Za-z0-9-]))")


def mig(s):
    return _RX.sub(lambda g: MAP[g[1]], s) if isinstance(s, str) else s
