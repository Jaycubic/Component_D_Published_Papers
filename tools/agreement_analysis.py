"""Step 4 / Component D, Task 3: agreement between Group 3 and Group 8 on the ten
calibration papers, before (Week 2 column descriptions) and after (codebook v2).

Usage:  python tools/agreement_analysis.py
Outputs (repo root): agreement_table.csv, agreement_detail.csv

The Week 2 files hold free text, so each value is first normalised (see the functions
below), then compared. Rules:
  counts (sample_size, n_events, n_classifiers): equal integers
  prevalence: within 0.002 (so 0.6154 and 0.615 agree; 28.5% is read as 0.285)
  scores: same metric (AUC vs accuracy) and within 0.005
  NR vs NR counts as agreement; NR vs a number does not
  winner (Week 2): same set of model families; (v2): same first-listed family
  protocol (Week 2): the protocol each coder listed first; (v2): same category
"""
import csv, math, os, re
import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
G3_OLD = os.path.join(ROOT, "data", "group3", "Group3_10Paper_Calibration_Week2.xlsx")
G3_NEW = os.path.join(ROOT, "data", "group3", "Group3_10Paper_Calibration_v2.xlsx")
G8_OLD = os.path.join(ROOT, "Component_D_Week2_10_Paper_Calibration.xlsx")
G8_NEW = os.path.join(ROOT, "Component_D_Week3_10_Paper_Calibration_v2.xlsx")


def load(path, sheet=None):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[sheet] if sheet else wb.worksheets[-1]
    rows = list(ws.iter_rows(values_only=True))
    h = list(rows[0])
    out = {}
    for r in rows[1:]:
        if r[0] is None:
            continue
        out[int(float(r[0]))] = dict(zip(h, r))
    return out


g3o = load(G3_OLD, "Sheet1")
g8o = load(G8_OLD, "10 Paper Coding")
g3n = load(G3_NEW, "PROF 10 - CODEBOOK V2")
g8n = load(G8_NEW, "10 Paper Coding v2")
IDS = range(1, 11)

NUM = re.compile(r"\d[\d,]*\.?\d*")


def is_nr(t):
    t = str(t).strip().lower()
    return t in ("", "none", "nr") or t.startswith(("nr ", "nr—", "nr-", "nr:", "unclear", "not explicit", "not report", "no unique",
                                                    "exact runner-up"))


def to_num(t):
    """First number in a text cell, as a float; '%' divides by 100 when asked by caller."""
    m = NUM.search(str(t))
    return float(m.group(0).replace(",", "")) if m else None


# ----- normalisers for the free-text Week 2 cells ------------------------------------
def n_int(v):
    if isinstance(v, (int, float)):
        return int(v)
    if is_nr(v):
        return "NR"
    x = to_num(v)
    return int(x) if x is not None else "NR"


def n_prev(v):
    if isinstance(v, (int, float)):
        return float(v)
    if is_nr(v):
        return "NR"
    x = to_num(v)
    if x is None:
        return "NR"
    return x / 100 if "%" in str(v) else x


def n_score(v):
    """-> ('NR', None) or (metric, value). Range cells ('0.78-0.80') are not single scores -> NR."""
    if isinstance(v, (int, float)):
        return ("AUC", float(v))
    s = str(v)
    if is_nr(s) or s.lower().startswith("cross-validated roc-auc = 0.8630 for svm? do not"):
        pass
    if is_nr(s):
        return ("NR", None)
    if re.search(r"\d\.\d+\s*[?–-]\s*0?\.\d+", s):
        return ("NR", None)
    metric = "accuracy" if re.search(r"accuracy", s, re.I) and not re.search(r"auc|auroc", s.split("(")[0], re.I) else "AUC"
    m = re.search(r"(\d+\.?\d*)\s*(%?)", s.replace("= ", ""))
    if not m:
        return ("NR", None)
    x = float(m.group(1))
    if m.group(2) == "%" or x > 1.0:
        x /= 100
    return (metric, x)


FAM = [("random forest|\\brf\\b", "RF"), ("xgboost|\\bxg\\b", "XGB"), ("adaboost", "ADA"), ("gradient boost", "GB"),
       ("dnn|deep neural", "DNN"), ("bagged", "BAG"), ("logistic", "LR"), ("support vector|\\bsvm\\b", "SVM"),
       ("naive|naïve", "NB")]


def families(v):
    s = str(v).lower()
    # a cell that says 'XGBoost, AdaBoostM1 and Gradient Boosting' lists three; 'XGBoost' alone lists one
    s = re.sub(r"\([^)]*\)", " ", s)
    found = []
    for pat, name in FAM:
        m = re.search(pat, s)
        if m:
            found.append((m.start(), name))
    return [n for _, n in sorted(found)]


def prot_set(v):
    s = str(v).lower()
    if is_nr(v):
        return frozenset()
    out = set()
    if re.search(r"fold|cross-valid", s):
        out.add("kfold")
    if re.search(r"train|split|hold|validation set|testing", s) and re.search(r"\d+\s*[/:%]|train-test|split|\d+%", s):
        out.add("holdout")
    return frozenset(out)


def prot_first(v):
    """The protocol a coder lists first (Week 2 had no rule for which one counts)."""
    s = str(v).lower()
    if is_nr(v):
        return "NR"
    spots = []
    for kind, pat in (("kfold", r"fold|cross-valid"), ("holdout", r"\d+\s*[/:]\s*\d+|\d+\s*%|train[- ]test|split|hold")):
        m = re.search(pat, s)
        if m:
            spots.append((m.start(), kind))
    return min(spots)[1] if spots else "NR"


def yn(v):
    s = str(v).strip().lower()
    return "Y" if s.startswith("yes") or s == "y" else "N"


# ----- compare ----------------------------------------------------------------------
def kappa(a, b):
    n = len(a)
    cats = sorted(set(a) | set(b))
    po = sum(x == y for x, y in zip(a, b)) / n
    pe = sum((a.count(c) / n) * (b.count(c) / n) for c in cats)
    return float("nan") if pe == 1 else (po - pe) / (1 - pe)


results = []  # (field, before_n, after_n, kappa_before, kappa_after, note)
detail = []


def agree_field(name, oldA, oldB, newA, newB, eq, note=""):
    def run(A, B, stage):
        n = 0
        for i in IDS:
            ok = eq(A[i], B[i]) if A is not None else None
            n += bool(ok)
            detail.append([name, stage, i, A[i] if A else "", B[i] if B else "", "agree" if ok else "differ"])
        return n
    b = run(oldA, oldB, "before") if oldA is not None else None
    a = run(newA, newB, "after") if newA is not None else None
    return b, a


def get(d, key):
    return {i: d[i].get(key) for i in IDS}


def eq_score(x, y):
    (m1, v1), (m2, v2) = x, y
    if m1 == "NR" or m2 == "NR":
        return m1 == m2
    return m1 == m2 and abs(v1 - v2) <= 0.005


def eq_exact(x, y):
    return x == y


def eq_prev(x, y):
    if x == "NR" or y == "NR":
        return x == y
    return abs(x - y) <= 0.002


def num_cell(v):
    return "NR" if (v is None or (isinstance(v, str) and v.strip().upper() == "NR")) else v


tbl = []


def add(field, b, a, kb=None, ka=None, note=""):
    tbl.append([field, "" if b is None else b, "" if a is None else a,
                "" if kb is None else ("n/a" if math.isnan(kb) else round(kb, 2)),
                "" if ka is None else ("n/a" if math.isnan(ka) else round(ka, 2)), note])


for f, oldkey, norm_o, norm_n, eq in [
    ("sample_size", "sample_size", n_int, n_int, eq_exact),
    ("n_events", "n_events", n_int, n_int, eq_exact),
    ("prevalence", "prevalence", n_prev, n_prev, eq_prev),
    ("n_classifiers", "n_classifiers", n_int, n_int, eq_exact),
]:
    b, a = agree_field(f, {i: norm_o(g3o[i][oldkey]) for i in IDS}, {i: norm_o(g8o[i][oldkey]) for i in IDS},
                       {i: norm_n(num_cell(g3n[i][f])) for i in IDS}, {i: norm_n(num_cell(g8n[i][f])) for i in IDS}, eq)
    add(f, b, a)

# winner
b, _ = agree_field("winner", {i: tuple(sorted(families(g3o[i]["winner"]))) for i in IDS},
                   {i: tuple(sorted(families(g8o[i]["winner"]))) for i in IDS}, None, None, eq_exact)
first = lambda v: (families(v) or ["?"])[0]
_, a = agree_field("winner", None, None, {i: first(g3n[i]["winner"]) for i in IDS}, {i: first(g8n[i]["winner"]) for i in IDS}, eq_exact)
add("winner", b, a, note="Week 2: same set of model families; v2: same first-listed model")

# winner_score, runner_up_score
for f, oldkey in (("winner_score", "winner_score"), ("runner_up_score", "runner_up_score")):
    b, a = agree_field(f, {i: n_score(g3o[i][oldkey]) for i in IDS}, {i: n_score(g8o[i][oldkey]) for i in IDS},
                       {i: ("AUC" if num_cell(g3n[i][f]) != "NR" else "NR", None if num_cell(g3n[i][f]) == "NR" else float(g3n[i][f])) for i in IDS},
                       {i: ("AUC" if num_cell(g8n[i][f]) != "NR" else "NR", None if num_cell(g8n[i][f]) == "NR" else float(g8n[i][f])) for i in IDS}, eq_score)
    add(f, b, a, note="within 0.005 and same metric")

# gap_metric (new in v2)
_, a = agree_field("gap_metric", None, None, {i: str(g3n[i]["gap_metric"]).upper().replace("ROC-", "").replace("AUROC", "AUC").replace("AUC-ROC", "AUC") for i in IDS},
                   {i: str(g8n[i]["gap_metric"]).upper().replace("ROC-", "").replace("AUROC", "AUC").replace("AUC-ROC", "AUC") for i in IDS}, eq_exact)
add("gap_metric", None, a, note="new in v2; AUC spellings normalised")

# protocol
b, _ = agree_field("protocol", {i: prot_first(g3o[i]["protocol"]) for i in IDS}, {i: prot_first(g8o[i]["protocol"]) for i in IDS}, None, None, eq_exact)
b_set, _ = agree_field("protocol (set of protocols mentioned)", {i: prot_set(g3o[i]["protocol"]) for i in IDS}, {i: prot_set(g8o[i]["protocol"]) for i in IDS}, None, None, eq_exact)
_, a = agree_field("protocol", None, None, {i: g3n[i]["protocol"] for i in IDS}, {i: g8n[i]["protocol"] for i in IDS}, eq_exact)
add("protocol", b, a, note="Week 2: the protocol listed first (no rule said which counts; if any protocol mentioned counts, %d of 10 agree); v2: same category" % b_set)
_, a = agree_field("protocol_k", None, None, {i: num_cell(g3n[i]["protocol_k"]) for i in IDS}, {i: num_cell(g8n[i]["protocol_k"]) for i in IDS}, eq_exact)
add("protocol_k", None, a, note="new in v2")

# yes/no fields
yo3 = {i: yn(g3o[i]["test_reported"]) for i in IDS}
yo8 = {i: yn(g8o[i]["test_reported"]) for i in IDS}
b, _ = agree_field("test_reported", yo3, yo8, None, None, eq_exact)
kb = kappa([yo3[i] for i in IDS], [yo8[i] for i in IDS])
add("test_reported -> test_comparison", b, None, kb, None, note="Week 2 field (CI or test, undefined)")
c3 = {i: yn(g3o[i]["claim_in_abstract"]) for i in IDS}
c8 = {i: yn(g8o[i]["claim_in_abstract"]) for i in IDS}
b, _ = agree_field("claim_in_abstract", c3, c8, None, None, eq_exact)
add("claim_in_abstract -> claim_strength", b, None, kappa([c3[i] for i in IDS], [c8[i] for i in IDS]), None, note="always Yes: carries no information")

for f in ("winner_tie", "ci_individual", "test_comparison"):
    A = {i: str(g3n[i][f]).strip().upper() for i in IDS}
    B = {i: str(g8n[i][f]).strip().upper() for i in IDS}
    _, a = agree_field(f, None, None, A, B, eq_exact)
    ka = kappa([A[i] for i in IDS], [B[i] for i in IDS])
    add(f, None, a, None, ka, note="new in v2")
A = {i: str(g3n[i]["claim_strength"]).strip().lower() for i in IDS}
B = {i: str(g8n[i]["claim_strength"]).strip().lower() for i in IDS}
_, a = agree_field("claim_strength", None, None, A, B, eq_exact)
add("claim_strength", None, a, None, kappa([A[i] for i in IDS], [B[i] for i in IDS]), note="3 categories; kappa over strong/hedged/negative")

# test_comparison v2 vs the old test_reported on the same papers (as a like-for-like comparison)
A = {i: str(g3n[i]["test_comparison"]).strip().upper() for i in IDS}
B = {i: str(g8n[i]["test_comparison"]).strip().upper() for i in IDS}

with open(os.path.join(ROOT, "agreement_table.csv"), "w", newline="", encoding="utf-8-sig") as fh:
    w = csv.writer(fh)
    w.writerow(["field", "agreed_before_of_10", "agreed_after_of_10", "kappa_before", "kappa_after", "how_compared"])
    w.writerows(tbl)
with open(os.path.join(ROOT, "agreement_detail.csv"), "w", newline="", encoding="utf-8-sig") as fh:
    w = csv.writer(fh)
    w.writerow(["field", "stage", "calibration_paper", "group3_normalised", "group8_normalised", "result"])
    w.writerows(detail)

for r in tbl:
    print(r)
