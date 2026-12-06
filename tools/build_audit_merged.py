"""Step 4 / Component D, Task 1 + 2: merge Group 3's and Group 8's 55-paper tables
into one cleaned 107-paper table (audit_merged.csv/.xlsx), a cleaning log and the
three-paper overlap comparison.

Usage:  python tools/build_audit_merged.py
Inputs: data/group3/Group3_55Papers_codebook_v2.xlsx (Group 3's table) and Component_D_Week3_Paper_Register_v2.xlsx
        (this repo, sheet "Register v2").
Outputs (repo root): audit_merged.csv, audit_merged.xlsx, cleaning_log.csv,
        overlap_comparison.csv
"""
import csv, os, re, sys
import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
G3_PATH = os.path.join(ROOT, "data", "group3", "Group3_55Papers_codebook_v2.xlsx")
G3_SHEET = "GROUP 3 - CODEBOOK V2"
G8_PATH = os.path.join(ROOT, "Component_D_Week3_Paper_Register_v2.xlsx")


def load(path, sheet):
    ws = openpyxl.load_workbook(path, data_only=True)[sheet]
    rows = list(ws.iter_rows(values_only=True))
    h = list(rows[0])
    return [dict(zip(h, r)) for r in rows[1:] if r[0] is not None]


g3 = {r["paper_id"]: r for r in load(G3_PATH, G3_SHEET)}
g8 = {r["paper_id"]: r for r in load(G8_PATH, "Register v2")}


def norm_doi(d):
    d = str(d).strip().lower()
    return re.sub(r"^(https?://(dx\.)?doi\.org/|doi:)", "", d)


by3 = {norm_doi(r["doi"]): i for i, r in g3.items()}
by8 = {norm_doi(r["doi"]): i for i, r in g8.items()}
overlap = {d: (by3[d], by8[d]) for d in by3 if d in by8}
assert len(overlap) == 3, overlap

FIELDS = ["sample_size", "n_events", "prevalence", "n_classifiers", "winner", "winner_tie",
          "gap_metric", "winner_score", "runner_up_score", "protocol", "protocol_k",
          "ci_individual", "test_comparison", "claim_strength"]

# ---- agreed final values for the three papers both groups coded -------------------
# (verified against the full texts: PMC12715227, PMC11357947, PMC11938594)
FINAL = {
    "10.1038/s41598-025-31023-z": dict(
        n_events="NR", prevalence="NR", gap_metric="AUC", winner_score=0.87,
        runner_up_score=0.86, protocol="holdout", protocol_k=0.25, winner="Random Forest",
        why={"n_events": "3-class target, no single positive class (G3 used the 113 'unsatisfactory' students)",
             "prevalence": "same reason; minority class is 12.3% but not an event rate",
             "gap_metric": "text ranks models by (micro-)AUC: RF 0.87, ensemble/kNN/LR 0.86; G8 had used accuracy 0.7143 vs 0.7013",
             "protocol": "75/25 stratified split with 5-fold CV for tuning only = holdout (G8 had kfold 5)",
             "winner_score": "follows the gap_metric change: RF AUC 0.87 (G8 had accuracy 0.7143)",
             "runner_up_score": "follows the gap_metric change: ensemble/kNN/LR AUC 0.86 (G8 had accuracy 0.7013)",
             "protocol_k": "test fraction 0.25 (G8 had k=5)"}),
    "10.3389/fmed.2024.1407354": dict(
        n_events=4434, prevalence=0.201, gap_metric="AUC", winner_score=0.781,
        runner_up_score=0.753, protocol="holdout", protocol_k=0.2, winner="LightGBM",
        ci_individual="Y",
        why={"n_events": "primary outcome is AKD (abstract and Methods), 4,434 of 22,005; G8 had coded mortality (866)",
             "prevalence": "4,434 / 22,005 = 0.201",
             "winner_score": "AKD test-set AUC of LGBM = 0.781", "runner_up_score": "AKD test-set runner-up MLP 0.753; G8 had no same-endpoint runner-up (NR)",
             "protocol": "80/20 split, 10-fold CV only for tuning", "protocol_k": "80/20 split gives test fraction 0.2 (G8 NR)",
             "winner": "same model, naming only (LGBM = LightGBM)", "ci_individual": "per-model table gives 95% CIs"}),
    "10.1186/s12889-025-22419-7": dict(
        n_events=590, prevalence=0.071, gap_metric="AUC", winner_score=0.930,
        runner_up_score=0.907, protocol="kfold", protocol_k=5, winner="XGBoost",
        ci_individual="Y", test_comparison="Y",
        why={"n_events": "590 pre-diabetes cases in the 8,277-person cohort (before ROSE); G8 had NR",
             "winner_score": "use the DeLong table (XGB 0.930, 95% CI 0.915-0.953), which also carries the runner-up, CIs and the test; G8 used fold-mean test AUC 0.939",
             "runner_up_score": "RF 0.907 (0.888-0.929) from the same table; G8 had 0.910",
             "protocol": "5-fold ROSE split with test folds, not 'other' (G3) and not a holdout", "protocol_k": "k = 5 (G3 NR)",
             "ci_individual": "DeLong table gives 95% CIs", "test_comparison": "DeLong test of XGBoost vs each model"}),
}

LOG = []  # (merged_id, field, from, to, why)
OVERLAP_ROWS = []

merged = []  # dicts
YEAR_RE = re.compile(r"\b(20[12]\d)\b")


def year_of(cit):
    """Publication year from the citation: '(2024)' first, then 'Journal. 2024;' / '2024 Mar', else the last year-like token."""
    cit = str(cit)
    for pat in (r"\((20[12]\d)\)", r"(20[12]\d)\s*(?:;|:|(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec))",
                r"\.\s*(20[12]\d)"):
        m = re.search(pat, cit)
        if m:
            return int(m.group(1))
    ys = YEAR_RE.findall(cit)
    return int(ys[-1]) if ys else "NR"


def num_or_nr(v):
    return v if isinstance(v, (int, float)) else "NR"


def add(src, a, b):
    base = a if a is not None else b
    row = {"source_group": src,
           "g3_paper_id": a["paper_id"] if a else "",
           "g8_paper_id": b["paper_id"] if b else "",
           "citation": base["citation"], "doi": norm_doi(base["doi"]),
           "year": year_of(base["citation"])}
    for f in FIELDS:
        row[f] = base.get(f)
    for f in ("search_db", "search_query", "search_date"):
        row[f] = base.get(f)
    row["notes"] = base.get("notes") or ""
    merged.append(row)
    return row


for i in sorted(g3):
    d = norm_doi(g3[i]["doi"])
    if d in overlap:
        a, b = g3[i], g8[overlap[d][1]]
        row = add("both", a, b)
        fin = FINAL[d]
        for f in FIELDS:
            va, vb = a.get(f), b.get(f)
            final = fin.get(f, va if va == vb else va)
            row[f] = final
            if va != vb or final != va or final != vb:
                OVERLAP_ROWS.append([d, a["paper_id"], b["paper_id"], f, va, vb, final,
                                     fin["why"].get(f, "groups agreed" if va == vb else "kept Group 3's value after checking the source")])
        row["notes"] = ("Coded by both groups (G3 #%d, G8 #%d); final values agreed after re-reading the full text. "
                        "G3 notes: %s | G8 notes: %s") % (a["paper_id"], b["paper_id"], a["notes"], b["notes"])
        row["search_db"] = a["search_db"]
        row["search_query"] = a["search_query"]
        row["search_date"] = a["search_date"]
    else:
        add("G3", g3[i], None)
for i in sorted(g8):
    if norm_doi(g8[i]["doi"]) not in overlap:
        add("G8", None, g8[i])

for n, r in enumerate(merged, 1):
    r["paper_id"] = n

# ---- cleaning ---------------------------------------------------------------------
AUC_NAMES = {"auc", "auroc", "roc-auc", "roc auc", "c-statistic", "c statistic", "c-index", "auc-roc"}


def log(r, field, old, new, why):
    if old != new:
        LOG.append([r["paper_id"], r["source_group"], r["g3_paper_id"], r["g8_paper_id"], field, old, new, why])


for r in merged:
    gm = str(r["gap_metric"]).strip()
    old = r["gap_metric"]
    if "train" in gm.lower():
        r["gap_metric"] = "other"
        r["notes"] = ("TRAINING-SET SCORE: winner/runner-up scores come from the training set and must not be used; "
                      "gap_metric set to other. ") + r["notes"]
        log(r, "gap_metric", old, "other", "scores reported on the training set (resubstitution) - not usable")
    elif gm.lower() in AUC_NAMES:
        r["gap_metric"] = "AUC"
        log(r, "gap_metric", old, "AUC", "normalised to AUC")
    elif gm.lower() == "accuracy":
        r["gap_metric"] = "accuracy"
        log(r, "gap_metric", old, "accuracy", "case normalised")
    elif gm in ("AUC", "other"):
        pass
    else:
        raise SystemExit("unhandled gap_metric %r in paper %s" % (gm, r["paper_id"]))
    for f in ("sample_size", "n_events", "prevalence", "winner_score", "runner_up_score", "protocol_k", "n_classifiers"):
        v = r[f]
        if isinstance(v, str) and v.strip().upper() != "NR":
            try:
                nv = float(v.replace(",", ""))
                nv = int(nv) if nv.is_integer() and f in ("sample_size", "n_events", "n_classifiers") else nv
                log(r, f, v, nv, "text converted to number")
                r[f] = nv
                continue
            except ValueError:
                log(r, f, v, "NR", "non-numeric text replaced by NR")
                r[f] = "NR"
                continue
        if v is None or (isinstance(v, str) and v.strip().upper() == "NR"):
            r[f] = "NR"
    allowed = {"holdout", "kfold", "repeated_kfold", "nested_cv", "loocv", "bootstrap", "external", "other"}
    if r["protocol"] not in allowed:
        raise SystemExit("bad protocol %r in paper %s" % (r["protocol"], r["paper_id"]))
    ws, ru = r["winner_score"], r["runner_up_score"]
    r["observed_gap"] = round(ws - ru, 4) if isinstance(ws, (int, float)) and isinstance(ru, (int, float)) else ""
    if r["year"] == "NR":
        raise SystemExit("no year in citation of paper %s" % r["paper_id"])

COLS = ["paper_id", "source_group", "g3_paper_id", "g8_paper_id", "citation", "doi", "year",
        "sample_size", "n_events", "prevalence", "n_classifiers", "winner", "winner_tie",
        "gap_metric", "winner_score", "runner_up_score", "observed_gap", "protocol", "protocol_k",
        "ci_individual", "test_comparison", "claim_strength", "search_db", "search_query",
        "search_date", "notes"]

with open(os.path.join(ROOT, "audit_merged.csv"), "w", newline="", encoding="utf-8-sig") as fh:
    w = csv.DictWriter(fh, COLS, extrasaction="ignore")
    w.writeheader()
    w.writerows(merged)

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "audit_merged"
ws.append(COLS)
for r in merged:
    ws.append([r[c] for c in COLS])
ws.freeze_panes = "B2"
for c, wd in zip("ABCDEFGHIJKLMNOPQRSTUVWXYZ", [9, 9, 9, 9, 60, 28, 7]):
    ws.column_dimensions[c].width = wd
wb.save(os.path.join(ROOT, "audit_merged.xlsx"))

with open(os.path.join(ROOT, "cleaning_log.csv"), "w", newline="", encoding="utf-8-sig") as fh:
    w = csv.writer(fh)
    w.writerow(["merged_paper_id", "source_group", "g3_paper_id", "g8_paper_id", "field", "from", "to", "why"])
    w.writerows(LOG)
with open(os.path.join(ROOT, "overlap_comparison.csv"), "w", newline="", encoding="utf-8-sig") as fh:
    w = csv.writer(fh)
    w.writerow(["doi", "g3_paper_id", "g8_paper_id", "field", "g3_value", "g8_value", "final_value", "reason"])
    w.writerows(OVERLAP_ROWS)

print(len(merged), "papers;", len(LOG), "cleaning-log rows;", len(OVERLAP_ROWS), "overlap field rows")
