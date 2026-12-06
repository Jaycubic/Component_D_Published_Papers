"""Step 4 / Component D, Task 4: descriptive statistics on the merged 107-paper corpus.

Usage:  python tools/descriptive_stats.py
Reads audit_merged.csv; writes descriptive_stats.csv, fig_sample_size_gap.png, fig_design_by_period.png
"""
import csv, os
import numpy as np
from scipy import stats
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
rows = list(csv.DictReader(open(os.path.join(ROOT, "audit_merged.csv"), encoding="utf-8-sig")))
for r in rows:
    r["year"] = int(r["year"])
    for f in ("sample_size", "n_classifiers"):
        r[f] = float(r[f]) if r[f] not in ("NR", "") else None
    r["gap"] = float(r["observed_gap"]) if r["observed_gap"] != "" else None
early = [r for r in rows if r["year"] <= 2022]
late = [r for r in rows if r["year"] >= 2023]
groups = [("all", rows), ("2019-2022", early), ("2023-2026", late)]
out = []


def q(a, p):
    return float(np.percentile(a, p))


def share(grp, pred):
    return sum(pred(r) for r in grp) / len(grp) if grp else float("nan")


def add(stat, vals, test="", p=""):
    out.append([stat] + vals + [test, p])


def fmt(x, d=3):
    return "" if x is None or (isinstance(x, float) and np.isnan(x)) else round(x, d)


add("papers (n)", [len(g) for _, g in groups])

# --- sample size
def ss(g):
    return [r["sample_size"] for r in g if r["sample_size"] is not None]
mw = stats.mannwhitneyu(ss(early), ss(late))
add("sample_size: reported (n)", [len(ss(g)) for _, g in groups])
add("sample_size: median", [fmt(np.median(ss(g)), 0) for _, g in groups], "Mann-Whitney U", fmt(mw.pvalue))
add("sample_size: Q1", [fmt(q(ss(g), 25), 0) for _, g in groups])
add("sample_size: Q3", [fmt(q(ss(g), 75), 0) for _, g in groups])
add("sample_size: share < 500", [fmt(np.mean([x < 500 for x in ss(g)])) for _, g in groups])
add("sample_size: share < 1000", [fmt(np.mean([x < 1000 for x in ss(g)])) for _, g in groups])

# --- classifiers
def nc(g):
    return [r["n_classifiers"] for r in g]
mw = stats.mannwhitneyu(nc(early), nc(late))
add("n_classifiers: median", [fmt(np.median(nc(g)), 1) for _, g in groups], "Mann-Whitney U", fmt(mw.pvalue))
add("n_classifiers: Q1", [fmt(q(nc(g), 25), 1) for _, g in groups])
add("n_classifiers: Q3", [fmt(q(nc(g), 75), 1) for _, g in groups])
add("n_classifiers: min-max", ["%d-%d" % (min(nc(g)), max(nc(g))) for _, g in groups])
for k in sorted({int(x) for x in nc(rows)}):
    add("n_classifiers = %d (share)" % k, [fmt(share(g, lambda r, k=k: r["n_classifiers"] == k)) for _, g in groups])


def fisher(pred):
    a = sum(pred(r) for r in early); b = len(early) - a
    c = sum(pred(r) for r in late); d = len(late) - c
    return fmt(stats.fisher_exact([[a, b], [c, d]])[1])


# --- protocol
for cat in ["holdout", "kfold", "repeated_kfold", "nested_cv", "loocv", "bootstrap", "external", "other"]:
    add("protocol = %s (share)" % cat, [fmt(share(g, lambda r, c=cat: r["protocol"] == c)) for _, g in groups],
        "Fisher exact" if cat in ("holdout", "kfold", "external") else "", fisher(lambda r, c=cat: r["protocol"] == c) if cat in ("holdout", "kfold", "external") else "")

# --- statistical support
tc = lambda r: r["test_comparison"] == "Y"
ci_only = lambda r: r["ci_individual"] == "Y" and r["test_comparison"] != "Y"
add("test/interval on winner-runner-up difference (share)", [fmt(share(g, tc)) for _, g in groups], "Fisher exact", fisher(tc))
add("intervals on individual models only (share)", [fmt(share(g, ci_only)) for _, g in groups], "Fisher exact", fisher(ci_only))
add("any interval or test (share)", [fmt(share(g, lambda r: tc(r) or r["ci_individual"] == "Y")) for _, g in groups], "Fisher exact", fisher(lambda r: tc(r) or r["ci_individual"] == "Y"))
add("neither (share)", [fmt(share(g, lambda r: not tc(r) and r["ci_individual"] != "Y")) for _, g in groups])

# --- claims
for cat in ["strong", "hedged", "negative"]:
    add("claim = %s (share)" % cat, [fmt(share(g, lambda r, c=cat: r["claim_strength"] == c)) for _, g in groups],
        "Fisher exact" if cat != "negative" else "", fisher(lambda r, c=cat: r["claim_strength"] == c) if cat != "negative" else "")

# --- gaps (AUC papers with both scores numeric)
def gaps(g):
    return [r["gap"] for r in g if r["gap_metric"] == "AUC" and r["gap"] is not None]
mw = stats.mannwhitneyu(gaps(early), gaps(late))
add("AUC papers with an observed gap (n)", [len(gaps(g)) for _, g in groups])
add("gap: median", [fmt(np.median(gaps(g)), 4) for _, g in groups], "Mann-Whitney U", fmt(mw.pvalue))
add("gap: Q1", [fmt(q(gaps(g), 25), 4) for _, g in groups])
add("gap: Q3", [fmt(q(gaps(g), 75), 4) for _, g in groups])
add("gap: share < 0.02", [fmt(np.mean([x < 0.02 for x in gaps(g)])) for _, g in groups])
add("gap: share < 0 (declared winner scores lower)", [fmt(np.mean([x < 0 for x in gaps(g)])) for _, g in groups])
add("papers excluded from gap stats: not AUC", [sum(r["gap_metric"] != "AUC" for r in g) for _, g in groups])
add("papers excluded from gap stats: AUC but a score is NR", [sum(r["gap_metric"] == "AUC" and r["gap"] is None for r in g) for _, g in groups])

with open(os.path.join(ROOT, "descriptive_stats.csv"), "w", newline="", encoding="utf-8-sig") as fh:
    w = csv.writer(fh)
    w.writerow(["statistic", "all_107", "papers_2019_2022", "papers_2023_2026", "test_period_difference", "p_unadjusted"])
    w.writerows(out)
for o in out:
    print(o)

# --- figures
C = {"2019-2022": "#4C78A8", "2023-2026": "#E45756"}
fig, ax = plt.subplots(1, 2, figsize=(11, 4))
bins = np.logspace(np.log10(50), np.log10(120000), 16)
ax[0].hist([ss(early), ss(late)], bins=bins, color=[C["2019-2022"], C["2023-2026"]], label=["2019-2022 (n=%d)" % len(early), "2023-2026 (n=%d)" % len(late)])
ax[0].set_xscale("log")
for v, ls in ((500, ":"), (1000, "--")):
    ax[0].axvline(v, color="k", ls=ls, lw=1)
ax[0].text(520, ax[0].get_ylim()[1] * 0.92, "500", fontsize=8)
ax[0].text(1050, ax[0].get_ylim()[1] * 0.82, "1,000", fontsize=8)
ax[0].set_xlabel("sample_size (log scale)")
ax[0].set_ylabel("papers")
ax[0].set_title("Sample size: median %.0f, %.0f%% below 1,000" % (np.median(ss(rows)) + 0.0, 100 * np.mean([x < 1000 for x in ss(rows)])))
ax[0].legend(frameon=False)
g_all = gaps(rows)
ax[1].hist(g_all, bins=np.arange(-0.02, max(g_all) + 0.02, 0.01), color="#72B7B2", edgecolor="white")
ax[1].axvline(0.02, color="k", ls="--", lw=1)
ax[1].set_xlabel("observed gap (winner AUC - runner-up AUC)")
ax[1].set_ylabel("papers")
ax[1].set_title("AUC papers, n=%d: median gap %.3f, %.0f%% below 0.02" % (len(g_all), np.median(g_all), 100 * np.mean([x < 0.02 for x in g_all])))
for a in ax:
    a.spines[["top", "right"]].set_visible(False)
fig.tight_layout()
fig.savefig(os.path.join(ROOT, "fig_sample_size_gap.png"), dpi=150)

fig, ax = plt.subplots(1, 3, figsize=(12, 3.8))
cats = ["holdout", "kfold", "external", "other", "bootstrap", "nested_cv"]
x = np.arange(len(cats))
for j, (lab, g) in enumerate(groups[1:]):
    ax[0].bar(x + (j - 0.5) * 0.38, [100 * share(g, lambda r, c=c: r["protocol"] == c) for c in cats], 0.38, color=C[lab], label=lab)
ax[0].set_xticks(x); ax[0].set_xticklabels(cats, rotation=35, ha="right"); ax[0].set_ylabel("% of papers"); ax[0].set_title("Protocol"); ax[0].legend(frameon=False)
lab3 = ["test on difference", "interval, individual only", "neither"]
for j, (lab, g) in enumerate(groups[1:]):
    vals = [100 * share(g, tc), 100 * share(g, ci_only), 100 * share(g, lambda r: not tc(r) and r["ci_individual"] != "Y")]
    ax[1].bar(np.arange(3) + (j - 0.5) * 0.38, vals, 0.38, color=C[lab])
ax[1].set_xticks(range(3)); ax[1].set_xticklabels(lab3, rotation=20, ha="right"); ax[1].set_title("Statistical support")
for j, (lab, g) in enumerate(groups[1:]):
    ax[2].bar(np.arange(3) + (j - 0.5) * 0.38, [100 * share(g, lambda r, c=c: r["claim_strength"] == c) for c in ("strong", "hedged", "negative")], 0.38, color=C[lab])
ax[2].set_xticks(range(3)); ax[2].set_xticklabels(["strong", "hedged", "negative"]); ax[2].set_title("Claim strength")
for a in ax:
    a.spines[["top", "right"]].set_visible(False)
fig.tight_layout()
fig.savefig(os.path.join(ROOT, "fig_design_by_period.png"), dpi=150)
