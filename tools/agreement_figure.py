"""Figure for the report: agreement on the ten calibration papers, before vs after codebook v2.

Usage:  python tools/agreement_figure.py      (run tools/agreement_analysis.py first)
Output: fig_agreement.png
"""
import csv, os
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
rows = list(csv.DictReader(open(os.path.join(ROOT, "agreement_table.csv"), encoding="utf-8-sig")))
keep = ["sample_size", "n_events", "prevalence", "n_classifiers", "winner", "winner_score", "runner_up_score", "protocol"]
by = {r["field"]: r for r in rows}
before = [int(by[f]["agreed_before_of_10"]) for f in keep]
after = [int(by[f]["agreed_after_of_10"]) for f in keep]
x = np.arange(len(keep))
fig, ax = plt.subplots(figsize=(8.5, 3.4))
ax.bar(x - 0.2, before, 0.4, color="#9AA5B1", label="Week 2 (old column descriptions)")
ax.bar(x + 0.2, after, 0.4, color="#2F5D8A", label="Week 3 (codebook v2)")
for i, (b, a) in enumerate(zip(before, after)):
    ax.text(i - 0.2, b + 0.15, str(b), ha="center", fontsize=8)
    ax.text(i + 0.2, a + 0.15, str(a), ha="center", fontsize=8)
ax.set_xticks(x)
ax.set_xticklabels([f.replace("_", "\n") for f in keep], fontsize=8)
ax.set_ylim(0, 13)
ax.set_ylabel("papers agreed (out of 10)")
ax.legend(frameon=False, fontsize=8, loc="upper center", ncol=2)
ax.spines[["top", "right"]].set_visible(False)
fig.tight_layout()
fig.savefig(os.path.join(ROOT, "fig_agreement.png"), dpi=170)
