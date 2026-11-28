"""Append the 15 new 2023-2026 papers (ids 43-57), the search log, an updated rejection tally and the guessed-rules sheet
to Component_D_Week3_Paper_Register_v2.xlsx, and write the candidate-screening CSV.
Run after build_week3_register.py:
  python tools/add_new_papers.py <cands.json> <shortlist.json> <meta15.json>
(cands.json from search_candidates.py; shortlist.json = DOIs passing the automated screen; meta15.json = citations from full-text XML)"""
import csv, json, sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

REG = "Component_D_Week3_Paper_Register_v2.xlsx"
NR = "NR"
cands = json.load(open(sys.argv[1]))
short = set(json.load(open(sys.argv[2])))
meta = json.load(open(sys.argv[3]))
DATE, QUERIES = cands["date"], cands["queries"]
byp = {v["pmcid"]: v for v in cands["cands"].values() if v.get("pmcid")}

# pmcid: (id, n, events, prev, n_cls, n_tot, winner, tie, metric, ws, ru, protocol, k, ci, cmp, claim, note)
N = {
"PMC12090136": (43, 2155, NR, NR, 9, 9, "Random Forest", "N", "AUC", .737, .727, "holdout", .3, "Y", "N", "strong", "Runner-up AdaBoost 0.727 (LR 0.717). 95% CIs on each AUC, no test of the difference. 70/30 derivation/validation split. Event count not found in the retrieved text."),
"PMC12256537": (44, 9744, 532, .055, 6, 6, "XGBoost", "N", "AUC", .92, .90, "holdout", .15, "N", "N", "strong", "Runner-up RF 0.90 (NN 0.89, SVM 0.85). SMOTE was applied to the whole dataset BEFORE the 70/15/15 split, so the test set contains synthetic cases and the AUCs are probably inflated. Prevalence 5.47% is pre-SMOTE."),
"PMC10944632": (45, 19454, NR, NR, 7, 7, "XGBoost", "N", "AUC", .860, .804, "holdout", .3, "N", "N", "strong", "Validation-set AUC (SD over 10-fold CV). Runner-up AdaBoost 0.804 (GNB 0.793). Oversampling applied before the 7:3 split. Event count for the original data not stated."),
"PMC11938594": (46, 8277, NR, .071, 7, 7, "XGBoost", "N", "AUC", .939, .910, "kfold", 5, "N", "Y", "strong", "Test-set AUC; runner-up RF 0.910 (SVM 0.825). DeLong tests compare the curves. ROSE oversampling; 5-fold split. Prevalence stated as 7.13%; event count not given."),
"PMC11983495": (47, 26798, 8786, .328, 6, 6, "XGBoost", "N", "accuracy", .87, .86, "holdout", .2, "N", "N", "strong", "Weighted DHS sample. Headline is accuracy 87% (XGBoost) vs LightGBM 86%; AUC is tied at 0.94 after SMOTE, and before SMOTE LightGBM has the higher AUC (0.89 vs 0.88)."),
"PMC12456929": (48, 2454, NR, .269, 11, 11, "Random Forest", "Y", "AUC", .964, .964, "holdout", .204, "Y", "N", "hedged", "Internal validation (n=500): RF and Extremely Randomized Trees tie at AUC 0.964. Abstract also praises XGBoost stability and Gradient Boosting on external validation (0.838), so no single winner is stated cleanly. Prevalence 26.9% in training; the 500-patient external cohort is 81%."),
"PMC10588422": (49, 474, NR, NR, 8, 8, "Random Forest", "N", "AUC", .68, .67, "holdout", NR, "Y", "N", "hedged", "Abstract names RF and LightGBM as highest (0.68, 0.67); RF listed. Test-set 95% CIs span roughly 0.43-0.79, so the two cannot be separated. 10-fold stratified CV used for tuning. Most ML models beat LR (0.59). Event count not retrieved."),
"PMC11232034": (50, 332, 172, .518, 6, 6, "Random Forest", "N", "AUC", .778, .749, "holdout", .3, "Y", "N", "strong", "Validation group n=100. Runner-up decision tree 0.749 (LR 0.735); 95% CIs overlap heavily."),
"PMC10308219": (51, 199, NR, NR, 8, 8, "Logistic Regression", "N", "AUC", .8595, .8312, "holdout", .3, "N", "N", "strong", "Runner-up elastic net 0.8312; abstract lists the AUC of all eight models. Event count not retrieved."),
"PMC12620498": (52, 688, NR, .11, 5, 5, "XGBoost", "N", "AUC", .840, .835, "holdout", .3, "Y", "N", "strong", "Validation AUC; runner-up MLP 0.835 (SVM 0.812, LightGBM 0.807, LR 0.788 as baseline). Incidence stated only as approximately 11%. ADASYN applied to the training set. DeLong test named only as future work. Gap 0.005 with overlapping CIs."),
"PMC11347340": (53, 236, NR, NR, 6, 6, "Random Forest", "N", "AUC", .910, .901, "kfold", 10, "Y", "Y", "strong", "Ten-fold CV AUC in the training set (testing-set AUC 0.854). Runner-up XGBoost 0.901 (AdaBoost 0.831). DeLong test used to compare the ROC curves."),
"PMC11143333": (54, 158, 116, .734, 8, 8, "Random Forest", "N", "AUC", .846, .778, "holdout", NR, "N", "N", "strong", "Runner-up is the best non-RF entry in the external-test table (logistic regression 0.778); that table lists only the five best cross-validated configurations, so other algorithms' test AUCs are not shown - treat the runner-up as approximate. 56 feature-screening x algorithm combinations compared."),
"PMC10688055": (55, 342, NR, NR, 11, 11, "AdaBoost", "N", "AUC", .987, .983, "holdout", .301, "N", "N", "strong", "Test set n=103 of 342 (7:3). Runner-up LightGBM 0.983 (RF 0.981): differences of 0.004 on 103 patients. Event count not retrieved."),
"PMC12225150": (56, 1006, NR, .519, 7, 7, "XGBoost", "N", "AUC", .98, .97, "holdout", NR, "Y", "N", "strong", "Testing-set AUC-ROC; runner-up decision tree 0.97, which also has HIGHER accuracy (0.91 vs 0.90). Prevalence is any malnutrition (51.9%; moderate 34.0%, severe 17.9%). Prospective cohort."),
"PMC10394817": (57, 1278, 748, .585, 6, 6, "XGBoost", "N", "accuracy", .746, .736, "kfold", 10, "N", "N", "strong", "Cross-validated accuracy 0.746 +/- 0.041 vs RF 0.736 +/- 0.021: the gap is a fraction of one SD. Table has no AUC. Classes balanced to 700/700 by sampling before the 7:3 split; 748 = DPN patients before sampling."),
}

wb = openpyxl.load_workbook(REG)
ws = wb["Register v2"]
YEL = PatternFill("solid", fgColor="FFF2CC")
hdr = [c.value for c in ws[1]]
for pm, t in sorted(N.items(), key=lambda kv: kv[1][0]):
    pid, n, ev, prev, nc, nt, win, tie, met, wsc, rsc, prot, k, ci, cmp_, cl, note = t
    c = byp[pm]; m = meta[pm]
    q = QUERIES[c["query"]]
    ws.append([pid, m["citation"], m["doi"], n, ev, prev, nc, nt, win, tie, met, wsc, rsc, prot, k, ci, cmp_, cl,
               "Europe PMC", q, DATE, note])
    ws.cell(ws.max_row, 6).number_format = "0.000"
    for col in range(1, 23):
        ws.cell(ws.max_row, col).alignment = Alignment(wrap_text=(col in (2, 9, 20, 22)), vertical="top")
    ws.cell(ws.max_row, 20).alignment = Alignment(wrap_text=False, vertical="top")

# cover
cov = wb["Cover"]
cov["A6"] = ("Status: 55 papers - 40 Week 2 papers recoded to v2 (21 blank runner-ups resolved) + 15 new 2023-2026 papers (ids 43-57). "
             "Group 3 covers 2019-2022.")
cov["A7"] = "Yellow cells = search query/date still to be supplied by the team from its own records (the 22 Week 2 additions and, for papers 1-20, the date)."

# rejection tally
t = wb["Rejection Tally"]
t.append([])
t.append(["WEEK 3 SEARCH (2023-2026, Europe PMC)", "Count", "Detail", "Decision / notes"])
rows = [
 ("Candidates retrieved (new, not already in the register)", len(cands["cands"]), "3 Europe PMC queries, run %s, open-access journal articles 2023-2026; see Search Log sheet" % DATE, "Source: Component_D_Week3_Search_Candidates.csv"),
 ("Failed automated screen", len(cands["cands"]) - len(short), "Abstract names fewer than three classifier families, no open full text, no comparative wording (best/outperformed/highest/superior), or imaging/omics/text/review terms", "Not individually read - a keyword screen, not a human decision."),
 ("Passed automated screen", len(short), "Ordered by number of classifier families named; top 28 taken to full text", "Remainder not examined (enough qualifying papers already found)."),
 ("Full text opened", 28, "28 of the passing candidates", "15 included, 13 not used."),
 ("Included", 15, "Paper ids 43-57", "All six inclusion criteria checked against abstract and tables."),
 ("Not used: no single declared winner", 1, "Hyperglycemic-crisis mortality paper (PMC11948940): RPART, RF and SVM named jointly best (AUC 0.970/0.968/0.968)", "Fails the single-winner rule."),
 ("Not used: abstract and table disagree", 1, "Sepsis-ARDS paper (PMC12013033): abstract XGBoost AUC 0.764, table 0.756", "Ambiguous headline score."),
 ("Not used: surplus", 11, "Opened but not coded because 15 qualifying papers were already secured", "Not rejected on criteria."),
]
for r in rows: t.append(list(r))

# search log
sl = wb.create_sheet("Search Log")
sl.append(["paper_id", "doi", "search_db", "search_query", "search_date", "note"])
for r in ws.iter_rows(min_row=2, values_only=True):
    sl.append([r[0], r[2], r[18], r[19], r[20], "Exact query and date recorded" if r[0] >= 43 else
               ("Query reconstructed from Week 1 method description; date not recorded" if r[0] <= 20 else "Found via Europe PMC full-text links in Week 2; query and date not recorded")])
sl.column_dimensions["A"].width = 9; sl.column_dimensions["B"].width = 34; sl.column_dimensions["C"].width = 12
sl.column_dimensions["D"].width = 90; sl.column_dimensions["E"].width = 12; sl.column_dimensions["F"].width = 70
for c in sl[1]: c.font = Font(bold=True)
sl.freeze_panes = "A2"
sl.append([])
sl.append(["Queries used for ids 43-57 (Europe PMC REST API):"])
for i, q in enumerate(QUERIES): sl.append([f"Q{i}", "", "Europe PMC", q, DATE, ""])

# guessed rules
g = wb.create_sheet("Rules I Guessed At")
g.append(["Codebook v2 rule", "What was unclear and what we did"])
for a, b in [
 ("protocol / protocol_k when a paper reports both cross-validation and a holdout", "Used whichever evaluation produced the winner_score; for train/validation/test splits protocol_k is the test fraction. Several papers use CV only for tuning - the rule does not say that does not count."),
 ("winner when the abstract names several models or a combination", "Listed the first-named / numerically top model and set winner_tie (papers 38, 48). For the cascade model in paper 35 the 'winner' is itself an ensemble of other candidates."),
 ("winner_score / runner_up_score when the declared winner is not the numeric top", "Recorded the declared winner's score and the highest competing score in runner_up_score, giving a negative gap (13, 28, 40). The rule says 'second-highest' which is ambiguous here."),
 ("gap_metric when the abstract headlines accuracy but AUC is also reported", "Used the metric the abstract's claim rests on (paper 47: accuracy, although AUC ties; paper 24: sensitivity)."),
 ("ci_individual vs test_comparison when an abstract says 'significantly better' without naming a test", "Counted as ci_individual only if intervals appear; test_comparison = N unless a named test on the models is described (paper 32)."),
 ("sample_size when oversampling happens before splitting", "Recorded the original n and noted the leakage risk (papers 44, 45, 57). SMOTE/ROSE/ADASYN counts are not in the sample size."),
 ("n_classifiers with ensembles, baselines or non-ML scores", "Counted every ML model in the headline table including ensembles and the LR baseline; excluded clinical scores (16, 17, 23)."),
 ("prevalence when only an approximate or pre-resampling percentage is given", "Used the stated figure as a proportion and noted it (21, 28, 52); NR when absent. Never back-calculated events from a rounded percentage."),
 ("Papers with several endpoints or cohorts", "Coded the first/primary endpoint and the development cohort; noted the rest (21, 22, 31, 37)."),
 ("Papers that report no event count", "Left NR even when a percentage allows an estimate."),
]: g.append([a, b])
g.column_dimensions["A"].width = 70; g.column_dimensions["B"].width = 140
for r in g.iter_rows(min_row=2):
    for c in r: c.alignment = Alignment(wrap_text=True, vertical="top")
for c in g[1]: c.font = Font(bold=True)

# changes
ch = wb["Changes vs Week 2"]
ch.append(["New papers (Week 3)", "15 papers published 2023-2025 added as ids 43-57 from a Europe PMC search run %s; each checked against the full-text tables. Group 3 covers 2019-2022, so there is no year overlap; duplicates against Group 3 must still be removed by DOI." % DATE])
ch.append(["Quality flags on new papers", "Papers 44, 45 and 57 oversample before splitting (inflated test AUCs); 48 and 47 have exact or metric ties; 49 and 53 have CIs that overlap the runner-up; 54's runner-up is approximate."])
wb.save(REG)

# candidate CSV
status = {}
opened = {p for p in ("PMC12090136 PMC12013033 PMC11754242 PMC11938594 PMC12568428 PMC12149780 PMC10944632 PMC12256537 PMC11983495 PMC9893730 PMC10394817 PMC11975565 PMC11948940 PMC12456929 PMC11293940 PMC10588422 PMC11232034 PMC12097389 PMC10308219 PMC12620498 PMC11143333 PMC11347340 PMC12896100 PMC12225150 PMC11840371 PMC12005185 PMC10688055 PMC11320255").split()}
with open("Component_D_Week3_Search_Candidates.csv", "w", newline="", encoding="utf-8") as f:
    w = csv.writer(f)
    w.writerow(["doi", "pmcid", "year", "title", "query", "status"])
    for d, v in cands["cands"].items():
        pm = v.get("pmcid")
        s = ("included" if pm in N else "full text opened, not used" if pm in opened else
             "passed automated screen, not examined" if d in short else "failed automated screen")
        w.writerow([v["doi"], pm or "", v["year"], (v["title"] or "").replace("\n", " "), f"Q{v['query']}", s])
print("papers:", ws.max_row - 1)
