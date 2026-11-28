"""Rebuild the Week 3 codebook-v2 register from the Week 2 workbook plus verified corrections.
Run from repo root:  python tools/build_week3_register.py"""
import re, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

SRC = "Component_D_Week2_40_Paper_Register.xlsx"
OUT = "Component_D_Week3_Paper_Register_v2.xlsx"
NR = "NR"

# id: (n, events, prev, n_cls, n_tot, winner, tie, metric, win_score, runner_up, protocol, k, ci_ind, test_cmp, claim, note)
D = {
1:(354,101,.285,5,5,"Random Forest (clinical + BS radiomics)","N","AUC",.94,.84,"kfold",5,"Y","Y","strong","Runner-up = LR and SVC with clinical+radiomics (both 0.84), cross-validated table. Source table checked."),
2:(768,268,.349,7,7,"XGBoost","N","AUC",1.000,.9731,"kfold",5,"N","N","strong","AUC 1.000 is implausible (likely overfit/leakage) - kept as reported. Paper also uses 70/30 split; k-fold taken as headline."),
3:(4743,3150,.664,4,4,"Random Forest","N","AUC",.9117,.8600,"kfold",5,"N","N","strong","SMOTE applied. Cross-validated ROC-AUC used."),
4:(768,268,.349,9,9,"Random Forest","N","AUC",.83,.80,"holdout",.2,"N","N","strong","Runner-up reported as range 0.78-0.80; upper end used. Several split ratios and k values reported; 80:20 holdout taken as headline. Full text not retrieved - re-verify."),
5:(768,268,.349,3,3,"Soft Voting Ensemble (RF + XGB)","N","AUC",.91,.8086,"holdout",.3,"N","N","strong","DOI found via Crossref (Week 2 had only a journal URL). Upsampling applied. Full text not re-read this pass."),
7:(520,320,.615,4,4,"XGBoost","N","AUC",.993,NR,"holdout",.25,"N","N","strong","Per-classifier AUC not tabulated (accuracy only: RF 99.23% = XGBoost 99.23% on 16 variables - a tie on accuracy). Runner-up AUC genuinely not reported. Week 2 'test reported = Yes' referred to a significance test on predictors, not on models, so test_comparison = N."),
8:(5613,967,.172,3,3,"Deep Neural Network (DNN)","N","AUC",.857,.854,"holdout",.3,"N","N","strong","RENN and cost-sensitive weighting applied. 5-fold CV used for tuning only. Sample size = rows analysed (recruited cohort was 5,670)."),
9:(1313,501,.382,4,4,"Random Forest","N","AUC",.780,.773,"holdout",.2,"N","Y","strong","Test-comparison flag carried from Week 2 coding; not re-verified from the full text this pass."),
10:(1190,NR,NR,15,15,"Bagged Tree","N","AUC",.95,.92,"kfold",10,"N","N","strong","Both 10-fold and 5-fold CV and an 80/20 split reported; 10-fold taken as headline - check. Prevalence not reported."),
12:(5264,141,.027,7,7,"Random Forest","N","AUC",.9989,.9985,"kfold",10,"N","N","strong","SMOTE applied inside training folds. Gap of 0.0004 on AUC near 1.0."),
13:(5371,1024,.191,6,6,"Logistic regression","N","AUC",.62,.63,"kfold",10,"Y","Y","hedged","Declared winner (LR, 'most robust') is NOT the numerically highest model: LASSO has 0.63. Runner-up field holds the higher-scoring LASSO, so the gap is negative. DeLong tests and bootstrap CIs reported."),
14:(922,NR,NR,9,9,"Random Forest","N","accuracy",.7143,.7013,"kfold",5,"N","N","strong","3-class target (not binary): events/prevalence not applicable. 'Unsatisfactory' class = 12.3% of sample."),
15:(2584,1136,.440,6,6,"Random Forest","N","AUC",.956,.952,"kfold",5,"N","N","strong","No test or CI for RF vs runner-up in accessible text."),
16:(4686,874,.187,8,8,"XGBoost","N","AUC",.911,.907,"holdout",.3,"N","N","strong","Main-cohort 7:3 split; 10-fold CV used only for tuning; external validation on eICU (n=3,718) not used for headline. Comparators include SOFA/NEWS/MEWS scores."),
17:(18388,523,.028,5,5,"Random Forest","N","AUC",.916,.737,"kfold",10,"Y","Y","strong","Runner-up = XGBoost 0.737 (original data, stroke outcome). Elastic net 0.684, NN 0.625, SVM 0.545. P-values vs reference shown in table. Major-bleeding outcome ignored (primary = stroke)."),
18:(299,96,.321,10,10,"Random Forest","N","AUC",.792,.778,"holdout",.3,"N","N","strong","Chicco & Jurman: 70/30 split repeated; 10-fold CV also reported. Test-set result taken as headline."),
19:(2458,312,.127,5,5,"XGBoost","N","AUC",.884,.867,"holdout",.2,"N","Y","strong","Full text not retrieved this pass; test-comparison flag carried from Week 2 coding - verify."),
20:(3240,518,.160,6,6,"LightGBM","N","AUC",.892,.885,"holdout",.25,"N","N","strong","Full text not retrieved this pass."),
21:(2346,NR,.149,10,10,"LightGBM","N","AUC",.813,.791,"holdout",.15,"N","N","strong","AKI endpoint. Runner-up = Naive Bayes 0.791 (text). 10 = 8 base algorithms + 2 ensembles. AKD endpoint: LightGBM 0.744, RF 0.694. Event count not stated, prevalence given as 14.90%."),
22:(1897,NR,.400,7,7,"XGBoost","N","AUC",.822,.819,"holdout",NR,"N","N","strong","All-cause early mortality, validation set: XGBoost 0.822, runner-up SVM 0.819 (LightGBM 0.816, LR 0.814). Cancer-specific endpoint has a different winner (SVM). Event count not stated."),
23:(21802,NR,.067,2,2,"Random Forest","N","AUC",.96,.87,"external",NR,"Y","Y","strong","Metric is C-statistic (= AUC). Sample size = development 14,539 + validation 7,263. Runner-up is logistic regression 0.87. DeLong test reported. Two non-ML risk scores also compared."),
24:(673,NR,NR,3,3,"Decision Tree","N","other",.9545,.727,"holdout",.334,"Y","N","strong","Metric = SENSITIVITY (the paper's chosen criterion). On AUC the RF (0.981) beats the declared winner DT (0.973). Test fraction derived: 225/673. 95% CIs on each model, no test of the difference."),
25:(199,NR,NR,9,9,"Gaussian Naive Bayes","N","AUC",.936,.917,"holdout",NR,"N","N","strong","Table gives GNB validation AUC 0.936, but abstract says validation 0.901 / test 0.952 - internal inconsistency in the paper; table value used. Runner-up XGBoost 0.917. External cohort (n=90) separate."),
26:(218,NR,NR,7,7,"RFT (random-forest-based)","N","AUC",.87,.86,"holdout",NR,"N","N","strong","Testing-set AUROC. Table lists 7 models (RFT, RF, LR, DT, SVM, BN, AB). Optimised feature subset reaches 0.89 but with a different feature set."),
27:(3000,1500,.500,5,5,"Gradient Boosting Decision Tree","N","AUC",.8672,.8341,"holdout",.25,"N","N","strong","Runner-up is the logistic regression baseline."),
28:(306939,NR,.081,7,7,"k-Nearest Neighbors","N","AUC",.9894,.9895,"holdout",NR,"N","N","strong","Declared winner kNN (0.9894) is numerically below Gradient Boosting (0.9895); gap is negative. Prevalence 8.09% is before SMOTE-ENN. Accuracy: kNN 0.99 vs GB 0.95."),
29:(1209,NR,NR,7,7,"XGBoost","N","AUC",.947,.937,"holdout",NR,"Y","N","strong","Runner-up = AdaBoost 0.937. Abstract claims significance only vs logistic regression."),
30:(6371,1006,.158,5,5,"Deep Forest","N","AUC",.89,.88,"holdout",NR,"Y","N","strong","Internal validation set; runner-up XGBoost 0.88. External validation: DF 0.87."),
31:(933,NR,.350,5,5,"Random Forest","N","AUC",.791,.755,"holdout",.2,"N","N","strong","ICU-mortality endpoint (hospital mortality has a different winner: LR 0.777). Runner-up = LR 0.755 (GB 0.754). Prevalence given as 35% only."),
32:(4647,NR,NR,4,8,"Random Forest","N","AUC",.850,.849,"holdout",NR,"Y","N","strong","Four ML models in the main table (n_classifiers=4); Week 2 total of 8 retained, unverified. Runner-up CatBoost 0.849. Abstract says 'significantly better' without naming a test."),
33:(570,NR,NR,4,4,"Logistic Regression","N","AUC",.841,.835,"external",NR,"N","N","strong","Runner-up XGBoost 0.835. Validation = eICU external cohort (n=391)."),
34:(12750,NR,NR,6,6,"CatBoost","N","AUC",.813,.803,"holdout",NR,"N","N","strong","Internal validation. Runner-up LightGBM 0.803. External: CatBoost 0.784 vs LightGBM 0.772."),
35:(1179,NR,NR,10,10,"Cascade classifier (GB + RF + LR)","N","accuracy",.79,NR,"other",NR,"N","Y","strong","Winner is a combination model compared with nine classical models. No same-evaluation runner-up (cross-validation table tops out at Bagging 0.72; 100-run table is on a different basis). Friedman test mentioned."),
36:(253362,1275,.005,5,5,"XGBoost","N","AUC",.836,.803,"holdout",NR,"N","N","strong","Test-set AUC. Runner-up RF 0.803."),
37:(22005,866,.039,8,8,"LightGBM","N","AUC",.927,NR,"holdout",NR,"Y","N","strong","Mortality endpoint (final lite model). Per-model table exists only for the AKD endpoint (LGBM 0.781 test vs NB 0.744); mortality runner-up not in accessible text - check figures/supplement."),
38:(8183,NR,NR,5,5,"Logistic Regression","Y","AUC",.89,.89,"holdout",NR,"N","N","strong","TIE on AUC: LR 0.89 = XGBoost 0.89 (RF 0.88). Winner named on accuracy (0.83 vs 0.80)."),
39:(7389,NR,NR,5,5,"Random Forest","N","accuracy",.70,.68,"kfold",NR,"N","N","hedged","Abstract does not name a best model (body: RF 'outperformed' on accuracy; 'strong candidate'). May fail inclusion criterion 4 - review. SVM has highest AUC (0.73). Runner-up accuracy 0.68 (SVM, XGBoost)."),
40:(11046,561,.051,6,6,"XGBoost","N","AUC",.795,.799,"external",NR,"N","Y","strong","Declared winner (XGBoost 0.795, abstract) is below the voting ensemble in Table 3 (0.799); gap negative. DeLong comparisons. Two hospitals."),
41:(173,89,.514,5,5,"LightGBM","N","AUC",.867,.835,"other",NR,"N","N","strong","Table mean AUC (SD): LightGBM 0.867, XGBoost 0.835, LR 0.806. Week 2 had 0.833 from elsewhere - table value used. Validation n=46 separate; 219 screened."),
42:(858,NR,NR,6,6,"XGBoost","N","accuracy",.989,.981,"holdout",.2,"N","N","strong","K-fold score table (80:20): XGBoost 98.9, SVM 98.1. Week 2 coded 91% - could not be reproduced from the retrieved text; re-verify. Naive Bayes only ~25%."),
}
DOI5 = "10.3126/joetp.v6i1.87829"
PREV_WEEK1 = set(range(1, 21))

wb0 = openpyxl.load_workbook(SRC, data_only=True)
rows = {r[0]: r for r in list(wb0['40 Paper Register'].iter_rows(values_only=True))[1:]}
assert set(rows) == set(D), set(rows) ^ set(D)

wb = openpyxl.Workbook()
cov = wb.active
cov.title = "Cover"
for r in [["CSIT332 - Principles of Machine Learning"], ["Component D - Group 8 - Week 3 submission"],
          ["Contributors: Sahil (lead), Jofrey, Aashvi"], [""],
          ["Codebook v2 applied. Numeric columns hold a number or NR only; every explanation is in notes."],
          ["Status: 40 Week 2 papers recoded to v2 and the 21 blank runner-ups resolved. The 15 new 2023-2026 papers are not yet in this file."],
          ["Yellow cells = values the team must supply or confirm from its own records (search query and date)."]]:
    cov.append(r)
cov.column_dimensions['A'].width = 120
cov['A1'].font = Font(bold=True, size=14)

cols = ["paper_id", "citation", "doi", "sample_size", "n_events", "prevalence", "n_classifiers", "n_classifiers_total",
        "winner", "winner_tie", "gap_metric", "winner_score", "runner_up_score", "protocol", "protocol_k",
        "ci_individual", "test_comparison", "claim_strength", "search_db", "search_query", "search_date", "notes"]
ws = wb.create_sheet("Register v2")
ws.append(cols)
Q1 = 'Week 1 PubMed search: machine learning + prediction terms + comparison words ("outperformed", "best performing", "highest AUC")'
YEL = PatternFill("solid", fgColor="FFF2CC")
for pid in sorted(D):
    o = rows[pid]
    n, ev, prev, nc, nt, win, tie, met, wsc, rsc, prot, k, ci, cmp_, cl, note = D[pid]
    m = re.search(r'10\.\d{4,}/\S+', o[2] or '')
    doi = m.group(0).rstrip('.') if m else DOI5
    cit = re.sub(r'\s+', ' ', o[1]).strip()
    old = re.sub(r'\s+', ' ', str(o[13] or '')).strip()
    db = "PubMed" if pid in PREV_WEEK1 else "Europe PMC"
    full = note + (f" [Wk2 note: {old}]" if old else "")
    ws.append([pid, cit, doi, n, ev, prev, nc, nt, win, tie, met, wsc, rsc, prot, k, ci, cmp_, cl, db,
               Q1 if pid in PREV_WEEK1 else NR, NR, full])
    r = ws.max_row
    for c in (20, 21):
        ws.cell(r, c).fill = YEL
    ws.cell(r, 6).number_format = '0.000'
for i, w in enumerate([8, 60, 34, 11, 9, 10, 9, 9, 34, 8, 10, 10, 10, 12, 9, 9, 9, 10, 11, 40, 11, 100], 1):
    ws.column_dimensions[get_column_letter(i)].width = w
for c in ws[1]:
    c.font = Font(bold=True)
    c.fill = PatternFill("solid", fgColor="D9E1F2")
ws.freeze_panes = "C2"
for row in ws.iter_rows(min_row=2):
    for c in row:
        c.alignment = Alignment(wrap_text=(c.column in (2, 9, 22)), vertical="top")

t = wb.create_sheet("Rejection Tally")
for r in wb0['Rejection Tally'].iter_rows(values_only=True):
    t.append(list(r))
t.column_dimensions['A'].width = 48
t.column_dimensions['C'].width = 60
t.column_dimensions['D'].width = 60

cl_ws = wb.create_sheet("Changes vs Week 2")
cl_ws.append(["Item", "Detail"])
for a, b in [
    ("Runner-up scores", "21 blanks resolved from open-access full-text tables (Europe PMC): papers 1, 17, 21, 22, 24, 25, 26, 28, 29, 30, 31, 32, 34, 36, 38, 39, 41, 42. NR kept where no same-metric second score is reported: 7, 35, 37."),
    ("n_classifiers_total", "Now an integer in every row. Previous text moved to notes. Supplement counts are STILL unverified for the whole register (Week 2 flagged 18)."),
    ("Winner/runner-up inversions", "Papers 13, 28 and 40: the declared winner is numerically below another model; the runner-up cell holds the higher score so the gap is negative. Paper 38 is an exact tie (winner_tie = Y)."),
    ("Values changed from Week 2", "P25 winner_score 0.952 -> 0.936 (table vs abstract inconsistency); P26 0.89 -> 0.87; P41 0.833 -> 0.867; P42 accuracy 91% -> 98.9% (needs re-verification); P23 sample_size 14,539 -> 21,802 (dev + validation)."),
    ("Paper 5 DOI", "Week 2 had only a journal URL; DOI 10.3126/joetp.v6i1.87829 found via Crossref."),
    ("Paper 39", "Abstract names no best model; consider dropping under inclusion criterion 4."),
    ("Not verified this pass", "Full text not retrieved for 4, 19, 20 and not re-read for most others. ci_individual / test_comparison outside papers with retrieved tables carry the Week 2 reading. Search query/date for the 22 Europe PMC additions not recorded - fill in."),
]:
    cl_ws.append([a, b])
cl_ws.column_dimensions['A'].width = 30
cl_ws.column_dimensions['B'].width = 140
for r in cl_ws.iter_rows(min_row=2):
    for c in r:
        c.alignment = Alignment(wrap_text=True, vertical="top")
wb.save(OUT)
print("saved", OUT, ws.max_row - 1, "rows")
