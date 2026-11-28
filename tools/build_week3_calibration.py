"""Build the Week 3 codebook-v2 calibration file (10 reference papers).
Nine of the ten are also in the 40-paper register, so their v2 values are read from Component_D_Week3_Paper_Register_v2.xlsx
to keep the two files consistent. Calibration paper 9 (Johannesdottir 2022) is not in the register and is coded here.
Run from repo root after build_week3_register.py."""
import re, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

REG = "Component_D_Week3_Paper_Register_v2.xlsx"
CAL_OLD = "Component_D_Week2_10_Paper_Calibration.xlsx"
OUT = "Component_D_Week3_10_Paper_Calibration_v2.xlsx"
NR = "NR"

# calibration paper_id -> register paper_id (None = coded below)
MAP = {1: 1, 2: 2, 3: 3, 4: 4, 5: 7, 6: 8, 7: 9, 8: 10, 9: None, 10: 12}

wb_reg = openpyxl.load_workbook(REG, data_only=True)
reg_rows = list(wb_reg["Register v2"].iter_rows(values_only=True))
hdr = list(reg_rows[0])
reg = {r[0]: dict(zip(hdr, r)) for r in reg_rows[1:]}
old = list(openpyxl.load_workbook(CAL_OLD, data_only=True)["10 Paper Coding"].iter_rows(values_only=True))[1:]
old_cit = {int(r[0]): re.sub(r"\s+", " ", r[1]).strip() for r in old}
old_doi = {int(r[0]): re.sub(r"^https?://doi.org/", "", r[2]) for r in old}

cols = ["paper_id", "citation", "doi", "sample_size", "n_events", "prevalence", "n_classifiers", "winner",
        "winner_tie", "gap_metric", "winner_score", "runner_up_score", "protocol", "protocol_k",
        "ci_individual", "test_comparison", "claim_strength", "search_db", "search_query", "search_date", "notes"]

rows = []
for cid, rid in MAP.items():
    if rid is not None:
        g = reg[rid]
        rows.append([cid, old_cit[cid], g["doi"], g["sample_size"], g["n_events"], g["prevalence"], g["n_classifiers"],
                     g["winner"], g["winner_tie"], g["gap_metric"], g["winner_score"], g["runner_up_score"],
                     g["protocol"], g["protocol_k"], g["ci_individual"], g["test_comparison"], g["claim_strength"],
                     "LMS (10-paper agreement set)", NR, NR, f"Same paper as register paper_id {rid}. " + g["notes"]])
    else:
        rows.append([cid, old_cit[cid], old_doi[cid], 9512, NR, 0.18, 4, "Random Forest", "Y", "AUC", 0.71, 0.71,
                     "kfold", 10, "Y", "N", "negative", "LMS (10-paper agreement set)", NR, NR,
                     "Abstract names no winner: concludes no ML model outperformed the traditional multiple logistic regression (claim_strength = negative). "
                     "Four models in the table: RF 0.71, SVM 0.71, multinomial NB 0.66 (10-fold CV, 95% CIs) and the earlier multiple logistic regression 0.70 "
                     "(from a separate 10,129-patient cohort, so not like-for-like). winner_tie = Y because RF and SVM tie on AUC; RF listed first. "
                     "sample_size = 9,512 patients used to train the ML models (10,576 eligible). Prevalence stated only as 18% LOS > 2 days; "
                     "Week 2 event count 1,863 could not be confirmed in the text, so n_events = NR."])

wb = openpyxl.Workbook()
cov = wb.active
cov.title = "Cover"
for r in [["CSIT332 - Principles of Machine Learning"], ["Component D - Group 8 - Week 3 - Calibration set under codebook v2"],
          ["Contributors: Sahil (lead), Jofrey, Aashvi"], [""],
          ["Ten reference papers from the LMS agreement check, recoded under codebook v2 as a separate file."],
          ["Yellow cells = search query/date to be supplied by the team."]]:
    cov.append(r)
cov.column_dimensions["A"].width = 110
cov["A1"].font = Font(bold=True, size=14)

ws = wb.create_sheet("10 Paper Coding v2")
ws.append(cols)
YEL = PatternFill("solid", fgColor="FFF2CC")
for r in rows:
    ws.append(r)
    for c in (19, 20):
        ws.cell(ws.max_row, c).fill = YEL
    ws.cell(ws.max_row, 6).number_format = "0.000"
for i, w in enumerate([8, 60, 34, 11, 9, 10, 9, 30, 8, 10, 10, 10, 12, 9, 9, 9, 10, 26, 11, 11, 100], 1):
    ws.column_dimensions[get_column_letter(i)].width = w
for c in ws[1]:
    c.font = Font(bold=True)
    c.fill = PatternFill("solid", fgColor="D9E1F2")
for row in ws.iter_rows(min_row=2):
    for c in row:
        c.alignment = Alignment(wrap_text=(c.column in (2, 8, 21)), vertical="top")
ws.freeze_panes = "C2"
wb.save(OUT)
print("saved", OUT, len(rows), "rows")
