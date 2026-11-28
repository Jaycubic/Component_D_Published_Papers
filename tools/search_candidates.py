"""Search Europe PMC for Week 3 candidate papers (2023-2026) and save them with abstracts.
Run from repo root: python tools/search_candidates.py <out.json>   (writes candidates + the exact queries/date used)"""
import json, sys, time, datetime, urllib.request, urllib.parse
import openpyxl

QUERIES = [
    '(ABSTRACT:"machine learning") AND (ABSTRACT:"best performing" OR ABSTRACT:"outperformed" OR ABSTRACT:"highest AUC") AND (ABSTRACT:"random forest") AND (ABSTRACT:"prediction") AND (ABSTRACT:"AUC" OR ABSTRACT:"AUROC") AND OPEN_ACCESS:y AND (PUB_YEAR:[2023 TO 2026]) AND SRC:MED AND PUB_TYPE:"Journal Article"',
    '(ABSTRACT:"machine learning") AND (ABSTRACT:"XGBoost") AND (ABSTRACT:"logistic regression") AND (ABSTRACT:"support vector") AND (ABSTRACT:"best" OR ABSTRACT:"superior") AND (ABSTRACT:"AUC") AND OPEN_ACCESS:y AND (PUB_YEAR:[2023 TO 2026]) AND SRC:MED AND PUB_TYPE:"Journal Article"',
    '(ABSTRACT:"classifiers") AND (ABSTRACT:"outperformed") AND (ABSTRACT:"tabular" OR ABSTRACT:"clinical data" OR ABSTRACT:"electronic health records") AND (ABSTRACT:"AUC") AND OPEN_ACCESS:y AND (PUB_YEAR:[2023 TO 2026]) AND SRC:MED',
]
today = datetime.date.today().isoformat()

def get(url):
    for _ in range(3):
        try:
            return urllib.request.urlopen(url, timeout=60).read()
        except Exception as e:
            err = e
            time.sleep(2)
    print("fail", err, file=sys.stderr)

wb = openpyxl.load_workbook("Component_D_Week3_Paper_Register_v2.xlsx", data_only=True)
have = {str(r[2]).lower() for r in wb["Register v2"].iter_rows(min_row=2, values_only=True)}
out = {"date": today, "queries": QUERIES, "cands": {}}
for qi, q in enumerate(QUERIES):
    cursor = "*"
    for page in range(2):
        u = "https://www.ebi.ac.uk/europepmc/webservices/rest/search?" + urllib.parse.urlencode(
            {"query": q, "format": "json", "resultType": "core", "pageSize": 100, "cursorMark": cursor, "sort": "CITED desc"})
        b = get(u)
        if not b:
            break
        j = json.loads(b)
        for r in j["resultList"]["result"]:
            d = (r.get("doi") or "").lower()
            if not d or d in have or d in out["cands"]:
                continue
            out["cands"][d] = {"doi": r["doi"], "pmcid": r.get("pmcid"), "title": r.get("title"), "journal": r.get("journalTitle"),
                               "year": r.get("pubYear"), "authors": r.get("authorString"), "abstract": r.get("abstractText"),
                               "pubdate": r.get("firstPublicationDate"), "query": qi}
        cursor = j.get("nextCursorMark")
        if not cursor:
            break
    print("query", qi, "total cands", len(out["cands"]), flush=True)
json.dump(out, open(sys.argv[1], "w"))
