"""Download Europe PMC open-access full-text XML for a list of PMCIDs.
Run: python tools/fetch_fulltext.py <outdir> PMC1 PMC2 ..."""
import sys, os, time, urllib.request
from concurrent.futures import ThreadPoolExecutor

out = sys.argv[1]
os.makedirs(out, exist_ok=True)

def job(p):
    path = os.path.join(out, p + ".xml")
    if os.path.exists(path):
        return
    for _ in range(3):
        try:
            b = urllib.request.urlopen(f"https://www.ebi.ac.uk/europepmc/webservices/rest/{p}/fullTextXML", timeout=60).read()
            open(path, "wb").write(b)
            break
        except Exception:
            time.sleep(2)
    print(p, os.path.exists(path), flush=True)

with ThreadPoolExecutor(8) as ex:
    list(ex.map(job, sys.argv[2:]))
