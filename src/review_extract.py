"""Dump everything the case review needs for one or more cases into data/interim/review/extract/<case>.md.

Usage: python -I src/review_extract.py AT.40545 AT.40636 ...
Read-only on the workbook.
"""
import sys, os, re, glob, warnings
import pandas as pd

warnings.filterwarnings("ignore")
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
WB = os.path.join(ROOT, "data/raw/cartel/manual/cartel_manual_v12.xlsx")
REV = os.path.join(ROOT, "data/interim/review")
OUT = os.path.join(REV, "extract")
os.makedirs(OUT, exist_ok=True)

x = pd.read_excel(WB, sheet_name=None, dtype=str)
SHEETS = ["cases", "decisions", "infringements", "nace", "scope", "undertakings", "entities"]
inf = x["infringements"]
case_of_inf = dict(zip(inf.infringement_id, inf.case_id))
fnd = pd.read_excel(os.path.join(REV, "step2_findings_v12.xlsx"), "findings", dtype=str)
dmap = pd.read_excel(os.path.join(REV, "step2_findings_v12.xlsx"), "decision_pdf_map", dtype=str)
ec = pd.read_excel(os.path.join(ROOT, "data/raw/cartel/export_search-cartel_2026-10-19_15-30.xlsx"), dtype=str)

def clean(v):
    if pd.isna(v): return ""
    v = str(v)
    return v[:-9] if v.endswith(" 00:00:00") else v

def block(df):
    if df.empty: return "(no rows)\n"
    df = df.copy()
    df.insert(0, "xlsx_row", df.index + 2)
    return df.map(clean).to_csv(index=False, sep="\t")

for cid in sys.argv[1:]:
    L = [f"# Extract for {cid} (v12, read-only)\n",
         "Tab-separated. xlsx_row = row number in the v12 sheet (header = row 1). Dates shown without time.\n"]
    for s in SHEETS:
        d = x[s]
        m = d.case_id == cid if "case_id" in d else d.infringement_id.map(case_of_inf) == cid
        L += [f"\n## sheet {s}\n", block(d[m])]
    L += ["\n## step-2 findings for this case\n", block(fnd[fnd.case_id == cid].drop(columns=["case_id"]))]
    ents = x["entities"]
    ids = set(ents.loc[ents.case_id == cid, "entity_id"])
    other = ents[ents.entity_id.isin(ids) & (ents.case_id != cid)][["entity_id", "case_id", "firm", "ctry_iso", "firm_former", "address"]].drop_duplicates()
    L += ["\n## same entity_ids in other cases\n", block(other)]
    sim = fnd[(fnd.check == "similar names, different entity_id") & fnd.key.str.split(" / ").map(lambda k: bool(set(k) & ids))]
    L += ["\n## similar names with other entity_ids (step 2)\n", block(sim[["key", "value", "detail"]])]
    L += ["\n## decision -> PDF text map (heuristic, verify)\n", block(dmap[dmap.case_id == cid])]
    # changes already proposed in earlier batches that touch this case (keys refer to v12 rows/ids)
    prev = []
    for f in sorted(glob.glob(os.path.join(REV, "changes_v12_batch*.xlsx"))):
        b = os.path.basename(f)[:-5]
        ch = pd.read_excel(f, sheet_name=None, dtype=str)
        for sh, d in ch.items():
            if sh == "edits":
                for _, r in d[d.key.str.contains(cid, regex=False, na=False)].iterrows():
                    prev.append(dict(batch=b, kind="edit", sheet=r.sheet, key=r.key, column=r.column, old_value=r.old_value, new_value=r.new_value, reason=r.reason))
            elif sh.startswith("add_") or sh.startswith("delete_"):
                col = "key" if sh.startswith("delete_") else None
                m = d.apply(lambda r: cid in " ".join(map(str, r.values)), axis=1) if len(d) else []
                for _, r in d[m].iterrows() if len(d) else []:
                    prev.append(dict(batch=b, kind=sh.split("_")[0], sheet=sh.split("_", 1)[1], key=r.get("key", r.get("entity_id", "")), column="", old_value="", new_value="", reason=r.get("reason", r.get("_reason", ""))))
            elif sh == "retired_ids":
                for _, r in d[d.retired_id.isin(ids) | d.surviving_id.isin(ids)].iterrows():
                    prev.append(dict(batch=b, kind="retire", sheet="entities", key=r.retired_id, column="entity_id", old_value=r.retired_id, new_value=r.surviving_id, reason=r.reason))
    L += ["\n## changes already proposed in earlier batches (take as given: do not repeat; write a question if you disagree)\n", block(pd.DataFrame(prev))]
    files = sorted(glob.glob(os.path.join(REV, "txt", cid, "*.raw.txt")))
    L += ["\n## extracted texts (raw + .layout.txt alongside)\n"]
    for f in files:
        L.append(f"- {os.path.relpath(f, ROOT)}  ({os.path.getsize(f):,} bytes)\n")
    e = ec[ec["Case number"] == cid]
    L += ["\n## EC case search export (2026-10-19)\n"]
    for c in e.columns:
        if not e.empty: L.append(f"- {c}: {clean(e.iloc[0][c])}\n")
    open(os.path.join(OUT, f"{cid}.md"), "w", encoding="utf-8").write("".join(L))
    print(cid, "->", os.path.relpath(os.path.join(OUT, f"{cid}.md"), ROOT))
