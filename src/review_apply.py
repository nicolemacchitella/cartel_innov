"""Apply changes_v12_batchNN.xlsx files to an in-memory copy of v12 and save it OUTSIDE the manual folder (preview only).

Usage: python -I src/review_apply.py <out.xlsx> <changes1.xlsx> [<changes2.xlsx> ...]
"""
import sys, os, warnings
import pandas as pd
warnings.filterwarnings("ignore")
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
WB = os.path.join(ROOT, "data/raw/cartel/manual/cartel_manual_v12.xlsx")
out = os.path.abspath(sys.argv[1])
assert not os.path.normcase(out).startswith(os.path.normcase(os.path.join(ROOT, "data", "raw"))), "never write into data/raw"
x = pd.read_excel(WB, sheet_name=None, dtype=str)
SHEETS = ["cases", "decisions", "infringements", "nace", "scope", "undertakings", "entities"]
for f in sys.argv[2:]:
    ch = pd.read_excel(f, sheet_name=None, dtype=str)
    drop = {s: [] for s in SHEETS}
    for _, r in ch["edits"].iterrows():
        x[r.sheet].at[int(r.xlsx_row) - 2, r.column] = None if pd.isna(r.new_value) else r.new_value
    for s in SHEETS:
        if f"delete_{s}" in ch: drop[s] += [int(v) - 2 for v in ch[f"delete_{s}"].xlsx_row.dropna()]
    for s in SHEETS:
        x[s] = x[s].drop(index=drop[s])
        if f"add_{s}" in ch:
            a = ch[f"add_{s}"][[c for c in x[s].columns]]
            x[s] = pd.concat([x[s], a.replace("", None)], ignore_index=True)
        x[s] = x[s].reset_index(drop=True)
    rt = ch.get("retired_ids")
    if rt is not None:
        m = dict(zip(rt.retired_id, rt.surviving_id))
        e = x["entities"]
        e["entity_id"] = e.entity_id.replace(m)
        e["liable_via"] = e.liable_via.map(lambda v: v if pd.isna(v) else ";".join(m.get(t.strip(), t.strip()) for t in str(v).split(";")))
with pd.ExcelWriter(out) as w:
    for s, d in x.items(): d.to_excel(w, s, index=False)
print(out)
