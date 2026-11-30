"""Merge per-case *_changes.csv into one changes workbook per batch and validate against v12.

Usage: python -I src/review_merge.py <batch_no> <case_id> [<case_id> ...]
Writes data/interim/review/changes_v12_batchNN.xlsx and prints validation problems.
Never writes the v12 workbook.
"""
import sys, os, json, re, warnings
import pandas as pd

warnings.filterwarnings("ignore")
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
WB = os.path.join(ROOT, "data/raw/cartel/manual/cartel_manual_v12.xlsx")
REV = os.path.join(ROOT, "data/interim/review")
NOTES = os.path.join(REV, "notes")
batch, cases = int(sys.argv[1]), sys.argv[2:]

x = pd.read_excel(WB, sheet_name=None, dtype=str)
SHEETS = ["cases", "decisions", "infringements", "nace", "scope", "undertakings", "entities"]
KEYS = {"cases": ["case_id"], "decisions": ["decision_id"], "infringements": ["infringement_id"],
        "nace": ["infringement_id", "nace_code"], "scope": ["infringement_id", "ctry_iso", "scope_start"],
        "undertakings": ["group_id"], "entities": ["entity_id", "infringement_id", "group_id", "start_date"]}

def cl(v):
    if v is None or (isinstance(v, float) and pd.isna(v)): return ""
    v = str(v).strip()
    return v[:-9] if v.endswith(" 00:00:00") else v

def find(sheet, key):
    d = x[sheet]; parts = [p.strip() for p in str(key).split("|")]
    cols = KEYS[sheet]
    if len(parts) < len(cols): parts += [""] * (len(cols) - len(parts))
    m = pd.Series(True, index=d.index)
    for c, p in zip(cols, parts):
        m &= d[c].map(cl) == p
    return d.index[m].tolist()

# earlier batches' retired ids and NEW ids already assigned
used_ids = set(x["entities"].entity_id)
for f in os.listdir(REV):
    m_ = re.match(r"changes_v12_batch(\d+)\.xlsx", f)
    if m_ and int(m_.group(1)) < batch:  # only earlier batches: new IDs stay stable when a batch is re-merged
        try: used_ids |= set(pd.read_excel(os.path.join(REV, f), "add_entities", dtype=str).entity_id)
        except Exception: pass
next_id = max(int(i[1:]) for i in used_ids if re.fullmatch(r"E\d{4}", str(i))) + 1

edits, adds, dels, retire, qs, problems = [], {s: [] for s in SHEETS}, {s: [] for s in SHEETS}, [], [], []
newmap = {}
for cid in cases:
    p = os.path.join(NOTES, f"{cid}_changes.csv")
    if not os.path.exists(p):
        problems.append(f"{cid}: no changes file"); continue
    ch = pd.read_csv(p, dtype=str, keep_default_na=False)
    ch["new_value"] = ch.new_value.str.strip()
    exp = ["kind", "sheet", "key", "column", "old_value", "new_value", "reason", "decision_ref"]
    if list(ch.columns) != exp:
        problems.append(f"{cid}: header {list(ch.columns)}"); continue
    for i, r in ch.iterrows():
        tag = f"{cid} line {i + 2}"
        k, s = r.kind.strip(), r.sheet.strip()
        if k == "question":
            qs.append(dict(case_id=cid, sheet=s, key=r.key, column=r.column, current_value=r.old_value, proposal=r.new_value,
                           question=r.reason, decision_ref=r.decision_ref)); continue
        if k == "retire":
            retire.append(dict(retired_id=r.key, surviving_id=r.new_value, case_id=cid, reason=r.reason, decision_ref=r.decision_ref)); continue
        if s not in SHEETS:
            problems.append(f"{tag}: unknown sheet {s}"); continue
        if k == "edit":
            rows = find(s, r.key)
            if len(rows) != 1:
                problems.append(f"{tag}: key {r.key} matches {len(rows)} rows in {s}"); continue
            NEWCOLS = {"cases": {"procedings_prec", "leniency_prec", "inspection_prec"}}  # columns added by the review (2026-11-30)
            if r.column not in x[s].columns and r.column not in NEWCOLS.get(s, set()):
                problems.append(f"{tag}: unknown column {r.column}"); continue
            cur = cl(x[s].at[rows[0], r.column]) if r.column in x[s].columns else ""
            if cur != cl(r.old_value):
                problems.append(f"{tag}: old_value mismatch in {s}.{r.column} [{r.key}]: v12 '{cur[:80]}' vs csv '{r.old_value[:80]}'")
            edits.append(dict(sheet=s, key=r.key, xlsx_row=rows[0] + 2, column=r.column, old_value=cur, new_value=r.new_value,
                              reason=r.reason, decision_ref=r.decision_ref, case_id=cid))
        elif k == "add":
            try: row = json.loads(r.new_value)
            except Exception as e:
                problems.append(f"{tag}: add JSON invalid ({e})"); continue
            cols = list(x[s].columns)
            if list(row.keys()) != cols:
                problems.append(f"{tag}: add columns differ from {s}: missing {set(cols) - set(row)}, extra {set(row) - set(cols)}")
                row = {c: row.get(c, "") for c in cols}
            if s == "entities" and str(row["entity_id"]).startswith("NEW"):
                kk = (cid, row["entity_id"])
                if kk not in newmap: newmap[kk] = f"E{next_id:04d}"; next_id += 1
                row["entity_id"] = newmap[kk]
            row = {c: ("" if v is None else str(v)) for c, v in row.items()}
            row = {**row, "_reason": r.reason, "_decision_ref": r.decision_ref, "_case_id": cid}
            adds[s].append(row)
        elif k == "delete":
            rows = find(s, r.key)
            if len(rows) != 1: problems.append(f"{tag}: delete key {r.key} matches {len(rows)} rows")
            dels[s].append(dict(key=r.key, xlsx_row=rows[0] + 2 if len(rows) == 1 else None, reason=r.reason, decision_ref=r.decision_ref, case_id=cid))
        else:
            problems.append(f"{tag}: unknown kind {k}")

# NEW placeholders used in liable_via / edits of the same case
for s in SHEETS:
    for row in adds[s]:
        for c, v in list(row.items()):
            if isinstance(v, str) and "NEW" in v:
                row[c] = re.sub(r"NEW\d+", lambda m: newmap.get((row["_case_id"], m.group(0)), m.group(0)), v)
for e in edits:
    if "NEW" in str(e["new_value"]):
        e["new_value"] = re.sub(r"NEW\d+", lambda m: newmap.get((e["case_id"], m.group(0)), m.group(0)), e["new_value"])

# duplicate cell edits
ed = pd.DataFrame(edits)
if not ed.empty:
    dup = ed[ed.duplicated(["sheet", "xlsx_row", "column"], keep=False)]
    for _, r in dup.iterrows(): problems.append(f"duplicate edit {r.sheet} row {r.xlsx_row} {r.column}")

out = os.path.join(REV, f"changes_v12_batch{batch:02d}.xlsx")
with pd.ExcelWriter(out) as w:
    (ed if not ed.empty else pd.DataFrame(columns=["sheet", "key", "xlsx_row", "column", "old_value", "new_value", "reason", "decision_ref", "case_id"])).to_excel(w, "edits", index=False)
    for s in SHEETS:
        if adds[s]: pd.DataFrame(adds[s]).to_excel(w, f"add_{s}", index=False)
    for s in SHEETS:
        if dels[s]: pd.DataFrame(dels[s]).to_excel(w, f"delete_{s}", index=False)
    prev = []
    for b in range(1, batch):
        f = os.path.join(REV, f"changes_v12_batch{b:02d}.xlsx")
        if os.path.exists(f):
            try: prev.append(pd.read_excel(f, "retired_ids", dtype=str))
            except Exception: pass
    rt = pd.DataFrame(retire, columns=["retired_id", "surviving_id", "case_id", "reason", "decision_ref"])
    rt = rt.groupby(["retired_id", "surviving_id"], as_index=False).agg(lambda s: " / ".join(dict.fromkeys(s)))
    pd.concat(prev + [rt]).to_excel(w, "retired_ids", index=False)
    pd.DataFrame(qs, columns=["case_id", "sheet", "key", "column", "current_value", "proposal", "question", "decision_ref"]).to_excel(w, "questions", index=False)
print(out)
print(f"edits {len(edits)} | adds {sum(map(len, adds.values()))} | deletes {sum(map(len, dels.values()))} | retired {len(retire)} | questions {len(qs)}")
print("new ids:", newmap)
print("PROBLEMS:" if problems else "no validation problems", *problems, sep="\n  ")
