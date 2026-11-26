"""Rules-v2 tools for the per-case change files (never writes a workbook).

  python -I src/review_v2.py normalize <case|crosscase-file-stem> ...   mechanical v2 fixes in notes/<x>_changes.csv
  python -I src/review_v2.py state <out.md> <case> ...                  current notes / NACE / ref state for a v2 pass
  python -I src/review_v2.py fold <case> ...                            merge notes/<case>_v2.csv into <case>_changes.csv

normalize: fine_ref = Art. 2 point(s) + parts (explanation clauses dropped, court clauses kept);
entity_ref = Art. 1 point only on addressee-1 direct/parent rows; nace_conf / nace_main never edited (blank in adds);
reason starts with a standard tag. A cell whose final value equals v12 loses its edit.
"""
import sys, os, re, json, csv, warnings
import pandas as pd

warnings.filterwarnings("ignore")
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
N = os.path.join(ROOT, "data/interim/review/notes")
H = ["kind", "sheet", "key", "column", "old_value", "new_value", "reason", "decision_ref"]
X = pd.read_excel(os.path.join(ROOT, "data/raw/cartel/manual/cartel_manual_v12.xlsx"), sheet_name=None, dtype=str)
SHEETS = ["cases", "decisions", "infringements", "nace", "scope", "undertakings", "entities"]
KEYS = {"cases": ["case_id"], "decisions": ["decision_id"], "infringements": ["infringement_id"], "nace": ["infringement_id", "nace_code"],
        "scope": ["infringement_id", "ctry_iso", "scope_start"], "undertakings": ["group_id"], "entities": ["entity_id", "infringement_id", "group_id", "start_date"]}
NOTECOLS = {"cases": "notes", "decisions": "decision_note", "infringements": "notes", "scope": "product_note", "entities": "entity_notes"}

def cl(v):
    if v is None or (isinstance(v, float) and pd.isna(v)): return ""
    v = str(v).strip(); return v[:-9] if v.endswith(" 00:00:00") else v
def key_of(s, r): return " | ".join(cl(r[c]) for c in KEYS[s])
INF = dict(zip(X["infringements"].infringement_id, X["infringements"].case_id))
def case_rows(s, cid):
    d = X[s]
    m = d.case_id == cid if "case_id" in d else d.infringement_id.map(INF) == cid
    return d[m]
V12 = {s: {key_of(s, r): r for _, r in X[s].iterrows()} for s in SHEETS}

def load(stem): return pd.read_csv(os.path.join(N, stem + "_changes.csv"), dtype=str, keep_default_na=False)
def save(stem, d):
    d = d[H]
    with open(os.path.join(N, stem + "_changes.csv"), "w", encoding="utf-8", newline="") as f:
        w = csv.writer(f); w.writerow(H); w.writerows(d.values.tolist())

# ---------------------------------------------------------------- transforms
COURT = re.compile(r"^(GC|CJ|General Court|Court of Justice)\b|\b[TC]-\d+/\d+")
def fine_ref_v2(v):
    if not v: return v
    parts = [p.strip() for p in v.split("; ")]
    keep = [parts[0]] + [p for p in parts[1:] if COURT.search(p) and not re.search(r"leniency|reduction|immunity|%", p, re.I)]
    return "; ".join(keep)
def entity_ref_v2(v):
    if not v: return v
    out = []
    for part in [p.strip() for p in v.split(";") if p.strip()]:
        m = re.match(r"^(d\d+)\s+(.*)$", part)
        if not m: return v
        toks = [t.strip() for t in m.group(2).split(",")]
        arts, kind = [], None
        for t in toks:
            if t.startswith("Art."): kind = "art"; arts.append(t)
            elif t.startswith(("rec.", "fn.", "sum.")): kind = "rec"
            elif kind == "art" and re.match(r"^\d|^\(", t): arts.append(t)
        if arts: out.append(f"{m.group(1)} " + ", ".join(arts))
    return "; ".join(out) if out else v
TAGS = [(r"renumber|group order|order of (the )?undertakings", "[renumber]"), (r"retire", "[retire]"), (r"firm_former|former name", "[firm_former]"),
        (r"ctry|country of registration|registered", "[ctry]"), (r"address", "[address]"), (r"Art\.? ?[45]|addressee article|firm name|spelling|exact name", "[Art. 4 name]"),
        (r"role|direct|parent|successor", "[role]"), (r"addressee", "[addressee]"), (r"nace", "[nace]"), (r"scope", "[scope]"),
        (r"verbatim|product_verbatim|conduct_text|mkt_share_txt", "[verbatim]"), (r"conduct|c_\w+ flag|flag", "[conduct]"), (r"market share|mkt", "[mkt]"),
        (r"end_type|end_ref|duration", "[end]"), (r"note", "[note]"), (r"fine", "[fine]"), (r"leniency", "[leniency]"), (r"decision", "[decision]"),
        (r"date|precision|_prec", "[date]"), (r"ref|recital|padded|range", "[ref]")]
def tag(reason, sheet, col, kind):
    if reason.startswith("["): return reason
    if kind == "add": t = "[add]"
    elif kind == "delete": t = "[delete]"
    elif kind == "retire": t = "[retire]"
    else:
        t = next((t for p, t in TAGS if re.search(p, f"{col} {reason}", re.I)), "[case]")
        if col.endswith("_ref") or col in ("detect_ref",): t = "[ref]"
        if col in NOTECOLS.values(): t = "[note]"
        if col == "group_id": t = "[renumber]"
        COLTAG = {"firm": "[Art. 4 name]", "address": "[address]", "firm_former": "[firm_former]", "ctry_iso": "[ctry]", "entity_role": "[role]",
                  "addressee": "[addressee]", "liable_via": "[role]", "nace_code": "[nace]", "nace_role": "[nace]", "nace_source": "[nace]",
                  "product_verbatim": "[verbatim]", "conduct_text": "[verbatim]", "mkt_share_txt": "[mkt]", "mkt_share_lo": "[mkt]", "mkt_share_hi": "[mkt]",
                  "mkt_year": "[mkt]", "end_type": "[end]", "fine_eur": "[fine]", "leniency": "[leniency]", "decision_type": "[decision]",
                  "legal_basis": "[decision]", "procedure": "[decision]", "detect_type": "[case]", "exclude_reason": "[case]", "market_side": "[conduct]"}
        if col in COLTAG: t = COLTAG[col]
        if col.startswith("c_"): t = "[conduct]"
        if sheet == "scope" and col in ("ctry_iso", "scope_start", "scope_end", "scope_source"): t = "[scope]"
        if col in ("start_date", "end_date", "start_prec", "end_prec", "infr_start_date", "infr_end_date"): t = "[date]"
    return f"{t} {reason}".strip()

def short(r, n=12):
    w = r.split()
    return " ".join(w[:n + 1]) + (" …" if len(w) > n + 1 else "")

def current(stem, d):
    """state of every v12 row touched + rows of the case: {(sheet,key): {col: value}} with edits applied"""
    st = {}
    for _, r in d[d.kind == "edit"].iterrows():
        st.setdefault((r.sheet, r.key), {})[r.column] = r.new_value
    return st

def normalize(stem):
    d = load(stem)
    d = d[~((d.kind == "edit") & (d.sheet == "nace") & d.column.isin(["nace_conf", "nace_main"]))]
    for i, r in d[(d.kind == "add") & (d.sheet == "nace")].iterrows():
        j = json.loads(r.new_value); j["nace_conf"] = ""; j["nace_main"] = ""; d.at[i, "new_value"] = json.dumps(j, ensure_ascii=False)
    cid = stem if stem.startswith("AT.") else None
    new = []
    # undertakings fine_ref
    keys = set(case_rows("undertakings", cid).group_id) if cid else set()
    keys |= set(d[(d.sheet == "undertakings")].key)
    for k in sorted(keys):
        if k not in V12["undertakings"]: continue
        m = (d.kind == "edit") & (d.sheet == "undertakings") & (d.key == k) & (d.column == "fine_ref")
        cur = d.loc[m, "new_value"].iloc[0] if m.any() else cl(V12["undertakings"][k].fine_ref)
        tgt = fine_ref_v2(cur)
        if m.any() and tgt != cur: d.loc[m, ["new_value", "reason"]] = [tgt, "[ref] fine_ref v2: Art. 2 point and parts only"]
        elif tgt != cur: new.append(["edit", "undertakings", k, "fine_ref", cur, tgt, "[ref] fine_ref v2: Art. 2 point and parts only", ""])
    for i, r in d[(d.kind == "add") & (d.sheet == "undertakings")].iterrows():
        j = json.loads(r.new_value); j["fine_ref"] = fine_ref_v2(j.get("fine_ref", "")); d.at[i, "new_value"] = json.dumps(j, ensure_ascii=False)
    # entities entity_ref
    ents = case_rows("entities", cid) if cid else pd.DataFrame(columns=X["entities"].columns)
    ekeys = {key_of("entities", r) for _, r in ents.iterrows()} | {k for k in d[d.sheet == "entities"].key if cid is None or f" | {cid}_" in k}
    for k in sorted(ekeys):
        if k not in V12["entities"]: continue
        r12 = V12["entities"][k]
        def val(col):
            m = (d.kind == "edit") & (d.sheet == "entities") & (d.key == k) & (d.column == col)
            return (d.loc[m, "new_value"].iloc[0] if m.any() else cl(r12[col])), m
        role, _ = val("entity_role"); addr, _ = val("addressee"); cur, m = val("entity_ref")
        if addr != "1" or role not in ("direct", "parent"): continue
        tgt = entity_ref_v2(cur)
        if m.any() and tgt != cur: d.loc[m, ["new_value", "reason"]] = [tgt, "[ref] entity_ref v2: Art. 1 point only"]
        elif tgt != cur: new.append(["edit", "entities", k, "entity_ref", cur, tgt, "[ref] entity_ref v2: Art. 1 point only", ""])
    for i, r in d[(d.kind == "add") & (d.sheet == "entities")].iterrows():
        j = json.loads(r.new_value)
        if j.get("addressee") == "1" and j.get("entity_role") in ("direct", "parent"): j["entity_ref"] = entity_ref_v2(j.get("entity_ref", ""))
        d.at[i, "new_value"] = json.dumps(j, ensure_ascii=False)
    if new: d = pd.concat([d, pd.DataFrame(new, columns=H)])
    # drop no-op edits, tag reasons
    def textdate(r):  # v12 date stored as text: an edit with the same value turns it into a real date
        if r.kind != "edit" or r.column not in ("start_date", "end_date", "infr_start_date", "infr_end_date", "scope_start", "scope_end",
                                                "procedings_date", "leniency_date", "inspection_date", "decision_date", "coded_date"): return False
        raw = V12.get(r.sheet, {}).get(r.key)
        return raw is not None and isinstance(raw[r.column], str) and not raw[r.column].endswith(" 00:00:00")
    raw = lambda v: str(v)[:-9] if str(v).endswith(" 00:00:00") else str(v)  # no strip: whitespace fixes are real edits
    d = d[~((d.kind == "edit") & (d.old_value.map(raw) == d.new_value.map(raw)) & ~d.apply(textdate, axis=1))]
    d["reason"] = [short(tag(r.reason, r.sheet, r.column, r.kind)) for _, r in d.iterrows()]
    save(stem, d)
    return len(d)

def state(out, cases):
    L = ["# Current state for the rules-v2 pass (v12 value | value after this review's edits)\n"]
    for cid in cases:
        d = load(cid); st = current(cid, d)
        L.append(f"\n## {cid}\n")
        # notes cells
        L.append("\n### notes cells (sheet | key | column | v12 | current)\n")
        for s, col in NOTECOLS.items():
            rows = case_rows(s, cid)
            keys = [key_of(s, r) for _, r in rows.iterrows()]
            for k in keys:
                v12 = cl(V12[s][k][col]); cur = st.get((s, k), {}).get(col, v12)
                if v12 or cur: L.append(f"- {s} | {k} | {col} | {v12} | {cur}\n")
        for _, r in d[(d.kind == "add") & d.sheet.isin(list(NOTECOLS))].iterrows():
            j = json.loads(r.new_value); col = NOTECOLS[r.sheet]
            if j.get(col): L.append(f"- ADD {r.sheet} | {r.key} | {col} | | {j[col]}\n")
        # nace
        L.append("\n### NACE (infringement: product_verbatim | nace_code_ec; rows: code role source ref)\n")
        for _, ir in case_rows("infringements", cid).iterrows():
            iid = ir.infringement_id; pv = st.get(("infringements", iid), {}).get("product_verbatim", cl(ir.product_verbatim))
            L.append(f"- {iid}: {pv} | EC {cl(ir.nace_code_ec)} | market_side {st.get(('infringements', iid), {}).get('market_side', cl(ir.market_side))}\n")
            for _, nr in X["nace"][X["nace"].infringement_id == iid].iterrows():
                k = key_of("nace", nr); deleted = ((d.kind == "delete") & (d.key == k)).any(); e = st.get(("nace", k), {})
                L.append(f"    - v12 {cl(nr.nace_code)} {e.get('nace_role', cl(nr.nace_role))} {e.get('nace_source', cl(nr.nace_source))} {e.get('nace_ref', cl(nr.nace_ref))}{' DELETED' if deleted else ''}\n")
            for _, r in d[(d.kind == "add") & (d.sheet == "nace") & d.key.str.startswith(iid + " |")].iterrows():
                j = json.loads(r.new_value); L.append(f"    - ADD {j['nace_code']} {j['nace_role']} {j['nace_source']} {j['nace_ref']}\n")
        # addressee-0 / successor refs
        L.append("\n### addressee-0 / successor rows (key | role | addressee | liable_via | entity_ref current)\n")
        for _, er in case_rows("entities", cid).iterrows():
            k = key_of("entities", er); e = st.get(("entities", k), {})
            role = e.get("entity_role", cl(er.entity_role)); ad = e.get("addressee", cl(er.addressee))
            if ad == "0" or role == "successor":
                L.append(f"- {k} | {role} | {ad} | {e.get('liable_via', cl(er.liable_via))} | {e.get('entity_ref', cl(er.entity_ref))}\n")
        for _, r in d[(d.kind == "add") & (d.sheet == "entities")].iterrows():
            j = json.loads(r.new_value)
            if j.get("addressee") == "0" or j.get("entity_role") == "successor":
                L.append(f"- ADD {r.key} | {j.get('entity_role')} | {j.get('addressee')} | {j.get('liable_via')} | {j.get('entity_ref')}\n")
    open(out, "w", encoding="utf-8").write("".join(L)); print(out)

def fold(cid):
    p = os.path.join(N, cid + "_v2.csv")
    if not os.path.exists(p): print(cid, "no _v2.csv"); return
    v = pd.read_csv(p, dtype=str, keep_default_na=False); d = load(cid)
    for _, r in v.iterrows():
        if r.kind == "edit":
            m = (d.kind == "edit") & (d.sheet == r.sheet) & (d.key == r.key) & (d.column == r.column)
            if m.any(): d.loc[m, ["new_value", "reason", "decision_ref"]] = [r.new_value, r.reason, r.decision_ref]
            else: d = pd.concat([d, pd.DataFrame([r[H].tolist()], columns=H)])
        elif r.kind == "add_json":  # change a field of an add row: column = field, key = add key
            m = (d.kind == "add") & (d.sheet == r.sheet) & (d.key == r.key); assert m.sum() == 1, (cid, r.key)
            i = d.index[m][0]; j = json.loads(d.at[i, "new_value"]); j[r.column] = r.new_value; d.at[i, "new_value"] = json.dumps(j, ensure_ascii=False)
        elif r.kind == "undo":  # remove a line of the case file (sheet, key, column; column blank for add/delete)
            m = (d.sheet == r.sheet) & (d.key == r.key) & ((d.column == r.column) | (r.column == ""))
            d = d[~m]
        else:
            d = pd.concat([d, pd.DataFrame([r[H].tolist()], columns=H)])
    d = d.drop_duplicates()
    save(cid, d); print(cid, "folded", len(v))

if __name__ == "__main__":
    cmd = sys.argv[1]
    if cmd == "normalize":
        for s in sys.argv[2:]: print(s, normalize(s))
    elif cmd == "state": state(sys.argv[2], sys.argv[3:])
    elif cmd == "fold":
        for c in sys.argv[2:]: fold(c)
