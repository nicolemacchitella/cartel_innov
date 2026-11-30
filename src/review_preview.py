"""Replay changes_v12_batchNN.xlsx files onto a copy of v12 and write two review workbooks (never touches data/raw).

Usage: python -I src/review_preview.py <changes1.xlsx> [<changes2.xlsx> ...]
Writes, next to the last changes file:
  v12_reviewed_<tag>_highlight.xlsx  every change coloured, old value + reason in a cell comment,
                                    plus sheets 'changelog' (one row per change) and 'deleted_rows'
  v12_reviewed_<tag>_clean.xlsx      same content, no colours or comments (copy sheets/rows from here)
Colours: yellow = edited cell, green = added row, orange = entity_id / liable_via changed by retired_ids.
All edits of all batches are keyed on v12 rows, so they are applied first, then deletes, then adds, then retired IDs.
Types follow v12: dates as Excel dates (yyyy-mm-dd), 0/1 flags and amounts as numbers.
"""
import sys, os, re, datetime as dt, warnings
from copy import copy
import openpyxl
from openpyxl.styles import PatternFill, Font
from openpyxl.comments import Comment
import pandas as pd

warnings.filterwarnings("ignore")
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
WB = os.path.join(ROOT, "data/raw/cartel/manual/cartel_manual_v12.xlsx")
SHEETS = ["cases", "decisions", "infringements", "nace", "scope", "undertakings", "entities"]
YEL, GRN, ORA, RED = (PatternFill("solid", fgColor=c) for c in ("FFF2A8", "C6EFCE", "FFD8A8", "FFC7CE"))
DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}( 00:00:00)?$")
NUM_RE = re.compile(r"^-?\d+(\.\d+)?$")

files = [os.path.abspath(f) for f in sys.argv[1:]]
assert files, __doc__
out_dir = os.path.dirname(files[-1])
assert not os.path.normcase(out_dir).startswith(os.path.normcase(os.path.join(ROOT, "data", "raw"))), "never write into data/raw"
tag = "_".join(re.search(r"batch(\d+)", os.path.basename(f)).group(0) for f in files) if len(files) < 4 else f"batch01-{re.search(r'batch(\d+)', files[-1]).group(1)}"

wb = openpyxl.load_workbook(WB)
# columns added by the review (rules of 2026-11-30): new column -> column it follows
NEWCOLS = {"cases": {"procedings_prec": "procedings_date", "leniency_prec": "leniency_date", "inspection_prec": "inspection_date"}}
for s_, cols_ in NEWCOLS.items():
    ws_ = wb[s_]
    for new_, anchor_ in cols_.items():
        h_ = [c.value for c in ws_[1]]
        if new_ in h_: continue
        j_ = h_.index(anchor_) + 1
        ws_.insert_cols(j_ + 1)
        ws_.cell(1, j_ + 1, new_)._style = copy(ws_.cell(1, j_)._style)
hdr = {s: {c.value: i + 1 for i, c in enumerate(wb[s][1]) if c.value} for s in SHEETS}
def last_row(ws):
    r = ws.max_row
    while r > 1 and all(c.value in (None, "") for c in ws[r]): r -= 1
    return r
nrows = {s: last_row(wb[s]) for s in SHEETS}
# column kinds from the existing v12 values
kind = {}
for s in SHEETS:
    ws = wb[s]
    for col, j in hdr[s].items():
        vals = [ws.cell(r, j).value for r in range(2, nrows[s] + 1)]
        vals = [v for v in vals if v not in (None, "")]
        if vals and sum(isinstance(v, dt.datetime) for v in vals) > len(vals) / 2: kind[s, col] = "date"
        elif vals and sum(isinstance(v, (int, float)) and not isinstance(v, bool) for v in vals) > len(vals) / 2: kind[s, col] = "num"
        else: kind[s, col] = "text"
fmt = {}
for s in SHEETS:
    for col, j in hdr[s].items():
        c = wb[s].cell(2, j); fmt[s, col] = (c.number_format, copy(c.font), copy(c.alignment))

# net comparison with v12 (2026-11-30): remember every v12 cell and carry the v12 row number in a helper column
TRACK = {s: max(hdr[s].values()) + 1 for s in SHEETS}
orig = {s: {} for s in SHEETS}
for s in SHEETS:
    ws = wb[s]
    for r_ in range(2, nrows[s] + 1):
        orig[s][r_] = {col: ws.cell(r_, j).value for col, j in hdr[s].items()}
        ws.cell(r_, TRACK[s], r_)
reasons = {}

def conv(s, col, v):
    if v is None or (isinstance(v, float) and pd.isna(v)): return None
    v = str(v).strip()
    if v == "": return None
    k = kind.get((s, col), "text")
    if k == "date" and DATE_RE.match(v): return dt.datetime.strptime(v[:10], "%Y-%m-%d")
    if k == "num" and NUM_RE.match(v):
        f = float(v); return int(f) if f.is_integer() else f
    return v
def show(v):
    if isinstance(v, dt.datetime): return v.strftime("%Y-%m-%d")
    return "" if v is None else str(v)

log, marks, dels, adds, retired = [], [], {s: [] for s in SHEETS}, {s: [] for s in SHEETS}, {}
for f in files:
    b = os.path.basename(f)
    ch = pd.read_excel(f, sheet_name=None, dtype=str)
    for _, r in ch["edits"].iterrows():
        s, row, col = r.sheet, int(r.xlsx_row), r.column
        c = wb[s].cell(row, hdr[s][col])
        old = c.value
        c.value = conv(s, col, r.new_value)
        if kind[s, col] == "date" and isinstance(c.value, dt.datetime): c.number_format = fmt[s, col][0]
        ref_ = "" if pd.isna(r.decision_ref) else str(r.decision_ref)
        reasons.setdefault((s, row, col), []).append(f"{r.reason} [{ref_}] ({b[:-5]})".replace(" []", ""))
        log.append([b, "edit", s, r.key, col, show(old), show(c.value), r.reason, r.decision_ref])
    for s in SHEETS:
        if f"delete_{s}" in ch:
            for _, r in ch[f"delete_{s}"].iterrows():
                dels[s].append((int(r.xlsx_row), r.reason, b)); log.append([b, "delete", s, r.key, "", "", "", r.reason, r.decision_ref])
        if f"add_{s}" in ch:
            for _, r in ch[f"add_{s}"].iterrows():
                adds[s].append((r, b)); log.append([b, "add", s, "", "", "", "", r.get("_reason"), r.get("_decision_ref")])
    if "retired_ids" in ch:
        for _, r in ch["retired_ids"].iterrows(): retired[r.retired_id] = (r.surviving_id, b)

# deleted rows: keep a copy, then remove (bottom-up so v12 row numbers stay valid)
delsheet = []
for s in SHEETS:
    ws = wb[s]
    for row, reason, b in sorted(dels[s], reverse=True):
        delsheet.append([s, row, reason, b] + [show(ws.cell(row, j).value) for j in range(1, len(hdr[s]) + 1)])
        ws.delete_rows(row)
        nrows[s] -= 1
        marks = [(ms, mr - (1 if ms == s and mr > row else 0), mc, fl, cm) for ms, mr, mc, fl, cm in marks if not (ms == s and mr == row)]
# added rows go to their rightful place: after the last row of the same case / infringement / group, or where the
# case belongs in the cases-sheet order when the sheet has no row of that case yet
case_order = [str(wb["cases"].cell(r_, hdr["cases"]["case_id"]).value) for r_ in range(2, nrows["cases"] + 1)]
def rowcase(s, r_):
    ws_ = wb[s]
    if "case_id" in hdr[s]: return str(ws_.cell(r_, hdr[s]["case_id"]).value)
    return str(ws_.cell(r_, hdr[s]["infringement_id"]).value).split("_")[0]
def target(s, rec):
    ws_ = wb[s]; cid = str(rec.get("case_id") or str(rec.get("infringement_id", "")).split("_")[0])
    levels = [("case_id",), ("case_id", "infringement_id"), ("case_id", "infringement_id", "group_id")]
    best = None
    for lv in levels:
        cols_ = [c for c in lv if c in hdr[s] or c == "case_id"]
        hit = None
        for r_ in range(2, nrows[s] + 1):
            ok = rowcase(s, r_) == cid
            for c in cols_[1:]:
                ok = ok and str(ws_.cell(r_, hdr[s][c]).value) == str(rec.get(c))
            if ok: hit = r_
        if hit: best = hit
        else: break
    if best: return best + 1
    later = case_order[case_order.index(cid) + 1:] if cid in case_order else []
    for r_ in range(2, nrows[s] + 1):
        if rowcase(s, r_) in later: return r_
    return nrows[s] + 1
for s in SHEETS:
    ws = wb[s]
    for r, b in adds[s]:
        row = target(s, r)
        if row <= nrows[s]:
            ws.insert_rows(row)
            marks = [(ms, mr + (1 if ms == s and mr >= row else 0), mc, fl, cm) for ms, mr, mc, fl, cm in marks]
        nrows[s] += 1
        for col, j in hdr[s].items():
            c = ws.cell(row, j, conv(s, col, r.get(col)))
            c.number_format, c.font, c.alignment = (copy(x) for x in fmt[s, col])
            marks.append((s, row, col, GRN, None))
        marks.append((s, row, list(hdr[s])[0], GRN, f"added row\n{r.get('_reason')} [{r.get('_decision_ref')}] ({b})"))
# retired IDs (entity_id and liable_via, every case)
ws = wb["entities"]; je, jl = hdr["entities"]["entity_id"], hdr["entities"]["liable_via"]
for row in range(2, nrows["entities"] + 1):
    v = ws.cell(row, je).value
    if v in retired:
        ws.cell(row, je).value = retired[v][0]
        marks.append(("entities", row, "entity_id", ORA, f"was: {v} (retired -> {retired[v][0]}, {retired[v][1]})"))
    lv = ws.cell(row, jl).value
    if lv and any(t.strip() in retired for t in str(lv).split(";")):
        new = ";".join(retired.get(t.strip(), (t.strip(),))[0] for t in str(lv).split(";"))
        ws.cell(row, jl).value = new
        marks.append(("entities", row, "liable_via", ORA, f"was: {lv} (retired IDs)"))

# net changes against v12: yellow only where the final value differs from v12
def same(a, b):
    if a in (None, "") and b in (None, ""): return True
    return type(a) == type(b) and show(a) == show(b)
orange = {(ms, mr, mc) for ms, mr, mc, fl, cm in marks if fl == ORA}
net = []
def rowkey(s, r_):
    ws_ = wb[s]
    return " | ".join(show(ws_.cell(r_, hdr[s][c]).value) for c in ["case_id", "infringement_id", "decision_id", "group_id", "entity_id", "nace_code", "ctry_iso", "start_date"] if c in hdr[s])
for s in SHEETS:
    ws = wb[s]
    for r_ in range(2, nrows[s] + 1):
        t = ws.cell(r_, TRACK[s]).value
        if t is None: continue
        for col, j in hdr[s].items():
            new, old = ws.cell(r_, j).value, orig[s][t].get(col)
            if same(new, old) or (s, r_, col) in orange: continue
            why = reasons.get((s, t, col), [])[-1:]  # the edit that set the final value
            oldtxt = (show(old) or "(blank)") + (" (stored as text)" if isinstance(old, str) and isinstance(new, dt.datetime) else "")
            marks.append((s, r_, col, YEL, "v12: " + oldtxt + chr(10) + chr(10).join(why)))
            net.append([s, rowkey(s, r_), r_, col, show(old), show(new), " / ".join(why)])
for s in SHEETS:
    for r_ in range(2, nrows[s] + 2): wb[s].cell(r_, TRACK[s]).value = None
log_adds = [r for r in log if r[1] in ("add", "delete")]

for s in SHEETS:  # freeze only the header row (v12 had panes frozen deep in some sheets); no filters on data sheets
    wb[s].freeze_panes = "B2" if s == "entities" else "A2"
    wb[s].auto_filter.ref = None
# clean copy first, then the highlighted one
base = os.path.join(out_dir, f"v12_reviewed_{tag}")
wb.save(base + "_clean.xlsx")
for s, row, col, fill, cm in marks:
    c = wb[s].cell(row, hdr[s][col]); c.fill = fill
    if cm: c.comment = Comment(cm[:1500], "review"); c.comment.width, c.comment.height = 420, 160
lg = wb.create_sheet("changelog", 0)
lg.append(["sheet", "row_key", "row_in_this_file", "column", "v12_value", "new_value", "reasons (batch)"])
for r in net: lg.append(r)
for r in log_adds: lg.append([r[2], r[3], "", f"({r[1]} row)", "", "", (f"{r[7]} [{r[8]}]" if isinstance(r[8], str) else str(r[7])) + f" ({r[0][:-5]})"])
ds = wb.create_sheet("deleted_rows", 1)
maxc = max(len(h) for h in hdr.values())
ds.append(["sheet", "v12_row", "reason", "batch"] + [f"col{i}" for i in range(1, maxc + 1)])
for r in delsheet:
    ds.append(r)
    for c in ds[ds.max_row]: c.fill = RED
for w in (lg, ds):  # filters only on the two log sheets (openpyxl writes the hidden _FilterDatabase name)
    w.freeze_panes = "A2"; w.auto_filter.ref = w.dimensions
    for c in w[1]: c.font = Font(bold=True)
wb.save(base + "_highlight.xlsx")
print(base + "_highlight.xlsx"); print(base + "_clean.xlsx")
print({s: nrows[s] - 1 for s in SHEETS}, "| net changed cells", len(net), "| batch edits", sum(1 for r in log if r[1] == "edit"), "| adds", sum(len(v) for v in adds.values()),
      "| deletes", sum(len(v) for v in dels.values()), "| retired", len(retired))
