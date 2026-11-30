"""Standardize the formatting of a cartel_manual workbook (never writes into data/raw).

Usage: python -I src/standardize_workbook.py <in.xlsx> <out.xlsx>

- header fill from the codebook status: key = blue, v10 = grey, code/required/if stated/free = yellow, derived/admin = no fill
- bold Calibri 11 headers; header row frozen (B2 on entities)
- number formats: yyyy-mm-dd on date columns, General elsewhere; numbers stored as text converted; mkt_year as text
- dropdowns (data validation) on every categorical column, from the lists sheet, rows 2-5000
- readme and codebook text updated for v13
Data values are not changed except the type fixes above.
"""
import sys, os, re, warnings, datetime as dt
import openpyxl
from openpyxl.styles import PatternFill, Font
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

warnings.filterwarnings("ignore")
src, out = sys.argv[1], sys.argv[2]
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
assert not os.path.normcase(os.path.abspath(out)).startswith(os.path.normcase(os.path.join(ROOT, "data", "raw"))), "never write into data/raw"
wb = openpyxl.load_workbook(src)
DATA = ["cases", "decisions", "infringements", "nace", "scope", "undertakings", "entities"]
BLUE, GREY, YELLOW = (PatternFill("solid", fgColor=c) for c in ("DDEBF7", "D9D9D9", "FFF2CC"))
NOFILL = PatternFill(fill_type=None)
COLOUR = {"key": BLUE, "v10": GREY, "code": YELLOW, "required": YELLOW, "if stated": YELLOW, "free": YELLOW, "derived": NOFILL, "admin": NOFILL}

# ---------------- codebook statuses (and the coded row now that coded is dropped)
cbws = wb["codebook"]; ch = {c.value: c.column for c in cbws[1]}
status = {}
for r in range(2, cbws.max_row + 1):
    t, v, s = (cbws.cell(r, ch[k]).value for k in ("table", "variable", "status"))
    if v == "coded / coded_date" and "coded" not in [c.value for c in wb["cases"][1]]:
        cbws.cell(r, ch["variable"]).value = "coded_date"; cbws.cell(r, ch["type"]).value = "date"
        cbws.cell(r, ch["description"]).value = "Date the case was coded and verified against the decision (v13 review: all cases)."
        v = "coded_date"
    if t and v and s:
        for part in re.split(r"\s*(?:/|\+)\s*", str(v)): status[(t, part.strip())] = s
    if t == "status:":
        cbws.cell(r, ch["variable"]).value = ("key = identifier (blue header); v10 = migrated from v10 and checked in the v13 review (grey); code = coded from the decision; "
            "required = must be filled for every row; if stated = filled where the decision states it; free = notes (code, required, if stated and free: yellow); "
            "derived = recomputed; admin = not for analysis (derived and admin: no fill); rule = convention applying across tables")

# ---------------- headers, freeze panes, formats, types
lists = wb["lists"]; lh = {c.value: c.column for c in lists[1] if c.value}
def listref(name):
    j = lh[name]; last = max(r for r in range(1, lists.max_row + 1) if lists.cell(r, j).value not in (None, ""))
    L = get_column_letter(j); return f"lists!${L}$2:${L}${last}"
DV = {"cases": {"detect_type": "detect_type", "procedings_prec": "prec", "leniency_prec": "prec", "inspection_prec": "prec"},
      "decisions": {"decision_type": "decision_type", "procedure": "procedure"},
      "infringements": {"split_basis": "split_basis", "start_prec": "prec", "end_prec": "prec", "market_side": "market_side", "end_type": "end_type",
                        **{c: "yesno" for c in ["c_price", "c_quota", "c_allocation", "c_bid", "c_info", "c_tech", "c_product", "c_exclusion"]}},
      "nace": {"nace_role": "nace_role", "nace_source": "nace_source"},
      "scope": {"scope_source": "scope_source"},
      "undertakings": {"leniency": "leniency"},
      "entities": {"entity_role": "entity_role", "addressee": "yesno", "participant_type": "participant_type", "start_prec": "prec", "end_prec": "prec"}}
DATECOL = re.compile(r"(_date$|^scope_start$|^scope_end$)")
NUMCOL = {("infringements", "mkt_share_lo"), ("infringements", "mkt_share_hi"), ("undertakings", "fine_eur")}
report = []
for s in DATA + ["codebook", "ref_ctry_timeline", "lists"]:
    ws = wb[s]
    ws.freeze_panes = "B2" if s == "entities" else ("A2" if s != "lists" else None)
    hdr = {c.value: c.column for c in ws[1] if c.value}
    for c in ws[1]:
        if c.value in (None, ""): c.fill = NOFILL; c.font = Font(name="Calibri", size=11)
    last = max([r for r in range(2, ws.max_row + 1) if any(ws.cell(r, j).value not in (None, "") for j in hdr.values())] + [1])
    for col, j in hdr.items():
        h = ws.cell(1, j); h.font = Font(name="Calibri", size=11, bold=True)
        if s in DATA:
            st = status.get((s, col))
            if st is None: report.append(f"no codebook status: {s}.{col}")
            h.fill = COLOUR.get(st, NOFILL)
        else:
            h.fill = GREY
        if s not in DATA: continue
        for r in range(2, last + 1):
            c = ws.cell(r, j); v = c.value
            if DATECOL.search(col):
                if isinstance(v, str) and re.fullmatch(r"\d{4}-\d{2}-\d{2}", v.strip()):
                    c.value = dt.datetime.strptime(v.strip(), "%Y-%m-%d"); report.append(f"text date -> date: {s}!{c.coordinate}")
                c.number_format = "yyyy-mm-dd"
            else:
                c.number_format = "General"
                if (s, col) in NUMCOL and isinstance(v, str) and re.fullmatch(r"-?\d+(\.\d+)?", v.strip()):
                    f = float(v); c.value = int(f) if f.is_integer() else f; report.append(f"text number -> number: {s}!{c.coordinate}")
                if (s, col) == ("infringements", "mkt_year") and isinstance(v, (int, float)):
                    c.value = str(int(v))
    # dropdowns: drop the old (partial) ones, add one per categorical column over rows 2-5000
    if s in DATA:
        ws.data_validations.dataValidation = []
        for col, lst in DV.get(s, {}).items():
            if col not in hdr: continue
            L = get_column_letter(hdr[col])
            dv = DataValidation(type="list", formula1=f"={listref(lst)}", allow_blank=True, showErrorMessage=True,
                                errorTitle="Value not in list", error=f"Allowed values: lists column {lst}")
            dv.add(f"{L}2:{L}5000"); ws.add_data_validation(dv)

# ---------------- readme
rd = wb["readme"]
def setrow(label, text):
    for r in range(1, rd.max_row + 1):
        if rd.cell(r, 1).value == label: rd.cell(r, 2).value = text; return r
    report.append(f"readme label not found: {label}")
cases = wb["cases"]; chd = {c.value: c.column for c in cases[1]}
n_all = sum(1 for r in range(2, cases.max_row + 1) if cases.cell(r, 1).value)
n_uni = sum(1 for r in range(2, cases.max_row + 1) if cases.cell(r, 1).value and cases.cell(r, chd["exclude_reason"]).value in (None, ""))
cnt = lambda s: sum(1 for r in range(2, wb[s].max_row + 1) if wb[s].cell(r, 1).value)
ent = wb["entities"]; ids = {ent.cell(r, 1).value for r in range(2, ent.max_row + 1) if ent.cell(r, 1).value}
rd.cell(1, 1).value = "EU Cartel Decisions Database (cartel_manual) - version 13"
setrow("Version", "13 · 30 November 2026 · status: all 184 cases coded and reviewed against the decisions")
setrow("Coverage", f"All {n_all} cases listed as cartel cases in the Commission case search (export of 19 October 2026). {n_uni} cases are in the database universe and coded in full: "
       f"{cnt('decisions')} decisions, {cnt('infringements')} infringements, {cnt('entities'):,} entity rows ({len(ids):,} legal persons). The other {n_all - n_uni} cases are recorded in cases only, "
       "with exclude_reason (\"duplicate of AT.nnnnn\" points to the case that holds their decision).".replace(",", " "))
setrow("decision_id", "case_id + _d + n. Permanent; n does not necessarily follow the chronological order: decision_seq gives the order.")
setrow("entity_id", "Ennnn: one legal person across all cases (reused when the same legal person appears again, including under a former name); different legal persons with the same name get different IDs; when two IDs turned out to be one legal person the lowest survives.")
setrow("Dates", "ISO format (yyyy-mm-dd). Precision in _prec (day / month / year / approx), also for the three dates in cases. Imprecise dates: start = first day, end = last day of the month or year given; event dates in cases: first day.")
setrow("Industries", "NACE Rev. 2 only. One restricted code per product market; a second code only for distinct products. Buyer cartels: the product bought is restricted and the buyers' own industry is a participant code. nace_code_ec is the Commission code; nace_source = ec_db where the code equals it, decision otherwise.")
setrow("Entity roles", "entity_role = what the legal person itself did (direct / parent / successor / not_stated). Named predecessors and acting subsidiaries that are not held liable themselves are rows with addressee = 0 and liable_via pointing to the addressee that answers for them (codebook rules I1-I3, R1-R7).")
setrow("Location of participants", "ctry_iso = registered country, one rule applied per decision: decision statement -> name or legal form -> address -> not_stated. Participants for whom nobody is held liable are not recorded.")
setrow("Header colours", "Blue = identifier; grey = carried over from v10 (checked in the v13 review); yellow = coded from the decisions; no fill = derived or administrative. Same as the status column of the codebook.")
setrow("NACE use", "All restricted codes per infringement (several only for distinct products); participant codes excluded.")
r46 = setrow("v12 (Nov 2026)", rd.cell(46, 2).value)
if r46 and not any(rd.cell(r, 1).value == "v13 (Nov 2026)" for r in range(1, rd.max_row + 1)):
    rd.insert_rows(r46)
    rd.cell(r46, 1).value = "v13 (Nov 2026)"; rd.cell(r46, 1)._style = rd.cell(r46 + 1, 1)._style; rd.cell(r46, 2)._style = rd.cell(r46 + 1, 2)._style
    rd.cell(r46, 2).value = ("Full review of v12 against the decisions (rules in the codebook): every row and reference checked; entity identity and succession rules I1-I3 / R1-R7 "
        "(named predecessors and acting subsidiaries as addressee-0 rows; firm_former and ctry_iso per decision); groups numbered in the order of the undertakings section; "
        "one restricted NACE code per product market, nace_main and nace_conf dropped; fixed note clauses; date precision in cases; leniency_date only when stated; "
        "every infringement has a conduct tag; AT.35814 coded; re-adoptions AT.39234 and AT.39966 and the AT.35860 folder coded as duplicates; decision_type repeal; "
        "firm_exclude and coded dropped; header colours by codebook status; dropdowns on all categorical columns.")
for r in range(1, rd.max_row + 1):
    if rd.cell(r, 1).value == "Citation":
        rd.cell(r, 2).value = re.sub(r"version \d+", "version 13", str(rd.cell(r, 2).value))
wb.save(out)
print(out); print("\n".join(report[:40])); print(len(report), "report lines")
