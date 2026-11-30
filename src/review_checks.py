"""Step-2 automated checks for the cartel coding workbook (report only, never writes the workbook).

Usage: python -I src/review_checks.py <workbook.xlsx> <out_dir>
Reads decision text from data/interim/review/txt/<case>/<file>.raw.txt (pdftotext -raw).
Writes <out_dir>/step2_findings_<stem>.xlsx (findings, summary, decision_pdf_map).
Severity: error = rule violated; check = needs a look at the decision; info = for awareness.
"""
import sys, os, re, glob, hashlib, difflib, warnings
from collections import defaultdict
import pandas as pd

warnings.filterwarnings("ignore")
sys.stdout.reconfigure(encoding="utf-8")
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
WB = sys.argv[1] if len(sys.argv) > 1 else os.path.join(ROOT, "data/raw/cartel/manual/cartel_manual_v12.xlsx")
OUT = sys.argv[2] if len(sys.argv) > 2 else os.path.join(ROOT, "data/interim/review")
TXT = os.path.join(ROOT, "data/interim/review/txt")
PDF = os.path.join(ROOT, "data/raw/cartel/decisions")
NACE_FILE = os.path.join(ROOT, "data/raw/external/nace2_isic4.txt")

x = pd.read_excel(WB, sheet_name=None, dtype=str)
SHEETS = ["cases", "decisions", "infringements", "nace", "scope", "undertakings", "entities"]
for s in SHEETS:
    x[s] = x[s].where(x[s].notna(), None)
# columns dropped in v13: treat as before (coded = 1 for every case, firm_exclude blank)
if "coded" not in x["cases"]: x["cases"]["coded"] = "1"
if "firm_exclude" not in x["entities"]: x["entities"]["firm_exclude"] = None
cases, dec, inf, nace, scope, und, ent = (x[s] for s in SHEETS)

F = []
def add(sev, check, sheet, key, col, val, detail):
    F.append(dict(severity=sev, check=check, sheet=sheet, key=key, column=col,
                  value=None if val is None else str(val)[:300], detail=detail))

def blank(v):
    return v is None or (isinstance(v, float) and pd.isna(v)) or str(v).strip() == ""

def pdate(v):
    if blank(v): return None
    try: return pd.Timestamp(str(v).strip())
    except Exception: return "BAD"

KEYCOLS = {"cases": ["case_id"], "decisions": ["decision_id"], "infringements": ["infringement_id"],
           "nace": ["infringement_id", "nace_code"], "scope": ["infringement_id", "ctry_iso", "scope_start"],
           "undertakings": ["group_id"], "entities": ["entity_id", "infringement_id", "group_id", "start_date"]}
def key(sheet, r):
    return " | ".join("" if blank(r[k]) else str(r[k]).replace(" 00:00:00", "") for k in KEYCOLS[sheet])

excluded = set(cases.loc[cases.exclude_reason.notna(), "case_id"])
inuni = set(cases.case_id) - excluded

# ------------------------------------------------------------------ reference data
ISO = set("""AD AE AF AG AI AL AM AO AQ AR AS AT AU AW AX AZ BA BB BD BE BF BG BH BI BJ BL BM BN BO BQ BR BS BT BV BW BY BZ
CA CC CD CF CG CH CI CK CL CM CN CO CR CU CV CW CX CY CZ DE DJ DK DM DO DZ EC EE EG EH ER ES ET FI FJ FK FM FO FR GA GB GD GE
GF GG GH GI GL GM GN GP GQ GR GS GT GU GW GY HK HM HN HR HT HU ID IE IL IM IN IO IQ IR IS IT JE JM JO JP KE KG KH KI KM KN KP
KR KW KY KZ LA LB LC LI LK LR LS LT LU LV LY MA MC MD ME MF MG MH MK ML MM MN MO MP MQ MR MS MT MU MV MW MX MY MZ NA NC NE NF
NG NI NL NO NP NR NU NZ OM PA PE PF PG PH PK PL PM PN PR PS PT PW PY QA RE RO RS RU RW SA SB SC SD SE SG SH SI SJ SK SL SM SN
SO SR SS ST SV SX SY SZ TC TD TF TG TH TJ TK TL TM TN TO TR TT TV TW TZ UA UG UM US UY UZ VA VC VE VG VI VN VU WF WS YE YT ZA
ZM ZW""".split())
SCOPE_AGG = {"EEA", "EU", "WW", "CS"}
tl = x["ref_ctry_timeline"].set_index("ctry_iso")

nl = pd.read_csv(NACE_FILE, dtype=str)
NACE_OK, DIV2SEC, sec = set(), {}, None
for c in nl.NACE2code:
    c = c.strip()
    if re.fullmatch(r"[A-U]", c): sec = c; continue
    d = c.replace(".", "")
    NACE_OK.add(sec + d)
    DIV2SEC[d[:2]] = sec

lists = x["lists"]
ALLOWED = {c: set(lists[c].dropna()) for c in lists.columns}
ALLOWED["yesno"] = {"0", "1"}
ALLOWED["decision_type"] = ALLOWED["decision_type"] | {"repeal"}  # ruling 2026-11-24 (add to lists sheet)
CAT = {  # sheet -> column -> list name
    "cases": {"case_status": {"closed", "ongoing"}, "detect_type": "detect_type", "coded": "yesno",
              "procedings_prec": "prec", "leniency_prec": "prec", "inspection_prec": "prec"},
    "decisions": {"decision_type": "decision_type", "procedure": "procedure"},
    "infringements": {"split_basis": "split_basis", "start_prec": "prec", "end_prec": "prec", "market_side": "market_side",
                      "end_type": "end_type", **{c: "yesno" for c in ["c_price", "c_quota", "c_allocation", "c_bid", "c_info", "c_tech", "c_product", "c_exclusion"]}},
    "nace": {"nace_role": "nace_role", "nace_source": "nace_source"},  # nace_conf / nace_main dropped (rules v2)
    "scope": {"scope_source": "scope_source"},
    "undertakings": {"leniency": "leniency"},
    "entities": {"entity_role": "entity_role", "addressee": "yesno", "participant_type": "participant_type",
                 "start_prec": "prec", "end_prec": "prec"},
}
REQUIRED = {
    "decisions": ["decision_id", "decision_seq", "decision_type", "decision_date", "legal_basis"],
    "infringements": ["legal_infr", "split_basis", "infr_start_date", "start_prec", "infr_end_date", "end_prec",
                      "product_verbatim", "product_ref", "conduct_text", "conduct_ref", "market_side", "c_price", "c_quota",
                      "c_allocation", "c_bid", "c_info", "c_tech", "c_product", "c_exclusion", "mkt_share_txt",
                      "end_type", "end_ref"],
    "nace": ["nace_code", "nace_role", "nace_source", "nace_ref"],
    "scope": ["ctry_iso", "scope_source", "scope_ref"],
    "undertakings": ["group_name", "leniency", "fine_eur", "fine_ref"],
    "entities": ["decision_id", "group_id", "firm", "ctry_iso", "entity_role", "addressee", "participant_type",
                 "start_date", "start_prec", "end_date", "end_prec", "entity_ref"],
    "cases": ["detect_type", "detect_ref", "coded", "coded_date"],
}
DATECOLS = {"cases": ["procedings_date", "leniency_date", "inspection_date", "coded_date"], "decisions": ["decision_date"],
            "infringements": ["infr_start_date", "infr_end_date"], "scope": ["scope_start", "scope_end"],
            "entities": ["start_date", "end_date"]}
IDPAT = {("cases", "case_id"): r"AT\.\d{5}", ("decisions", "decision_id"): r"AT\.\d{5}_d\d+",
         ("infringements", "infringement_id"): r"AT\.\d{5}_i\d+", ("undertakings", "group_id"): r"AT\.\d{5}_g\d+",
         ("entities", "entity_id"): r"E\d{4}", ("entities", "liable_via"): r"E\d{4}(;\s?E\d{4})*"}

case_of_inf = dict(zip(inf.infringement_id, inf.case_id))
def case_of(sheet, r):
    if "case_id" in r and not blank(r["case_id"]): return r["case_id"]
    return case_of_inf.get(r.get("infringement_id"))

# ------------------------------------------------------------------ 1 values
for s in SHEETS:
    d = x[s]
    for _, r in d.iterrows():
        cid = case_of(s, r)
        if s == "cases" and r.case_id in excluded:
            continue
        for col in REQUIRED.get(s, []):
            if s == "cases" and col == "detect_ref" and r.detect_type == "not_stated":
                continue
            if blank(r[col]):
                add("error", "required field empty", s, key(s, r), col, None, "")
        for col, lst in CAT.get(s, {}).items():
            v = r[col]
            if blank(v): continue
            allowed = lst if isinstance(lst, set) else ALLOWED[lst]
            if str(v).strip() not in allowed:
                add("error", "value not in list", s, key(s, r), col, v, "allowed: " + ", ".join(sorted(allowed)))
        for col in DATECOLS.get(s, []):
            v = r[col]
            if blank(v): continue
            t = pdate(v)
            if t == "BAD":
                add("error", "date does not parse", s, key(s, r), col, v, "")
            elif not re.search(r"\d{4}-\d{2}-\d{2} 00:00:00$", str(v)):
                add("check", "date stored as text", s, key(s, r), col, v, "cell is text, not an Excel date")
            elif t.hour or t.minute:
                add("error", "date has time part", s, key(s, r), col, v, "")
        for (ss, col), pat in IDPAT.items():
            if ss == s and not blank(r[col]) and not re.fullmatch(pat, str(r[col]).strip()):
                add("error", "id format", s, key(s, r), col, r[col], "expected " + pat)
        if s == "nace":
            for col in ["nace_code"]:
                v = r[col]
                if blank(v): continue
                v = str(v).strip()
                if v not in NACE_OK:
                    add("error", "invalid NACE Rev.2 code", s, key(s, r), col, v, "not in nace2_isic4 list (section letter + digits)")
                elif len(v) < 5:
                    add("info", "NACE coded above class level", s, key(s, r), col, v, "allowed only if the cartel covers the whole group/division")
    # duplicate keys
    k = d.apply(lambda r: key(s, r), axis=1)
    for kk in k[k.duplicated()].unique():
        add("error", "duplicate key", s, kk, "", None, "")

for _, r in inf.iterrows():
    v = r.nace_code_ec
    if blank(v) or r.case_id in excluded: continue
    for c in re.split(r"[,;]\s*", str(v)):
        if c.strip() and c.strip() not in NACE_OK:
            add("info", "nace_code_ec not a valid NACE Rev.2 code", "infringements", r.infringement_id, "nace_code_ec", c, "kept unchanged by rule; noted only")

for _, r in scope.iterrows():
    c = str(r.ctry_iso or "").strip()
    if c not in ISO and c not in SCOPE_AGG:
        add("error", "invalid country code", "scope", key("scope", r), "ctry_iso", c, "ISO 3166-1 alpha-2 or EEA/EU/WW/CS")
for _, r in ent.iterrows():
    c = str(r.ctry_iso or "").strip()
    if c and c not in ISO and c != "not_stated":
        add("error", "invalid country code", "entities", key("entities", r), "ctry_iso", c, "ISO alpha-2 or not_stated")

# date vs precision
def prec_ok(t, prec, side):
    if t is None or t == "BAD" or blank(prec): return True
    first_m, last_m = t.day == 1, t.is_month_end
    first_y, last_y = (t.month, t.day) == (1, 1), (t.month, t.day) == (12, 31)
    if prec == "month": return first_m if side == "start" else last_m
    if prec == "year": return first_y if side == "start" else last_y
    if prec == "approx": return (first_m if side == "start" else last_m)
    return True
for s, pairs in [("infringements", [("infr_start_date", "start_prec", "start"), ("infr_end_date", "end_prec", "end")]),
                 ("entities", [("start_date", "start_prec", "start"), ("end_date", "end_prec", "end")])]:
    for _, r in x[s].iterrows():
        for dc, pc, side in pairs:
            if not prec_ok(pdate(r[dc]), r[pc], side):
                add("error", "date not on precision boundary", s, key(s, r), dc, str(r[dc])[:10],
                    f"{pc}={r[pc]}: {side} must be first/last day of the month/year")

# ------------------------------------------------------------------ 2 money
def num(v):
    try: return float(str(v).replace(" ", "").replace(" ", ""))
    except Exception: return None
dec_fine = dec.groupby("case_id").fine_eur_v10.apply(lambda s: sum(num(v) or 0 for v in s))
und_fine = und.groupby("case_id").fine_eur.apply(lambda s: sum(num(v) or 0 for v in s))
for cid in sorted(inuni):
    a, b = dec_fine.get(cid, 0), und_fine.get(cid, 0)
    if abs(a - b) > 1:
        add("check", "group fines vs fine_eur_v10", "undertakings", cid, "fine_eur", f"{b:,.0f}",
            f"sum fine_eur_v10 over decisions {a:,.0f}; diff {b - a:,.0f} (ECU 1:1; reductions/annulments may explain)")
AMT = re.compile(r"(?<![\w(])(\d{1,3}(?:[  .,]\d{3})+|\d+)(?![\w)])")
for _, r in und.iterrows():
    fr, fe = r.fine_ref, num(r.fine_eur)
    if blank(fr): continue
    if fe is None:
        add("error", "fine_eur not numeric", "undertakings", r.group_id, "fine_eur", r.fine_eur, ""); continue
    if ":" not in fr or ", of which " in fr:  # "of which" lines: overlapping joint amounts (ruling 2026-11-26)
        continue
    body = fr.split(":", 1)[1].split(";")[0]
    terms = [t for t in body.split("+") if t.strip()]
    tot = 0
    for t in terms:
        t = re.sub(r"\b[id]\d+\b", " ", t)
        ns = AMT.findall(t)
        if ns: tot += float(re.sub(r"[  .,]", "", ns[-1]))
    if abs(tot - fe) > 1:
        add("error", "fine_ref terms do not sum to fine_eur", "undertakings", r.group_id, "fine_ref", fr, f"terms {tot:,.0f} vs fine_eur {fe:,.0f}")
for _, r in und.iterrows():
    if r.case_id in inuni and num(r.fine_eur) == 0 and r.leniency != "immunity" and not re.search(r"not (in|fined)", str(r.fine_ref or "")):
        add("check", "zero fine without 'not in' fine_ref", "undertakings", r.group_id, "fine_ref", r.fine_ref, "")

# ------------------------------------------------------------------ 3 dates
dec["_d"] = dec.decision_date.map(pdate)
first_dec = dec[dec.decision_type.isin(["prohibition", "re-adoption"])].groupby("case_id")._d.min()
dec_date = dict(zip(dec.decision_id, dec._d))
inf["_s"], inf["_e"] = inf.infr_start_date.map(pdate), inf.infr_end_date.map(pdate)
ent["_s"], ent["_e"] = ent.start_date.map(pdate), ent.end_date.map(pdate)
okd = lambda t: isinstance(t, pd.Timestamp)
for _, r in inf.iterrows():
    if okd(r._s) and okd(r._e) and r._s > r._e:
        add("error", "start after end", "infringements", r.infringement_id, "infr_end_date", str(r._e.date()), f"start {r._s.date()}")
    fd = first_dec.get(r.case_id)
    if okd(r._e) and okd(fd) and r._e > fd:
        add("error", "infringement ends after first decision", "infringements", r.infringement_id, "infr_end_date", str(r._e.date()), f"decision {fd.date()}")
    elif okd(r._e) and okd(fd) and r._e == fd:
        add("info", "infringement ends on decision date", "infringements", r.infringement_id, "infr_end_date", str(r._e.date()), "fine if the decision says the conduct ran until adoption (confirm in case review)")
for _, r in ent.iterrows():
    if okd(r._s) and okd(r._e) and r._s > r._e:
        add("error", "start after end", "entities", key("entities", r), "end_date", str(r._e.date()), f"start {r._s.date()}")
    dd = dec_date.get(r.decision_id)
    if okd(r._e) and okd(dd) and r._e > dd:
        add("error", "entity spell ends after its decision", "entities", key("entities", r), "end_date", str(r._e.date()), f"{r.decision_id} {dd.date()}")
    elif okd(r._e) and okd(dd) and r._e == dd:
        add("info", "entity spell ends on decision date", "entities", key("entities", r), "end_date", str(r._e.date()), f"{r.decision_id}: fine if the decision says so (confirm in case review)")
ent_live = ent[ent.firm_exclude.isna()]
infd = inf.set_index("infringement_id")
for iid, g in ent_live.groupby("infringement_id"):
    if iid not in infd.index:
        continue
    s0, e0 = infd.at[iid, "_s"], infd.at[iid, "_e"]
    gs = [t for t in g._s if okd(t)]; ge = [t for t in g._e if okd(t)]
    if okd(s0) and gs and min(gs) != s0:
        add("error", "infringement start != min entity start", "infringements", iid, "infr_start_date", str(s0.date()), f"min entity start {min(gs).date()}")
    if okd(e0) and ge and max(ge) != e0:
        add("error", "infringement end != max entity end", "infringements", iid, "infr_end_date", str(e0.date()), f"max entity end {max(ge).date()}")
    for _, r in g.iterrows():
        if (okd(r._s) and okd(s0) and r._s < s0) or (okd(r._e) and okd(e0) and r._e > e0):
            add("error", "entity spell outside infringement", "entities", key("entities", r), "start_date/end_date",
                f"{str(r.start_date)[:10]} to {str(r.end_date)[:10]}", f"infringement {str(s0)[:10]} to {str(e0)[:10]}")
for cid, g in inf.groupby("case_id"):
    try: li = sorted({int(v) for v in g.legal_infr if not blank(v)})
    except ValueError: li = None
    if li is not None and li != list(range(1, len(li) + 1)):
        add("error", "legal_infr not numbered 1..n", "infringements", cid, "legal_infr", li, "")
    sp = g.split_basis.fillna("")
    for l, gg in g.groupby("legal_infr"):
        if len(gg) > 1 and (gg.split_basis == "none").any():
            add("error", "split_basis none on a split legal infringement", "infringements", cid, "split_basis", f"legal_infr {l}", "")
        if len(gg) == 1 and gg.split_basis.iloc[0] not in ("none", None):
            add("check", "split_basis set but legal infringement has one row", "infringements", gg.infringement_id.iloc[0], "split_basis", gg.split_basis.iloc[0], "")

# ------------------------------------------------------------------ 4 scope
art53 = set(dec.loc[dec.legal_basis.fillna("").str.contains("53"), "case_id"])
EEA0, EU_END = pd.Timestamp("1994-01-01"), pd.Timestamp("1993-12-31")
for _, r in scope.iterrows():
    iid = r.infringement_id
    if iid not in infd.index: continue
    cid = infd.at[iid, "case_id"]; s0, e0 = infd.at[iid, "_s"], infd.at[iid, "_e"]
    ss, se = pdate(r.scope_start), pdate(r.scope_end)
    if okd(ss) and okd(s0) and ss == s0:
        add("error", "scope_start equals infringement start", "scope", key("scope", r), "scope_start", str(ss.date()), "fill only when different")
    if okd(se) and okd(e0) and se == e0:
        add("error", "scope_end equals infringement end", "scope", key("scope", r), "scope_end", str(se.date()), "fill only when different")
    if (okd(ss) and okd(s0) and ss < s0) or (okd(se) and okd(e0) and se > e0):
        add("error", "scope dates outside infringement", "scope", key("scope", r), "scope_start/end", f"{r.scope_start} {r.scope_end}", f"infr {s0} {e0}")
    es, ee = (ss if okd(ss) else s0), (se if okd(se) else e0)
    c = str(r.ctry_iso)
    if not (okd(es) and okd(ee)): continue
    if c == "EEA" and es < EEA0:
        add("error", "EEA scope before 1994-01-01", "scope", key("scope", r), "scope_start", str(es.date()), "EU part to 1993-12-31, EEA from 1994-01-01")
    if c == "EU" and cid in art53 and ee > EU_END and es < EEA0:
        add("check", "EU scope runs past 1993 in an Art. 53 case", "scope", key("scope", r), "scope_end", str(ee.date()), "expect EU to 1993-12-31 + EEA row from 1994-01-01")
    if c == "EU" and cid in art53 and es >= EEA0:
        add("check", "EU scope after 1994 in an Art. 53 case", "scope", key("scope", r), "ctry_iso", c, "expect EEA")
    if c in tl.index:
        eu, eea = tl.at[c, "eu_entry_year"], tl.at[c, "eea_entry_year"]
        yrs = [int(float(y)) for y in ([eu] + ([eea] if cid in art53 else [])) if not blank(y)]
        if yrs:
            entry = pd.Timestamp(f"{min(yrs)}-01-01") if not (c == "LI") else pd.Timestamp("1995-05-01")
            if es < entry and c not in ("GB",):
                add("check", "country row before accession", "scope", key("scope", r), "scope_start", str(es.date()),
                    f"{c} entry {entry.date()} ({'EEA/EU' if cid in art53 else 'EU only: no Art. 53'}); fill scope_start or check")
        if c == "GB" and ee > pd.Timestamp("2020-12-31"):
            add("check", "GB row after 2020", "scope", key("scope", r), "scope_end", str(ee.date()), "")

for iid in inf.infringement_id:
    if case_of_inf[iid] in inuni:
        if iid not in set(scope.infringement_id): add("error", "infringement without scope rows", "infringements", iid, "", None, "")
        n = nace[nace.infringement_id == iid]
        if n.empty: add("error", "infringement without nace rows", "infringements", iid, "", None, "")
        else:
            if not (n.nace_role == "restricted").any(): add("error", "no restricted nace code", "nace", iid, "nace_role", None, "")
            if (n.nace_role == "restricted").sum() > 1: add("info", "several restricted nace codes", "nace", iid, "nace_code", ", ".join(n[n.nace_role == "restricted"].nace_code), "rules v2: only for distinct products")
            mk = inf.loc[inf.infringement_id == iid, "market_side"]
            if (n.nace_role == "participant").any() and not mk.isin(["buy", "both"]).any():
                add("error", "participant nace code without a buyer market", "nace", iid, "nace_role", None, "rules v2")
        if iid not in set(ent.infringement_id): add("error", "infringement without entities", "infringements", iid, "", None, "")

# rules of 2026-11-30: every infringement has a conduct tag; cases dates carry a precision
FL = ["c_price", "c_quota", "c_allocation", "c_bid", "c_info", "c_tech", "c_product", "c_exclusion"]
for _, r in inf.iterrows():
    if r.case_id in inuni and not any(str(r[c]) == "1" for c in FL):
        add("error", "infringement without conduct tag", "infringements", r.infringement_id, "c_*", None, "at least one tag (rule 2026-11-30)")
if "leniency_prec" in cases.columns:
    for _, r in cases.iterrows():
        if r.case_id in excluded: continue
        for col in ["procedings", "leniency", "inspection"]:
            if not blank(r[f"{col}_date"]) and blank(r[f"{col}_prec"]):
                add("error", "date without precision", "cases", r.case_id, f"{col}_prec", None, "")
            if blank(r[f"{col}_date"]) and not blank(r[f"{col}_prec"]):
                add("error", "precision without date", "cases", r.case_id, f"{col}_prec", r[f"{col}_prec"], "")

# nace_source vs nace_code_ec
ec_codes = {r.infringement_id: {c.strip() for c in re.split(r"[,;]", str(r.nace_code_ec or "")) if c.strip()} for _, r in inf.iterrows()}
for _, r in nace.iterrows():
    is_ec = str(r.nace_code).strip() in ec_codes.get(r.infringement_id, set())
    src = r.nace_source
    if is_ec and src == "decision":
        add("error", "nace_source should be EC value", "nace", key("nace", r), "nace_source", src, f"code equals nace_code_ec {sorted(ec_codes[r.infringement_id])}")
    if not is_ec and src in ("ec_db", "ec"):
        add("error", "nace_source should be decision", "nace", key("nace", r), "nace_source", src, f"nace_code_ec = {sorted(ec_codes.get(r.infringement_id, []))}")
    if not blank(r.nace_code) and str(r.nace_code)[1:3] in DIV2SEC and DIV2SEC[str(r.nace_code)[1:3]] != str(r.nace_code)[0]:
        add("error", "NACE section letter does not match division", "nace", key("nace", r), "nace_code", r.nace_code, "")
for iid, codes in ec_codes.items():
    if case_of_inf[iid] in inuni:
        have = set(nace.loc[nace.infringement_id == iid, "nace_code"])
        miss = codes - have
        if miss: add("info", "EC code not kept in nace rows", "nace", iid, "nace_code", ", ".join(sorted(miss)), "fine if the decision does not support it; nace_ref should show the check")

# ------------------------------------------------------------------ 5 groups / entities
grp_case = dict(zip(und.group_id, und.case_id))
for cid, g in und.groupby("case_id"):
    ns = sorted(int(v.split("_g")[1]) for v in g.group_id if re.fullmatch(r"AT\.\d{5}_g\d+", v))
    if ns != list(range(1, len(ns) + 1)):
        add("error", "group numbering gap", "undertakings", cid, "group_id", ns, "g1..gN without gaps")
    if cid in excluded: add("error", "excluded case has rows", "undertakings", cid, "", None, "")
ent_groups = set(ent.group_id)
for _, r in und.iterrows():
    if r.group_id not in ent_groups: add("error", "group without entities", "undertakings", r.group_id, "", None, "")
    if not r.group_id.startswith(r.case_id + "_"): add("error", "group_id does not match case_id", "undertakings", r.group_id, "case_id", r.case_id, "")
dec_ids = set(dec.decision_id)
addr = ent[ent.addressee == "1"]
for _, r in und.iterrows():
    if (num(r.fine_eur) or 0) > 0 and addr[addr.group_id == r.group_id].empty:
        add("error", "fined group without addressee", "undertakings", r.group_id, "", None, "")
for _, r in ent.iterrows():
    k = key("entities", r)
    if r.group_id not in grp_case: add("error", "orphan group_id", "entities", k, "group_id", r.group_id, "")
    elif grp_case[r.group_id] != r.case_id: add("error", "group belongs to another case", "entities", k, "group_id", r.group_id, "")
    if r.decision_id not in dec_ids: add("error", "decision_id not in decisions", "entities", k, "decision_id", r.decision_id, "")
    elif not r.decision_id.startswith(r.case_id): add("error", "decision of another case", "entities", k, "decision_id", r.decision_id, "")
    if r.infringement_id not in case_of_inf: add("error", "infringement_id not in infringements", "entities", k, "infringement_id", r.infringement_id, "")
    elif case_of_inf[r.infringement_id] != r.case_id: add("error", "infringement of another case", "entities", k, "infringement_id", r.infringement_id, "")
    if r.addressee == "1" and not blank(r.liable_via): add("error", "liable_via on an addressee", "entities", k, "liable_via", r.liable_via, "")
    if r.addressee == "0":
        if blank(r.liable_via):
            add("check" if r.entity_role in ("parent", "not_stated") else "error", "addressee 0 without liable_via", "entities", k, "liable_via", None, f"role {r.entity_role}")
        else:
            for t in re.split(r";\s*", r.liable_via):
                tgt = addr[(addr.entity_id == t) & (addr.case_id == r.case_id)]
                if tgt.empty: add("error", "liable_via target is not an addressee of the case", "entities", k, "liable_via", t, "")
                elif tgt[(tgt.group_id == r.group_id) & (tgt.infringement_id == r.infringement_id)].empty:
                    add("check", "liable_via target in another group/infringement", "entities", k, "liable_via", t, "S6")
    if r.entity_role == "successor" and r.addressee == "0":
        add("check", "successor role on a non-addressee", "entities", k, "entity_role", r.entity_role, "")
# S6: successor with own direct/parent rows; overlapping spells
for (eid, gid, iid), g in ent.groupby(["entity_id", "group_id", "infringement_id"]):
    roles = set(g.entity_role)
    if "successor" in roles and roles & {"direct", "parent"}:
        add("info", "successor row next to own direct/parent row", "entities", f"{eid} | {iid} | {gid}", "entity_role", sorted(roles), "allowed in other periods (R4); overlaps are checked separately")
    g = g.sort_values("_s")
    sp = [(a, b) for a, b in zip(g._s, g._e) if okd(a) and okd(b)]
    for (a1, b1), (a2, b2) in zip(sp, sp[1:]):
        if a2 <= b1: add("error", "overlapping spells", "entities", f"{eid} | {iid} | {gid}", "start_date", f"{a2.date()} <= {b1.date()}", "S6")
# successor rows need a predecessor pointing to them or a note
for _, r in ent[ent.entity_role == "successor"].iterrows():
    pts = ent[(ent.case_id == r.case_id) & ent.liable_via.fillna("").str.contains(r.entity_id)]
    if pts.empty and blank(r.entity_notes):
        add("check", "successor without predecessor row or note", "entities", key("entities", r), "entity_role", "successor", "S6")
# name consistency per entity_id
def nn(s): return re.sub(r"\s+", " ", str(s or "")).strip()
for eid, g in ent.groupby("entity_id"):
    ff = {nn(v) for v in g.firm_former}
    if len(ff) > 1: add("info", "firm_former differs across cases", "entities", eid, "firm_former", " || ".join(sorted(ff)), "allowed: firm_former is per decision (ruling 2026-11-24)")
    names = {nn(v) for v in g.firm}
    former = set()
    for v in g.firm_former:
        former |= {nn(p) for p in re.split(r";\s*", str(v or "")) if p.strip()}
    if len(names) > 1:
        current = names - former
        if len(current) > 1 and len({re.sub(r"[^a-z0-9]", "", n.lower()) for n in current}) == 1:
            add("info", "same entity_id, names differ only in case/punctuation", "entities", eid, "firm", " || ".join(sorted(names)), "each case keeps the addressee-article spelling")
        elif len(current) > 1:
            add("check", "same entity_id with different firm names", "entities", eid, "firm", " || ".join(sorted(names)), "names not covered by firm_former")
    cs = {v for v in g.ctry_iso if not blank(v)}
    if len(cs) > 1: add("info", "same entity_id with different ctry_iso", "entities", eid, "ctry_iso", sorted(cs), "allowed: ctry_iso per decision (ruling 2026-11-26)")
# similar names, different ids
LF = r"\b(s\.?a\.?s?|s\.?p\.?a\.?|s\.?r\.?l\.?|gmbh( & co\.? kg)?|ag|kg|nv|n\.v\.|bv|b\.v\.|ltd\.?|limited|plc|inc\.?|corp(oration)?\.?|co\.?|ab|oyj?|a/s|as|sa|se|llc|l\.l\.c\.|holdings?|group|company|k\.k\.|kabushiki kaisha|s\.l\.|sl|spa|srl|in liquidazione|in liquidation)\b"
def norm(s):
    s = str(s).lower().replace("&", " and ")
    s = re.sub(LF, " ", s); s = re.sub(r"[^a-z0-9à-ÿ]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()
first = ent.drop_duplicates("entity_id")[["entity_id", "firm", "ctry_iso"]].copy()
first["n"] = first.firm.map(norm)
idx = defaultdict(list)
for _, r in first.iterrows(): idx[r.n[:5]].append(r)
seen = set()
for _, r in first.iterrows():
    for o in idx[r.n[:5]]:
        if o.entity_id <= r.entity_id or (r.entity_id, o.entity_id) in seen: continue
        seen.add((r.entity_id, o.entity_id))
        same = r.n == o.n
        ratio = difflib.SequenceMatcher(None, r.n, o.n).ratio()
        if same or (ratio >= 0.9 and r.ctry_iso == o.ctry_iso):
            add("check" if same else "info", "similar names, different entity_id", "entities", f"{r.entity_id} / {o.entity_id}", "firm",
                f"{r.firm} ({r.ctry_iso}) / {o.firm} ({o.ctry_iso})", "same legal person? lowest ID survives" + ("" if same else f"; ratio {ratio:.2f}"))
# ctry_iso vs address
CNAME = {"germany": "DE", "deutschland": "DE", "france": "FR", "italy": "IT", "italia": "IT", "spain": "ES", "españa": "ES", "netherlands": "NL",
         "the netherlands": "NL", "belgium": "BE", "belgique": "BE", "luxembourg": "LU", "austria": "AT", "österreich": "AT", "sweden": "SE", "finland": "FI",
         "denmark": "DK", "ireland": "IE", "united kingdom": "GB", "uk": "GB", "england": "GB", "scotland": "GB", "portugal": "PT", "greece": "GR",
         "switzerland": "CH", "suisse": "CH", "schweiz": "CH", "norway": "NO", "japan": "JP", "usa": "US", "united states": "US", "united states of america": "US",
         "u.s.a.": "US", "korea": "KR", "south korea": "KR", "republic of korea": "KR", "taiwan": "TW", "china": "CN", "hong kong": "HK", "singapore": "SG",
         "poland": "PL", "czech republic": "CZ", "hungary": "HU", "slovakia": "SK", "slovenia": "SI", "croatia": "HR", "romania": "RO", "bulgaria": "BG",
         "canada": "CA", "australia": "AU", "india": "IN", "brazil": "BR", "chile": "CL", "israel": "IL", "turkey": "TR", "malaysia": "MY",
         "thailand": "TH", "south africa": "ZA", "mexico": "MX", "liechtenstein": "LI", "cyprus": "CY", "malta": "MT", "estonia": "EE", "latvia": "LV",
         "lithuania": "LT", "iceland": "IS", "jersey": "JE", "guernsey": "GG", "bermuda": "BM", "cayman islands": "KY", "netherlands antilles": "AN",
         "russia": "RU", "russian federation": "RU", "indonesia": "ID", "philippines": "PH", "new zealand": "NZ", "argentina": "AR", "monaco": "MC"}
PFX = {"D": "DE", "F": "FR", "I": "IT", "E": "ES", "B": "BE", "NL": "NL", "L": "LU", "A": "AT", "S": "SE", "SF": "FI", "FIN": "FI", "FI": "FI",
       "DK": "DK", "P": "PT", "GR": "GR", "CH": "CH", "N": "NO", "IRL": "IE", "UK": "GB", "GB": "GB", "PL": "PL", "CZ": "CZ", "H": "HU", "SK": "SK"}
for _, r in ent.iterrows():
    a = str(r.address or "").strip()
    if not a: continue
    last = re.sub(r"[.\s]+$", "", a.split(",")[-1]).strip().lower()
    hit = CNAME.get(last)
    if not hit:
        m = re.search(r"\b([A-Z]{1,3})-\s?\d{3,5}\b", a)
        hit = PFX.get(m.group(1)) if m else None
    if hit and hit != r.ctry_iso and not re.search(r"\bc/o\b|care of", a, re.I):
        add("info", "ctry_iso differs from address country", "entities", key("entities", r), "ctry_iso", r.ctry_iso, f"address suggests {hit}: {a[-60:]}")
    if re.search(r"\bc/o\b|care of", a, re.I):
        add("info", "address via c/o", "entities", key("entities", r), "address", a, "ctry_iso must be the registered country")

# ------------------------------------------------------------------ 6 cross-field
und_len = und.groupby("case_id").leniency.apply(set)
for _, r in cases.iterrows():
    if r.case_id in excluded: continue
    L = und_len.get(r.case_id, set())
    if r.detect_type == "immunity" and "immunity" not in L:
        add("check", "detect_type immunity but no group with leniency immunity", "cases", r.case_id, "detect_type", r.detect_type, f"group leniency: {sorted(L)}")
    if r.detect_type != "immunity" and "immunity" in L:
        add("info", "a group has immunity but detect_type is not immunity", "cases", r.case_id, "detect_type", r.detect_type, "fine if immunity came after the inspection")
    if r.detect_type == "immunity" and blank(r.leniency_date):
        add("check", "detect_type immunity without leniency_date", "cases", r.case_id, "leniency_date", None, "")
    ld, idt = pdate(r.leniency_date), pdate(r.inspection_date)
    if okd(ld) and okd(idt) and r.detect_type == "immunity" and ld > idt:
        add("error", "detect_type immunity but application after inspection", "cases", r.case_id, "detect_type", r.detect_type, f"leniency {ld.date()} inspection {idt.date()}")
cas = cases.set_index("case_id")
for _, r in inf.iterrows():
    if r.case_id in excluded or not okd(r._e): continue
    ld, idt = pdate(cas.at[r.case_id, "leniency_date"]), pdate(cas.at[r.case_id, "inspection_date"])
    inv = min([t for t in (ld, idt) if okd(t)], default=None)
    k = r.infringement_id; e = r._e
    if r.end_type == "leniency":
        if not okd(ld): add("check", "end_type leniency without leniency_date", "infringements", k, "end_type", r.end_type, "")
        elif abs((e - ld).days) > 31: add("check", "end_type leniency: end far from leniency_date", "infringements", k, "infr_end_date", str(e.date()), f"leniency_date {ld.date()}")
    if r.end_type == "inspection":
        if not okd(idt): add("check", "end_type inspection without inspection_date", "infringements", k, "end_type", r.end_type, "")
        elif e < idt - pd.Timedelta(days=31) or e > idt + pd.Timedelta(days=366):
            add("check", "end_type inspection: end far from inspection_date", "infringements", k, "infr_end_date", str(e.date()), f"inspection_date {idt.date()}")
    if r.end_type == "before_ec" and inv is not None and e >= inv:
        add("error", "end_type before_ec but end after first EC involvement", "infringements", k, "end_type", r.end_type, f"end {e.date()} first involvement {inv.date()}")
    if r.end_type == "unclear" and inv is not None and e < inv - pd.Timedelta(days=31):
        add("check", "end_type unclear although end precedes EC involvement", "infringements", k, "end_type", r.end_type, f"end {e.date()} first involvement {inv.date()}: before_ec?")

# ------------------------------------------------------------------ 7 text hygiene
MOJI = re.compile(r"�|Ã|Â|â€|Ð|Å¡|Å¾|Ä[\x80-\xbf]|_x000D_|\w\?\w")
for s in SHEETS:
    for _, r in x[s].iterrows():
        for col in x[s].columns:
            if col.startswith("_"): continue
            v = r[col]
            if blank(v) or not isinstance(v, str): continue
            k = key(s, r)
            if MOJI.search(v): add("error", "encoding damage", s, k, col, v, "mojibake / replacement character")
            if "±" in v: add("check", "± in cell", s, k, col, v, "legit ± or damaged character?")
            if v != v.strip(): add("error", "leading/trailing space", s, k, col, v, "")
            if "\n" in v or "\r" in v: add("error", "line break in cell", s, k, col, v, "")
            if "  " in v: add("error", "double space", s, k, col, v, "")
            if v.count('"') % 2 or v.count("“") != v.count("”") or re.match(r"^[\"'“‘]|[\"'”’]$", v):
                add("check", "stray quote", s, k, col, v, "")
# notes rule (rules v2: fixed clauses)
D_ = r"\d{4}(-\d{2}){0,2}"
CLAUSES = {
    "notes": [r"^leniency_date redacted", r"^leniency_date not stated", r"^leniency applications not stated", r"^source: ", r"^coded from (OJ summary|press releases)",
              r"^conflicting \w+: ", r"^other: "],
    "decision_note": [r"^annulled for ", r"^fine changed for ", r"^amended by (d\d+|C\(\d{4}\) ?\d+) ", r"^replaced by d\d+ ", r"^repeal for ", r"^partial closure for "],
    "inf_notes": [r"^conduct in recitals only: ", r"^liability limited: ", r"^parts: ", r"^time-barred: ", r"^scope conflict: ", r"^other: "],
    "entity_notes": [r"^renamed ", r"^absorbed by ", r"^absorbed ", r"^merged into ", r"^demerged into ", r"^business transferred to ", r"^business taken over from ",
                     r"^parent of ", r"^jointly owned by ", r"^liquidated", r"^predecessor not named", r"^liable only for ", r"^source: "],
}
for s, col in [("cases", "notes"), ("decisions", "decision_note"), ("infringements", "notes"), ("scope", "product_note"), ("entities", "entity_notes")]:
    for _, r in x[s].iterrows():
        v = r[col]
        if blank(v): continue
        k = key(s, r)
        if re.search(r"(^|;\s*)check:", v) and case_of(s, r) in inuni: add("error", "open 'check:' note in coded case", s, k, col, v, "")
        if re.search(r"\bE\d{4}\b", v): add("check", "note refers to entity_id", s, k, col, v, "firms by name")
        if v.rstrip().endswith("."): add("info", "note ends with full stop", s, k, col, v, "")
        if re.match(r"^[A-Z][a-z]", v) and not re.match(r"^[A-Z][a-z]+ [A-Z]", v): add("info", "note starts upper-case", s, k, col, v, "may be a firm name")
        if col == "product_note": continue
        for cl_ in [c.strip() for c in re.split(r";\s+(?![^()]*\))", v) if c.strip()]:
            if not any(re.match(p, cl_) for p in CLAUSES[col if s != "infringements" else "inf_notes"]):
                add("error", "note clause not in rules v2", s, k, col, cl_[:200], "fixed clauses only (docs/review_plan.md, Rules v2)")

# rules v2 ref formats
for _, r in und.iterrows():
    fr = r.fine_ref
    if blank(fr): continue
    for c in [c.strip() for c in str(fr).split("; ")[1:]]:
        if not re.search(r"\b(GC|CJ)\b|[TC]-\d+/\d+", c) or re.search(r"leniency|reduction|immunity|%", c, re.I):
            add("error", "fine_ref clause not allowed (rules v2)", "undertakings", r.group_id, "fine_ref", c[:200], "Art. 2 points and parts only; court clause only if sourced")
for _, r in ent.iterrows():
    er = r.entity_ref
    if blank(er) or r.case_id in excluded: continue
    if r.addressee == "1" and r.entity_role in ("direct", "parent") and re.search(r"\b(rec|fn)\.", str(er)):
        add("error", "entity_ref has recitals on an addressee direct/parent row (rules v2)", "entities", key("entities", r), "entity_ref", er, "Art. 1 point only")

# ------------------------------------------------------------------ 8 decision texts, verbatim, refs
txt = {}  # case -> {file: text}
for f in glob.glob(os.path.join(TXT, "*", "*.raw.txt")):
    c = os.path.basename(os.path.dirname(f))
    txt.setdefault(c, {})[os.path.basename(f)[:-8]] = open(f, encoding="utf-8", errors="replace").read()
def ntext(s):
    s = s.replace("ﬁ", "fi").replace("ﬂ", "fl").lower()
    return re.sub(r"[^0-9a-zà-ÿ]+", "", s)
for _, r in cases.iterrows():  # a case kept as "duplicate of AT.x" holds a decision of AT.x (e.g. AT.39234 = AT.35814_d2)
    m_ = re.match(r"duplicate of (AT\.\d{5})", str(r.exclude_reason or ""))
    if m_ and r.case_id in txt: txt.setdefault(m_.group(1), {}).update({f"{r.case_id}/{f}": t for f, t in txt[r.case_id].items()})
ntxt = {c: {f: ntext(t) for f, t in d.items()} for c, d in txt.items()}
scanned = {c: [f for f, t in d.items() if len(t.strip()) < 100] for c, d in txt.items()}

MONTHS = "january february march april may june july august september october november december".split()
def date_forms(t):
    return [f"{t.day}.{t.month}.{t.year}", f"{t.day:02d}.{t.month:02d}.{t.year}", f"{t.day} {MONTHS[t.month-1]} {t.year}", f"{t.day}/{t.month}/{t.year}"]
dmap = []
def strong(t, s):
    w = re.sub(r"\s+", " ", s[:3000] + " " + s[-6000:]).lower()
    return any(re.search(r"(brussels,|commission decision of|done at brussels,)\s*" + re.escape(df), w) for df in date_forms(t))
taken = set()
rows = []
for _, r in dec.iterrows():  # pass 1: the decision's own date in its heading or signature
    files = txt.get(r.case_id, {}); t = r._d
    c = [f for f, s in files.items() if okd(t) and len(s) >= 2000 and strong(t, s)]
    c = sorted(c, key=lambda f: -len(files[f]))
    rows.append([r, c[:1], "own date in heading/signature" if c else None])
    taken |= {(r.case_id, f) for f in c[:1]}
for row in rows:  # pass 2: unassigned files containing the date, else the only remaining full text
    r, c, how = row
    if c: continue
    files = txt.get(r.case_id, {}); t = r._d
    free = [f for f in files if (r.case_id, f) not in taken and len(files[f]) >= 2000]
    hit = [f for f in free if okd(t) and any(df in re.sub(r"\s+", " ", files[f]).lower() for df in date_forms(t))]
    big = [f for f in free if len(files[f]) > 20000]
    if hit: row[1], row[2] = sorted(hit, key=lambda f: -len(files[f]))[:1], "date in text"
    elif len(big) == 1: row[1], row[2] = big, "only remaining full text"
    else: row[2] = "unmapped"
    taken |= {(r.case_id, f) for f in row[1]}
for r, c, how in rows:
    files = txt.get(r.case_id, {})
    dmap.append(dict(decision_id=r.decision_id, case_id=r.case_id, decision_date=str(r._d)[:10], decision_type=r.decision_type,
                     file=c[0] if c else None, how=how, chars=len(files[c[0]]) if c else 0))
dmap = pd.DataFrame(dmap)
d2file = {(r.case_id, r.decision_id.split("_")[-1]): r.file for _, r in dmap.iterrows() if r.file}

def chain(t):
    """Recital numbers in reading order: accept n when it is the next expected number (tolerating up to 3 missed)."""
    pos, exp = {}, 1
    for m in re.finditer(r"(?m)^\s*\(?(\d{1,4})[\).]?\s", t):
        n = int(m.group(1))
        if exp <= n <= exp + 6:
            pos[n] = m.start(); exp = n + 1
    return pos
CH = {(c, f): chain(t) for c, d in txt.items() for f, t in d.items()}
LS = {(c, f): {int(m.group(1)) for m in re.finditer(r"(?m)^\s*\(?(\d{1,4})[\).]?\s", t)} for c, d in txt.items() for f, t in d.items()}
def rec_exists(cid, f, n):
    p = CH.get((cid, f), {})
    return (bool(p) and n <= max(p)) or n in LS.get((cid, f), set())
def duration_recs(cid, f):
    t, p = txt[cid][f], CH.get((cid, f), {})
    if not p: return set()
    start = p.get(1, 0)
    out = set()
    for m in re.finditer(r"(?im)^[^\n]{0,30}\bduration\b[^\n]{0,50}$", t):
        if m.start() < start: continue
        after = sorted((pp, n) for n, pp in p.items() if pp > m.end())[:12]
        out |= {n for _, n in after}
    return out

for _, r in inf.iterrows():
    cid = r.case_id
    if cid in excluded: continue
    nt = ntxt.get(cid, {})
    if not nt:
        continue
    alltxt = "".join(nt.values())
    for col in ["product_verbatim", "conduct_text", "mkt_share_txt"]:
        v = r[col]
        if blank(v) or v == "not_stated": continue
        for part in re.split(r"\s*\[…\]\s*|\s*\[\.\.\.\]\s*", v):
            p = ntext(part)
            if len(p) < 8 or p in alltxt: continue
            chunks = [p[i:i + 30] for i in range(0, max(len(p) - 29, 1), 30)]
            share = sum(ch in alltxt for ch in chunks) / len(chunks)
            sev = "check" if share >= 0.6 else "error"
            if scanned.get(cid) and share < 0.6: sev = "check"
            add(sev, "verbatim text not found in decision", "infringements", r.infringement_id, col, part,
                f"{share:.0%} of 30-char chunks found" + (" (scanned PDF in folder)" if scanned.get(cid) else ""))

REFCOLS = {"cases": ["detect_ref"], "infringements": ["product_ref", "conduct_ref", "mkt_ref", "end_ref"], "nace": ["nace_ref"],
           "scope": ["scope_ref"], "entities": ["entity_ref"], "undertakings": ["fine_ref"]}
ART = r"\d+[a-z]?(\.\d+)?(\s?\([0-9a-z]+\))*"
TOK = re.compile(rf"^(Art\. {ART}(-({ART}|\([0-9a-z]+\)))?|{ART}(-\([0-9a-z]+\))?|rec\. \d+(\(\d+\))?(-\d+)?|\d+(\(\d+\))?(-\d+)?|fn\. \d+(-\d+)?|sum\. \d+(\([0-9a-z]+\))?(-(\d+|\([0-9a-z]+\)))?|PR IP/\d+/\d+|\([0-9a-z]+\)(-\([0-9a-z]+\))?)$")
NONSTD = re.compile(r"para\.|pt\.|indent|section|Annex|rec\. \d+[.(]|/|point|p\. ")
for s, cols in REFCOLS.items():
    for _, r in x[s].iterrows():
        cid = case_of(s, r)
        if cid in excluded: continue
        for col in cols:
            v = r[col]
            if blank(v): continue
            k = key(s, r)
            body = re.sub(r"\s\((?!d\d)[^()]*[A-Za-z]{3,}[^()]*\)", "", v)  # free-text comments in brackets
            if col == "fine_ref":
                body = body.split(":")[0]
                body = re.sub(r"^not (in|fined)\s*", "", body)
                body = re.sub(r"\s?\((d\d+ )", lambda m: "; " + m.group(1), body).strip()
                body = re.sub(r"\)\s*$", "", body) if body.count(")") > body.count("(") else body
            prev_kind = None
            end_recs, end_checked = [], False
            for part in re.split(r";\s*", body):
                part = part.strip()
                if not part: continue
                if part.startswith("(") and part.endswith(")"): part = part[1:-1]
                m = re.match(r"^(d\d+)\s+(.*)$", part)
                if not m:
                    if col == "fine_ref": continue  # explanation clause after "; " (codebook fine_ref)
                    add("check", "ref format", s, k, col, v, f"part '{part}' does not start with dN"); continue
                dn, rest = m.group(1), m.group(2)
                if (cid, dn) not in {(c, d.split("_")[-1]) for c, d in zip(dec.case_id, dec.decision_id)} and not rest.startswith("PR"):
                    add("error", "ref cites a decision not in decisions", s, k, col, v, dn)
                f = d2file.get((cid, dn))
                kind = None
                for tok in [t.strip() for t in rest.split(",") if t.strip()]:
                    if not TOK.match(tok):
                        if NONSTD.search(tok):
                            add("check", "ref uses non-codebook unit", s, k, col, v, f"'{tok}' (codebook units: Art. / rec. / fn. / sum. / PR)")
                        else:
                            add("check", "ref format", s, k, col, v, f"token '{tok}'")
                        kind = None; continue
                    if tok.startswith("rec."): kind = "rec"
                    elif tok[0].isalpha() or tok.startswith("("): kind = "other"
                    if (tok.startswith("rec.") or (re.match(r"^\d", tok) and kind == "rec")) and f and len(txt[cid][f]) > 2000:
                        nums = [int(n) for n in re.findall(r"\d+", re.sub(r"\(\d+\)", "", tok))]
                        if len(nums) == 2 and nums[1] - nums[0] > 8:
                            add("info", "wide recital range", s, k, col, v, f"rec. {nums[0]}-{nums[1]}: padded?")
                        for n in nums:
                            if not rec_exists(cid, f, n): add("check", "cited recital beyond last recital found", s, k, col, v, f"{dn} rec. {n}; last found {max(CH[(cid, f)], default=0)} ({f})")
                if col == "end_ref" and dn and f and len(txt[cid][f]) > 2000:
                    recs = [int(n) for n in re.findall(r"(?:rec\. |sum\. |, )(\d+)", rest)]
                    D = duration_recs(cid, f)
                    if D and recs and not any(n in D for n in recs):
                        add("check", "end_ref outside duration section", s, k, col, v, f"duration-section recitals ~{min(D)}-{max(D)} (heuristic)")
                    end_recs += recs; end_checked = True
            if col == "end_ref" and end_checked and not end_recs:
                add("check", "end_ref cites no recital", s, k, col, v, "end_ref should come from the duration paragraph")

# firm_former per decision (ruling 2026-11-24): every earlier name must be stated in the case's own decision text(s)
LFN = re.compile(r"\b(s\.?p\.?a\.?|s\.?r\.?l\.?|s\.?a\.?s?|gmbh|ag|kg|n\.?v\.?|b\.?v\.?|ltd\.?|limited|plc|inc\.?|corp(oration)?\.?|co\.?|ab|oyj?|a/s|sa|se|llc|s\.?l\.?|k\.?k\.?)\b", re.I)
for _, r in ent.iterrows():
    if blank(r.firm_former) or r.case_id in excluded: continue
    alltxt = "".join(ntxt.get(r.case_id, {}).values())
    if not alltxt: continue
    for nm in [x.strip() for x in str(r.firm_former).split(";") if x.strip()]:
        full, core = ntext(nm), ntext(LFN.sub(" ", nm))
        if full in alltxt: continue
        sev = "check" if len(core) >= 4 and core in alltxt else "error"
        add(sev, "firm_former name not in this case's decision", "entities", key("entities", r), "firm_former", nm,
            "found without legal form" if sev == "check" else "not found in the case texts: per-decision rule")

# ------------------------------------------------------------------ 9 coverage
for _, r in cases.iterrows():
    cid = r.case_id
    has = {s: (x[s].case_id == cid).any() for s in ["decisions", "infringements", "undertakings", "entities"]}
    if cid in excluded:
        if any(has.values()): add("error", "excluded case has rows in other sheets", "cases", cid, "", None, str(has))
        if r.exclude_reason == "duplicate": add("error", "duplicate without target case", "cases", cid, "exclude_reason", r.exclude_reason, "use 'duplicate of AT.xxxxx'")
        if r.exclude_reason not in {"ongoing", "no infringement found", "financial sector", "Art. 102 only", "complaint rejected", "procedural infringement"} and not str(r.exclude_reason).startswith("duplicate of AT."):
            add("check", "exclude_reason not in list", "cases", cid, "exclude_reason", r.exclude_reason, "")
        if r.exclude_reason == "ongoing" and r.case_status != "ongoing": add("error", "exclude ongoing but status closed", "cases", cid, "case_status", r.case_status, "")
        continue
    if not all(has.values()): add("error", "case in universe not fully coded", "cases", cid, "", None, str(has))
    if r.coded != "1": add("error", "case in universe without coded = 1", "cases", cid, "coded", r.coded, "")
    if r.case_status == "ongoing": add("error", "ongoing case in universe", "cases", cid, "case_status", r.case_status, "")
    if not os.path.isdir(os.path.join(PDF, cid)): add("error", "no decision folder", "cases", cid, "", None, "")
    elif not txt.get(cid): add("error", "no PDF in folder", "cases", cid, "", None, "")
    if scanned.get(cid): add("check", "scanned PDF (no text layer): OCR needed", "cases", cid, "", "; ".join(scanned[cid]), "tesseract not installed")
for _, r in dmap.iterrows():
    if r.case_id in inuni and not r.file:
        add("info", "decision not mapped to a PDF", "decisions", r.decision_id, "", None, "recital checks skipped for this decision")
# duplicate PDFs / decisions across folders
h = defaultdict(list)
for f in glob.glob(os.path.join(PDF, "*", "*.pdf")):
    h[hashlib.md5(open(f, "rb").read()).hexdigest()].append(os.path.relpath(f, PDF))
for v in h.values():
    if len(v) > 1: add("check", "identical PDF in several places", "cases", " / ".join(v), "", None, "")
th = defaultdict(list)
for c, d in ntxt.items():
    for f, t in d.items():
        if len(t) > 5000: th[hashlib.md5(t[:20000].encode()).hexdigest()].append(f"{c}/{f}")
for v in th.values():
    if len(v) > 1 and len({p.split('/')[0] for p in v}) > 1: add("check", "same decision text in several folders", "cases", " / ".join(v), "", None, "")
for _, r in cases.iterrows():
    for c in re.findall(r"AT\.\d{5}", " ".join(str(r[k] or "") for k in ["exclude_reason", "notes"])):
        if c not in set(cases.case_id): add("error", "case cited in cases row does not exist", "cases", r.case_id, "", c, "")
rd = x["readme"]
if "v12" not in " ".join(map(str, rd.columns)) and "version 12" not in " ".join(map(str, rd.columns)):
    add("info", "readme header version", "readme", "header", "", rd.columns[0], "")

# ------------------------------------------------------------------ write
fd = pd.DataFrame(F)
order = {"error": 0, "check": 1, "info": 2}
fd["_o"] = fd.severity.map(order)
fd = fd.sort_values(["_o", "check", "sheet", "key"]).drop(columns="_o")
fd["case_id"] = fd.key.str.extract(r"(AT\.\d{5})")[0]
summ = fd.groupby(["severity", "check"]).agg(n=("key", "size"), cases=("case_id", "nunique")).reset_index()
summ["_o"] = summ.severity.map(order); summ = summ.sort_values(["_o", "n"], ascending=[True, False]).drop(columns="_o")
os.makedirs(OUT, exist_ok=True)
stem = os.path.splitext(os.path.basename(WB))[0].replace("cartel_manual_", "")
out = os.path.join(OUT, f"step2_findings_{stem}.xlsx")
with pd.ExcelWriter(out) as w:
    summ.to_excel(w, "summary", index=False)
    fd.to_excel(w, "findings", index=False)
    dmap.to_excel(w, "decision_pdf_map", index=False)
print(out)
print(fd.severity.value_counts().to_string())
print(summ.to_string(index=False))
