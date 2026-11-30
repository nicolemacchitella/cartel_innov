# Review of cartel_manual_v12 – plan and rulebook (agreed 2026-11-22, updated same day)

## Goal
Review and double-check all 184 rows of the cases sheet in `D:\dev\cartel_innov\data\raw\cartel\manual\cartel_manual_v12.xlsx` (and all linked rows in the other six sheets), so that Nicole does not need to touch the coding again. Claude never edits the workbook: every correction is delivered as a **changes workbook** that Nicole applies herself.

## Working method (Claude Code, run in D:\dev\cartel_innov)
- v12 is read only. Recommended guard in `.claude/settings.json`: deny Edit/Write on `data/raw/cartel/manual/*.xlsx`.
- Decision PDFs: `data/raw/cartel/decisions/AT.xxxxx/`. Text extraction: pdftotext (raw and -layout) if poppler is installed, else pdfplumber / PyMuPDF in the project .venv; OCR (tesseract) for scanned files. Cache extracted text under `data/interim/review/txt/` (not in the manual folder).
- Review outputs go to `data/interim/review/`: findings table, changes workbooks, per-case notes.
- Batches of about 25-30 cases (cases-sheet order), so about 7 batches for 184 rows; per-case notes are written to files, chat gets only the change log and questions. Subagents can re-read cases in parallel; the main session merges and checks.
- One step at a time, terse and technical, very kind and polite tone; push back when a rule constrains the answer; new ideas go to the parking lot.
- Every batch ends with: a changes workbook, a short change log in chat, and open questions for Nicole.

## Changes workbook format (one file per batch: `changes_v12_batchNN.xlsx`)
- `edits`: sheet, key (case_id / decision_id / infringement_id / group_id / entity_id+infringement_id / infringement_id+nace_code / infringement_id+ctry_iso), column, old value, new value, reason, decision ref.
- `add_<sheet>`: full rows to add, in workbook column order.
- `delete_<sheet>`: keys of rows to delete, with reason.
- `retired_ids`: old entity_id -> surviving entity_id, reason (cumulative across batches).
- `questions`: items needing Nicole's decision (no change made until answered).
- Review copies (from 2026-11-23): `python -I src/review_preview.py changes_v12_batch01.xlsx [… batchNN]` replays all batches onto v12 and writes `v12_reviewed_<tag>_highlight.xlsx` (net comparison with v12 since 2026-11-30: yellow = cell whose final value differs from v12, comment = v12 value + the reason of the edit that set the final value; green = added row; orange = retired ID; `changelog` = one row per changed cell with v12 and final value, plus added/deleted rows; `deleted_rows`) and `v12_reviewed_<tag>_clean.xlsx` (same content, no marks) for copying whole sheets. Each batch run is cumulative from v12.

## Plan
0. Baseline: v12 is the only source. Count rows per sheet, note coded vs uncoded cases; list which cases need full coding rather than review.
1. Rulebook (below) is fixed before any data changes.
2. Automated checks over the whole workbook (script, report only). Output: findings table by severity (error / check / info).
   - Values: allowed values in every coded field; valid ISO country codes; valid NACE Rev.2 codes (against the official class list); dates parse; precision values.
   - Money: sum of group fines vs fine_eur_v10 per decision; group fine = sum of its fine_ref terms; ECU treated 1:1 as EUR (noted).
   - Dates: start <= end; decision date on or after infringement end (equal only if the decision says the conduct ran until adoption); infringement dates = min/max of entity dates; entity periods inside the infringement; legal_infr numbered 1..n.
   - Scope: EU (to 1993-12-31) / EEA (from 1994-01-01) rule for Art. 53 cases; country accession dates respected (e.g. AT/FI/SE EEA 1994, EU 1995; 2004/2007 enlargements); scope dates only where they differ from the infringement.
   - Groups/entities: numbering gaps, empty groups, orphan group_ids; every fined group has at least one addressee; same entity_id with different firm names; similar names with different IDs; firm_former names stated in the case's own decision (rule of 2026-11-24); addressee-0 rows have liable_via where they are succession rows; entity ctry_iso vs address.
   - Cross-field: detect_type immunity implies a group with leniency immunity (or explained); end_type leniency/inspection dates consistent with leniency_date/inspection_date.
   - Text: verbatim fields (product_verbatim, conduct_text, mkt_share_txt) found in the PDF text; encoding damage (mojibake such as Ð, ±, Â), stray quotes, line breaks and trailing spaces in cells.
   - Refs: format, cited recital exists in the decision, end_ref inside the duration section.
   - Coverage: every one of the 184 cases has either complete coding or an exclude_reason; every case folder has its decision PDF(s); duplicate folders / decisions.
3. Case-by-case re-read in batches: every entities row against the entities rules (role, addressee, liable_via, dates, names, addresses, country, firm_former), NACE, every reference, end_type from the duration paragraph, groups and numbering, entities and succession, plus every finding from step 2. Uncoded cases are fully coded in this pass (or given an exclude_reason).
3b. Column review (proposal only, no deletion without Nicole's approval):
   - For every column of the seven sheets: fill rate, whether the analysis code uses it (grep src/ and notebooks/), whether it duplicates another column (e.g. scope_raw vs scope rows, nace_code_ec vs nace rows, fine_eur_v10 vs undertakings fines), and whether it is filled consistently.
   - Output: table column / sheet / fill rate / used in code (where) / proposal (keep, drop, merge, rename) / reason. A column used in code is never proposed for dropping without the code change it needs.
4. Cross-case items: AT.39003 decisions; duplicate entities and cases; retired-ID list; later decisions that change the outcome (court annulments, fine reductions, re-adoptions, repeal decisions such as AT.38589 heat stabilisers) recorded as decision rows or notes, consistently.
5. Final run of the step-2 checks on the corrected workbook: zero open findings, or each exception explained. Update this doc.

## Status (2026-11-26)
- All 184 cases-sheet rows done: 125 universe cases reviewed (AT.35814 fully coded; AT.39966, AT.39234, AT.35860 coded as duplicates of AT.38899, AT.35814, AT.39041), 59 exclusions checked against the EC export.
- Deliverables: data/interim/review/changes_v12_batch01..06.xlsx; cumulative v12_reviewed_batch01-06_highlight.xlsx / _clean.xlsx; open_questions_all.xlsx; per-case notes in data/interim/review/notes/.
- Step 4 done: AT.39003 decisions, duplicate cases, 14 retired IDs, later decisions as decision rows / v2 clauses; identity candidates (step4_identity_candidates.csv) and ctry conflicts (step4_ctry_conflicts.csv) left only as open questions.
- Step 5 (final run of the checks on the cumulative clean copy): 17 errors, all explained or tied to an open question (list in notes/final_log.md); checks are heuristic and are covered in the per-case notes.

## Rules v2 (adopted 2026-11-24; override everything below and the codebook where they differ)

### Identity and succession (replaces codebook S1-S6 and the batch rulings on succession)
| # | Rule |
|---|---|
| I1 | Same legal person only if the decision says renamed / formerly / now / change of legal form / same entity, or the same name and registered address appear in another case. One entity_id; lowest ID survives (retired_ids). |
| I2 | firm_former = earlier names of that legal person that this decision states (most recent first). Never its own current firm name, never a name from another case. |
| I3 | Absorption, merger, demerger, new company, business transfer = different legal persons: never firm_former. |
| R1 | A row for every legal person the decision says took part or is held liable, and nobody else (no rows for repealed or closure addressees). |
| R2 | direct = took part itself (also if also a parent, also if "liable for its direct participation as successor of" a predecessor the decision does not name). parent = liable only for a subsidiary. successor = liable only for someone else's conduct, took no part itself. |
| R3 | A named predecessor or acting subsidiary not held liable itself gets its own row: addressee 0, liable_via = the final addressee that answers for it, its own role and spell. |
| R4 | The answering addressee gets a successor row for that period only if it took no part itself; if it took part, its own direct/parent row covers that period. |
| R5 | addressee 1 = named in the addressee article of the decision in force (prohibition or re-adoption; amendments and repeals do not change it). |
| R6 | Dates from Art. 1 per entity, else the undertaking's; a predecessor without own dates gets the period the addressee answers for. |
| R7 | ctry_iso by the codebook order strictly (decision statement, then a country identified by the name/legal form, then the address); otherwise not_stated. No outside sources. |

### NACE
- One restricted code per product market. A second restricted code only when the decision covers distinct products (e.g. HVAC vs compressors in AT.39960).
- A participant code only for a buyer market (the buyers' own industry).
- nace_conf and nace_main are dropped (Nicole deletes the columns); nace_source (ec_db iff equal to nace_code_ec) and nace_ref stay.

### Refs
- entity_ref = the Art. 1 point only (e.g. `d1 Art. 1(c)`); on addressee-0 and successor rows add the one liability recital that states the succession or imputation.
- fine_ref = Art. 2 point(s) and, where Art. 2 sets several figures, the parts ("[iN] [holder] amount + …"). No leniency percentages, no explanation clauses; a court clause only where the case sources mention the judgment.
- Every other ref: exactly the recital(s)/article that state the fact; no padded ranges; codebook units (Art. / rec. / fn. / sum. / PR).

### Notes: fixed clauses only (each clause followed by its ref in brackets; clauses joined by "; "; lower-case; no final full stop; dates yyyy-mm-dd, yyyy-mm or yyyy)
- cases.notes: `leniency_date redacted` · `leniency applications not stated` · `inspection day not stated` · `source: <field> from <document>` · `coded from OJ summary` · `coded from press releases` · `conflicting <field>: <value> (<ref>) vs <value> (<ref>)` · `other: <≤12 words>` (rare; only a fact needed to read the coding).
- decision_note: `annulled for <firms> (<court> <case no.> <date>)` · `fine changed for <firm> (<court> <case no.> <date>)` · `amended by dN <date>: <what, ≤8 words>` · `replaced by dN for <firms>` · `repeal for <firms>: <reason, ≤6 words>` · `partial closure for <firms or territory>`.
- infringements.notes: `conduct in recitals only: <what>` · `liability limited: <firm> only for <part>` · `parts: <customers/products/periods>` · `time-barred: <part>` · `scope conflict: <ref> vs <ref>` · `other: <≤12 words>`.
- entity_notes (history on the entity's first row in the case): `renamed <X> <date>` · `absorbed by <X> <date>` · `absorbed <X> <date>` · `merged into <X> <date>` · `demerged into <X> and <Y> <date>` · `business transferred to <X> <date>` · `business taken over from <X> <date>` · `parent of <X>[ <from> to <to>]` · `jointly owned by <X> and <Y>` · `liquidated <date>` · `predecessor not named` · `liable only for <part>` · `source: <fact> (<document>)`.
- scope.product_note: the product(s) the row applies to.
- Nothing else in notes: no leniency rejections or reductions, no reasoning, no coding history, nothing a column already holds.

### Review scope
- Everything is reviewed and fixed (tiers 1-3); review-comment reasons use a standard tag: `[Art. 4 name]`, `[address]`, `[renumber]`, `[date]`, `[role]`, `[addressee]`, `[firm_former]`, `[ctry]`, `[nace]`, `[scope]`, `[retire]`, `[verbatim]`, `[conduct]`, `[mkt]`, `[end]`, `[ref]`, `[note]`, `[fine]`, `[leniency]`, `[decision]`, `[case]`, `[add]`, `[delete]`.
- Questions only when the decision contradicts itself or no rule decides.

## Rulebook

### NACE
- Code the restricted product market as described in the decision. When the description supports more than one code, include all of them (nace_main = 1 for the principal one).
- Codes from the other side of the market (e.g. the buyers in a buying cartel, the railways in the UIC ticket case) are kept with nace_role = participant; they are excluded from the analysis (setup point 3a).
- nace_source = `ec` when the code equals the EC metadata code (nace_code_ec); `decision` otherwise. nace_conf and nace_ref are always filled, so the check against the decision stays visible.
- nace_code_ec keeps the EC metadata value unchanged.
- The EC value of nace_source is written `ec_db` (as in the lists sheet); "ec" in this rulebook means `ec_db` (decided 2026-11-23).

### Duplicates
- Entities: one legal person = one entity_id for life. Renaming -> firm_former (per case: the earlier names that case's decision states; rule of 2026-11-24). Different legal persons in the same group -> different IDs. If two IDs are the same legal person, the lowest ID survives; the other goes to retired_ids.
- Cases: if two case IDs or folders hold the same decision (e.g. folder AT.35860 = AT.39041), keep the EC metadata case_id; the other gets a cases row with exclude_reason "duplicate of AT.xxxxx".

### Entities sheet (must be perfect; reviewed row by row for every case)
- One row per legal entity per infringement per role period; every legal person the decision holds liable or names as participant is present, and nobody else.
- entity_role set from the decision's liability section for each entity and period:
  - direct = took part itself (attended meetings, its staff acted, named in Art. 1 for its own conduct);
  - parent = liable only for a subsidiary's conduct (decisive influence / presumption). A parent that also took part itself is coded direct, with the parent link in entity_notes;
  - successor = liable for a predecessor that ceased or was absorbed (economic continuity / legal succession);
  - not_stated only when the decision gives no basis.
  An entity can have several rows when its role changes over time (e.g. direct then parent).
- addressee = 1 only if named in the addressee article; non-addressees that carry liability (absorbed predecessors, acting subsidiaries) have addressee = 0 and liable_via = the addressee that answers for them.
- Dates per entity from Art. 1 (or the duration recitals when Art. 1 is silent), with precision; parent/successor periods match the period of the conduct they answer for.
- firm = exact legal name as written in the addressee article (or the recital naming a non-addressee); address exactly as in the addressee article; ctry_iso = country of registration (not the postal address of an agent or "c/o").
- firm_former = the earlier legal names of the same legal person that the case's own decision states (per row, may differ across cases; ruling 2026-11-24, replaces "identical across all cases"); renaming never creates a new ID; identity facts from outside the decision go in entity_notes with "source:".
- group_id consistent with the undertakings sheet; participant_type correct (firm / association / facilitator).
- entity_ref cites the exact article and recitals for participation, role and dates; entity_notes record ownership, succession and liability facts with refs.
- Cross-case: same legal person = same entity_id everywhere (lowest ID survives); different legal persons never share an ID; retired IDs listed.
- Rulings of 2026-11-23 (batch 01; these override codebook rule S3 and the S2 Stellantis example where they differ):
  - Acting subsidiaries: a legal person the decision names as a direct participant but does not hold liable itself (non-addressee, liquidated, or an addressee for another infringement only) gets a row with addressee = 0 and liable_via = the addressee that answers for it.
  - Decision in force: where a re-adoption re-imposes an entity's fine, decision_id and address come from the re-adoption.
  - "Successor" wording in the decision does not override legal identity (S1): a renamed company is the same entity (firm_former), even if the decision calls it a successor or "formed by merger" (Stellantis N.V. = Fiat Chrysler Automobiles N.V.); the fact goes in entity_notes with "source:" when it is not in the decision (firm_former then stays blank in that case, per the 2026-11-24 rule).
  - "Liable for its direct participation as successor of …" = direct; no predecessor row.
  - ctry_iso follows the codebook order strictly: not_stated when the decision gives no basis (no outside sources).
  - Dates (day) taken from press releases or memos are kept, with a "source:" clause in cases.notes.
  - Rulings of 2026-11-24 (batch 02):
    - "Direct as successor" applies only when the predecessor is redacted or not named. A named predecessor that took part keeps its own addressee-0 row with liable_via (S3); the successor covers only its own period (S4).
    - Amendment decisions do not change the decision in force (only re-adoptions do); the amendment goes in decision_note / fine_ref.
    - New decision_type `repeal` (to add to lists and codebook): a decision withdrawing the prohibition for some addressees (e.g. limitation period). Repealed addressees get no rows, since no finding against them remains in force.
    - An infringement that ends on a foreign authority's inspection (e.g. JFTC) before any EC involvement is before_ec; the inspection goes in end_ref / notes.
    - Court judgments not mentioned in the case sources are not recorded (no "source:" exception for courts).
    - Groups: an addressee with its own undertaking heading and its own fine line is its own group, even if partly jointly liable with another undertaking.
    - legal_basis lists every provision the decision applies (e.g. Art. 8 EC-Swiss Air Transport Agreement).
    - One continuous spell where the decision imputes liability continuously and the role does not change, even if Art. 1 lists customer sub-periods (note them).
    - firm_former is per decision (see above).

### Groups
- One group per undertaking heading in the decision, confirmed by Art. 1 and by joint and several liability in the fines article.
- Numbered g1…gN without gaps, in the order of the decision's undertakings section; renumbering is applied to undertakings and entities in the same change.

### References
- Every ref cites exactly the recital(s) or article that state the fact; no padded ranges, no section refs when a recital number exists.
- end_type and end_ref come from the duration paragraph first; other recitals only if it does not state why the conduct ended.

### Scope
- scope_start / scope_end are filled only when they differ from the infringement dates (e.g. EU part to 1993-12-31 and EEA part from 1994-01-01, or a country joining later).

### Existing conventions (kept)
- Field values: leniency immunity / reduction / none / not_stated; detect_type immunity / ex_officio / complaint / informant / not_stated; end_type inspection / leniency / other_ec / merger / before_ec / unclear; entity_role direct / parent / successor / not_stated; participant_type firm / association / facilitator; split_basis none when each infringement is a separate legal infringement.
- Dates: start = first day and end = last day of the month/year given, precision recorded (day / month / year / approx); use the first/last meeting day when the decision states it.
- An infringement or entity end may equal the decision date when the decision says the conduct continued until adoption; no exception note needed (decided 2026-11-23). An end after the decision date is an error.
- Verbatim: product_verbatim from Art. 1 or the product section; conduct_text from Art. 1 or the summary recital; mkt_share_txt exact passage(s), joined with " […] "; derived lo/hi explained in notes.
- Conduct flags from Art. 1 conduct and the summary recital; c_info only if an exchange of information is named.
- Succession: renaming -> firm_former; absorbed or ceased predecessors get rows with addressee 0 and liable_via.
- fine_ref: "dN Art. X(y): [holder] amount + …"; iN when an undertaking is fined in several infringements; "not in d1 Art. N (d1 rec. …)" when no fine line.
- Excluded cases: cases row only, with exclude_reason.

### Rulings of 2026-11-26 (final questions)
- Addressee article printed entirely in capitals: firm takes the Art. 1 spelling; a mixed-case addressee article is copied exactly (so AT.39960 keeps "DENSO CORPORATION").
- ctry_iso is per decision (may differ across cases for the same entity_id).
- Identity contradictions inside a decision: the liability / succession section decides.
- Conflicts inside a decision: the operative part wins (Art. 1 dates, addressee-article names, Art. 2/3 fines, preamble for procedings_date); the other value goes in a "conflicting <field>" clause.
- Legal persons that took part but for whom nobody is held liable: no row.
- Overlapping joint fine amounts: fine_ref "dN Art. 2(x): <holder> <total>, of which <A> jointly <a> and <B> jointly <b>".
- Own heading + own fine line = own group, also for joint ventures (AT.39437, AT.38543).
- end_type strictly by the codebook (ran until the decision = other_ec; ended right after a leniency application = leniency; ended after first Commission involvement without stated reason = unclear).
- Pre-1996 self-disclosure: detect_type informant.
- Kept excluded: AT.32450 (Art. 102 only, note added). AT.39966 duplicate of AT.38899 confirmed. Solvay E1337 retired into E1141; Danone, ABB and Resonac pairs stay separate.

### Rulings of 2026-11-30
- cases: new columns procedings_prec, leniency_prec, inspection_prec (day / month / year / approx), each right after its date. A month-only date is the first day of the month with precision month; no "day not stated" / "month only" note clauses.
- leniency_date only when the decision (or a cited press release) states the application date; never a proxy (complement of an application, a meeting, a first contact). Otherwise blank with "leniency_date redacted" or "leniency_date not stated".
- Every infringement has at least one conduct tag: if Art. 1 names no category (e.g. "market coordination"), the tags come from the conduct the decision describes, with a "conduct in recitals only" note.
- Added rows are placed next to their own case / infringement / group (or where the case belongs in the cases-sheet order), not at the end of the sheet.
