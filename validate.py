#!/usr/bin/env python3
"""
validate.py - QA: check an Excel voter list against its Electoral Roll PDF.

The Excel file can come from this tool or be typed by hand. The PDF is parsed with the
reference extractor and taken as the source of truth; the Excel rows are matched to it by
Voter ID and each field is compared.

Usage:  python validate.py <roll.pdf> <list.xlsx> [--out <folder>]
        python validate.py <folder-or-files> ... [--out <folder>]   (pairs PDF and Excel by file name)

Writes Validation_Report.xlsx (sheets "Summary" and "Differences").
Exit code 0 only if every pair is PASS.

Comparison rules (lenient on formatting, strict on content):
  * Names / guardian / house: case, extra spaces, '.' and ',' are ignored.
  * House numbers that are all digits compare by value (00 == 0).
  * Gender: M/Male, F/Female, O/T/TG/Other/Third Gender are treated as the same.
  * Age compares as a whole number (19 == 19.0 == "19").
"""
from __future__ import annotations

import argparse
import difflib
import os
import re
import sys
import unicodedata
from collections import Counter
from dataclasses import asdict, dataclass, field

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

import extract_roll as er
from core import extract

# ----------------------------------------------------------------- Excel reading
FIELDS = ["voter_id", "name", "guardian", "house", "gender", "age"]
LABELS = {"sno": "S.No", "voter_id": "Voter ID", "name": "Name", "guardian": "Guardian Name",
          "house": "H.No.", "gender": "Gender", "age": "Age"}
EXACT = {
    "sno": {"sno", "slno", "srno", "serial", "serialno", "sl", "no"},
    "voter_id": {"voterid", "epic", "epicno", "epicnumber", "voteridno", "idcardno", "electorid", "cardno", "id"},
    "name": {"name", "electorname", "electorsname", "votername", "nameofelector", "fullname", "nameofvoter"},
    "guardian": {"guardianname", "guardian", "fathername", "fathersname", "husbandname", "relativename",
                 "relationname", "fatherhusbandname", "fathershusbandsname", "relname"},
    "house": {"hno", "houseno", "housenumber", "house", "doorno", "hnumber"},
    "gender": {"gender", "sex"},
    "age": {"age"},
}


def _key(h) -> str:
    return re.sub(r"[^a-z0-9]", "", str(h or "").lower())


def classify_header(h) -> str | None:
    k = _key(h)
    if not k:
        return None
    for f, names in EXACT.items():
        if k in names:
            return f
    if "epic" in k or "voterid" in k:
        return "voter_id"
    if any(w in k for w in ("father", "husband", "guardian", "relative", "mother", "relation")):
        return "guardian"
    if "house" in k or "door" in k:
        return "house"
    if "gender" in k or k.startswith("sex"):
        return "gender"
    if k.startswith("age"):
        return "age"
    if "name" in k:
        return "name"
    if k.startswith(("serial", "slno", "srno", "sno")):
        return "sno"
    return None


def read_excel(path: str) -> dict:
    """Find the voter table in any sheet: the header row (within the first 15 rows) that maps
    the most known columns. Returns {sheet, header_row, columns, rows:[{row, sno, voter_id, ...}]}."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    best = None
    try:
        for ws in wb.worksheets:
            rows = list(ws.iter_rows(values_only=True))
            for i, r in enumerate(rows[:15]):
                cols = {}
                for j, h in enumerate(r or ()):
                    f = classify_header(h)
                    if f and f not in cols:
                        cols[f] = j
                score = len(cols)
                if "voter_id" in cols and score >= 3 and (best is None or score > best[0]):
                    best = (score, ws.title, i, cols, rows)
    finally:
        wb.close()
    if not best:
        raise ValueError("No voter table found: need a header row with a Voter ID / EPIC column "
                         "and at least two of Name, Guardian Name, H.No., Gender, Age")
    _, sheet, hi, cols, rows = best
    out = []
    for n, r in enumerate(rows[hi + 1:], start=hi + 2):
        r = list(r or ())
        get = lambda f: r[cols[f]] if f in cols and cols[f] < len(r) else None  # noqa: E731
        if not any(v not in (None, "") for v in r):
            continue
        rec = {"row": n, **{f: get(f) for f in ["sno", *FIELDS]}}
        if rec["voter_id"] in (None, "") and rec["name"] in (None, ""):
            continue                                    # footer / notes line
        out.append(rec)
    return {"sheet": sheet, "header_row": hi + 1, "columns": sorted(cols, key=cols.get), "rows": out}


# ----------------------------------------------------------------- normalisation
def _s(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return unicodedata.normalize("NFC", str(v)).strip()


def norm_id(v) -> str:
    return re.sub(r"\s+", "", _s(v)).upper()


def norm_text(v) -> str:
    return " ".join(re.sub(r"[.,]", " ", _s(v)).split()).casefold()


def norm_house(v) -> str:
    t = norm_text(v)
    return str(int(t)) if t.isdigit() else t


GENDER = {"m": "M", "male": "M", "f": "F", "female": "F", "o": "O", "t": "O", "tg": "O", "other": "O",
          "others": "O", "thirdgender": "O", "transgender": "O"}


def norm_gender(v) -> str:
    k = _key(v)
    return GENDER.get(k, k)


def norm_age(v) -> str:
    t = _s(v)
    try:
        return str(int(float(t)))
    except ValueError:
        return t.casefold()


NORM = {"voter_id": norm_id, "name": norm_text, "guardian": norm_text, "house": norm_house,
        "gender": norm_gender, "age": norm_age}


def pdf_row(r: dict) -> dict:
    return {"voter_id": r["voter_id"], "name": r["name"], "guardian": r["rel_name"],
            "house": er.hn(r["house"]), "gender": r["sex"], "age": int(r["age"]) if r["age"].isdigit() else r["age"]}


# ----------------------------------------------------------------- validation
@dataclass
class Validation:
    name: str
    pdf: str
    excel: str
    status: str = "ERROR"          # PASS | FAIL | ERROR
    layout: str = ""
    state: str = ""
    ac: str = ""
    part: str = ""
    pdf_voters: int = 0
    excel_rows: int = 0
    matched: int = 0
    exact: int = 0                 # matched rows with every field equal
    field_mismatches: int = 0
    missing: int = 0               # in PDF, not in Excel
    extra: int = 0                 # in Excel, not in PDF (includes deleted voters)
    duplicates: int = 0
    errors: int = 0                # issues that make the file FAIL
    row_warnings: int = 0          # S.No / order problems (do not fail)
    header_row: int = 0
    accuracy: float = 0.0          # exact / pdf_voters * 100
    pdf_net: list | None = None
    excel_net: list | None = None
    sheet: str = ""
    columns: list = field(default_factory=list)
    warnings: list = field(default_factory=list)
    diffs: list = field(default_factory=list)
    error: str = ""

    def to_dict(self) -> dict:
        return asdict(self)


def _diff(kind, *, severity="Error", row=None, serial=None, page=None, vid="", name="", fld="", excel="", pdf="",
          details="", fix="", sort=None):
    return {"severity": severity, "type": kind, "excel_row": row, "pdf_serial": serial, "pdf_page": page,
            "voter_id": _s(vid), "name": _s(name), "field": LABELS.get(fld, fld), "excel_value": _s(excel),
            "pdf_value": _s(pdf), "details": details, "fix": fix,
            "_sort": sort if sort is not None else (row if row is not None else 10**9)}


def _where(serial, page) -> str:
    return f"PDF serial {serial}" + (f" on page {page}" if page else "")


def _q(v) -> str:
    return f"'{_s(v)}'" if _s(v) != "" else "(empty)"


def _text_hint(ev, pv) -> str:
    """Short description of how two text values differ."""
    e, p = norm_text(ev).split(), norm_text(pv).split()
    if not e:
        return "the Excel cell is empty"
    if sorted(e) == sorted(p):
        return "same words in a different order"
    if set(e) < set(p):
        return "missing word(s): " + ", ".join(w for w in p if w not in e)
    if set(e) > set(p):
        return "extra word(s): " + ", ".join(w for w in e if w not in p)
    ratio = difflib.SequenceMatcher(None, " ".join(e), " ".join(p)).ratio()
    if ratio >= 0.75:
        bad = [f"'{x}' should be '{y}'" for x, y in zip(e, p) if x != y] if len(e) == len(p) else []
        return "spelling differs" + (f" ({'; '.join(bad[:3])})" if bad else "")
    return "completely different value - possibly another voter's details or a shifted row"


def _field_details(f, row, p, ev, pv):
    label, where = LABELS[f], _where(p["serial"], p["page"])
    who = f"voter {p['voter_id']} ({p['name']})"
    if f == "voter_id":
        return (f"Excel row {row}: Voter ID is {_q(ev)}, but no voter in the PDF has that ID. The PDF voter with "
                f"the same name and age ({p['name']}, {where}) has Voter ID '{pv}', so the ID was probably mistyped.",
                f"Change Voter ID in Excel row {row} to '{pv}'.")
    if _s(ev) == "":
        hint = f"{label} is empty in Excel"
    elif f in ("name", "guardian", "house"):
        hint = f"{label} is {_q(ev)} in Excel but {_q(pv)} in the PDF - {_text_hint(ev, pv)}"
    elif f == "gender":
        g = {"M": "Male", "F": "Female", "O": "Other"}.get(norm_gender(ev))
        hint = f"Gender is {_q(ev)}{f' (read as {g})' if g and g != _s(ev) else ''} in Excel but {_q(pv)} in the PDF"
        if not g:
            hint += f"; {_q(ev)} is not a recognised gender (use Male / Female / Other or M / F / O)"
    elif f == "age":
        try:
            d = int(float(_s(ev))) - int(pv)
            hint = f"Age is {_q(ev)} in Excel but {pv} in the PDF ({abs(d)} year(s) {'more' if d > 0 else 'less'})"
        except ValueError:
            hint = f"Age is {_q(ev)} in Excel, which is not a number; the PDF has {pv}"
    else:
        hint = f"{label} is {_q(ev)} in Excel but {_q(pv)} in the PDF"
    return (f"Excel row {row}, {who}, {where}: {hint}.", f"Change {label} in Excel row {row} to {_q(pv)}.")


def validate(pdf_path: str, xlsx_path: str, name: str | None = None) -> Validation:
    """Compare one Excel file with its PDF. Never raises; problems come back as status ERROR."""
    v = Validation(name=name or os.path.splitext(os.path.basename(xlsx_path))[0],
                   pdf=os.path.basename(pdf_path), excel=os.path.basename(xlsx_path))
    try:
        x = extract(pdf_path)
    except Exception as e:  # noqa: BLE001
        v.error = f"PDF could not be read: {type(e).__name__}: {e}"
        return v
    try:
        xl = read_excel(xlsx_path)
    except Exception as e:  # noqa: BLE001
        v.error = f"Excel could not be read: {type(e).__name__}: {e}"
        return v

    v.layout, v.pdf_net = x["layout"], x["expected"] or x["got"]
    v.state, v.ac, v.part = x["meta"]["state"], x["meta"]["ac"], x["meta"]["part"]
    v.sheet, v.columns = xl["sheet"], [LABELS[c] for c in xl["columns"]]
    v.header_row = xl["header_row"]
    if x["issues"]:
        v.warnings.append(f"PDF extraction has {len(x['issues'])} issue(s), so the reference may be "
                          f"imperfect: " + "; ".join(x["issues"][:5]))
    missing_cols = [LABELS[f] for f in FIELDS if f not in xl["columns"]]
    if missing_cols:
        v.warnings.append("Excel has no column for: " + ", ".join(missing_cols) + " (not compared)")

    live = x["live"]
    pdf_by_id = {norm_id(r["voter_id"]): r for r in live}
    deleted_by_id = {norm_id(r["voter_id"]): r for r in x["deleted"]}
    rows = xl["rows"]
    v.pdf_voters, v.excel_rows = len(live), len(rows)
    diffs = []

    seen, matched, extras = {}, [], []          # matched: (excel row, pdf serial)
    for r in rows:
        vid = norm_id(r["voter_id"])
        if vid and vid in seen:
            v.duplicates += 1
            first = seen[vid]
            diffs.append(_diff("Duplicate in Excel", row=r["row"], vid=r["voter_id"], name=r["name"],
                               excel=f"same Voter ID as row {first}",
                               details=f"Excel row {r['row']} repeats Voter ID {_s(r['voter_id'])}, which is already "
                                       f"on Excel row {first}. Each voter must appear only once.",
                               fix=f"Delete Excel row {r['row']} (or row {first}, whichever is wrong)."))
            continue
        if vid:
            seen[vid] = r["row"]
        p = pdf_by_id.get(vid)
        if p is None:
            extras.append(r)
            continue
        v.matched += 1
        matched.append((r["row"], p["serial"]))
        pr, ok = pdf_row(p), True
        for f in FIELDS[1:]:
            if f not in xl["columns"]:
                continue
            if NORM[f](r[f]) != NORM[f](pr[f]):
                ok = False
                v.field_mismatches += 1
                det, fix = _field_details(f, r["row"], p, r[f], pr[f])
                diffs.append(_diff("Field mismatch", row=r["row"], serial=p["serial"], page=p["page"],
                                   vid=p["voter_id"], name=p["name"], fld=f, excel=r[f], pdf=pr[f],
                                   details=det, fix=fix))
        v.exact += ok

    # PDF voters not in Excel; pair them with unmatched Excel rows that look like a mistyped Voter ID
    missing = [r for r in live if norm_id(r["voter_id"]) not in seen]
    for r in list(extras):
        d = deleted_by_id.get(norm_id(r["voter_id"]))
        if d:
            extras.remove(r)
            v.extra += 1
            reason = er.STATUS.get(d["status"], d["status"] or "listed in the deletion list")
            diffs.append(_diff("Deleted voter included", row=r["row"], serial=d["serial"], page=d["page"],
                               vid=d["voter_id"], name=d["name"], excel="present", pdf=f"Deleted: {reason}",
                               details=f"Excel row {r['row']} has voter {d['voter_id']} ({d['name']}), who is in the "
                                       f"PDF's List of Deletions ({_where(d['serial'], d['page'])}, reason: {reason}). "
                                       f"Deleted voters must not be in the final list.",
                               fix=f"Delete Excel row {r['row']}."))
            continue
        twin = next((m for m in missing if norm_text(m["name"]) == norm_text(r["name"])
                     and ("age" not in xl["columns"] or norm_age(m["age"]) == norm_age(r["age"]))), None)
        if twin:
            extras.remove(r)
            missing.remove(twin)
            v.matched += 1
            v.field_mismatches += 1
            matched.append((r["row"], twin["serial"]))
            det, fix = _field_details("voter_id", r["row"], twin, r["voter_id"], twin["voter_id"])
            diffs.append(_diff("Field mismatch", row=r["row"], serial=twin["serial"], page=twin["page"],
                               vid=twin["voter_id"], name=twin["name"], fld="voter_id",
                               excel=r["voter_id"], pdf=twin["voter_id"], details=det, fix=fix))
    for r in extras:
        v.extra += 1
        no_id = not norm_id(r["voter_id"])
        diffs.append(_diff("Extra in Excel", row=r["row"], vid=r["voter_id"], name=r["name"],
                           excel=_s(r["voter_id"]) or "(no Voter ID)", pdf="Not in PDF",
                           details=(f"Excel row {r['row']} ({_s(r['name']) or 'no name'}) has no Voter ID, and no "
                                    f"PDF voter has the same name and age." if no_id else
                                    f"Excel row {r['row']} has Voter ID {_s(r['voter_id'])} ({_s(r['name']) or 'no name'}), "
                                    f"which is not in the PDF's final voter list or its deletion list, and no "
                                    f"missing PDF voter has the same name and age."),
                           fix=f"Check Excel row {r['row']} against the PDF; delete it if the voter is not in this roll."))

    # where a missing voter belongs: after the Excel row holding the nearest lower PDF serial
    by_serial = sorted((s, row) for row, s in matched)
    for m in missing:
        v.missing += 1
        prev = [(s, row) for s, row in by_serial if s < m["serial"]]
        if prev:
            ps, prow = prev[-1]
            pos, key = f"Insert it after Excel row {prow} (PDF serial {ps}).", prow + 0.5
        else:
            pos, key = f"Insert it at the top of the list (Excel row {v.header_row + 1}).", v.header_row + 0.5
        pm = pdf_row(m)
        diffs.append(_diff("Missing in Excel", serial=m["serial"], page=m["page"], vid=m["voter_id"], name=m["name"],
                           excel="Not in Excel", pdf="In final voter list", sort=key,
                           details=f"Voter {m['voter_id']} ({m['name']}, {_where(m['serial'], m['page'])}) is in the PDF's "
                                   f"final voter list but no Excel row has this Voter ID or the same name and age. "
                                   f"PDF details: Guardian '{pm['guardian']}', H.No. '{pm['house']}', "
                                   f"{pm['gender']}, age {pm['age']}.",
                           fix=f"Add this voter. {pos}"))

    # row order (warning): report each place where the PDF serial goes backwards
    prev = None
    for row, s in sorted(matched):
        if prev and s < prev[1]:
            v.row_warnings += 1
            diffs.append(_diff("Out of order", severity="Warning", row=row, serial=s, excel=f"after serial {prev[1]}",
                               pdf=f"before serial {prev[1]}",
                               details=f"Excel row {row} is PDF serial {s}, but it comes after Excel row {prev[0]} "
                                       f"(PDF serial {prev[1]}). The PDF lists serial {s} first.",
                               fix=f"Move Excel row {row} above row {prev[0]} if the list should follow PDF order."))
        prev = (row, s)

    # S.No (warning): report each break in the 1..N sequence
    if "sno" in xl["columns"]:
        expect, prow = 1, None
        for r in rows:
            sn = norm_age(r["sno"])
            if sn != str(expect):
                v.row_warnings += 1
                what = ("S.No is empty" if not _s(r["sno"]) else
                        f"S.No is {_q(r['sno'])}, expected {expect}" +
                        (f" (previous row {prow} has {expect - 1})" if prow else ""))
                diffs.append(_diff("S.No out of sequence", severity="Warning", row=r["row"], fld="sno",
                                   excel=r["sno"], pdf=expect,
                                   details=f"Excel row {r['row']}: {what}. S.No should run 1, 2, 3 ... without gaps "
                                           f"or repeats.",
                                   fix=f"Renumber S.No from Excel row {r['row']} downwards."))
            expect = (int(sn) + 1) if sn.isdigit() else expect + 1
            prow = r["row"]

    # totals
    if "gender" in xl["columns"]:
        k = Counter(norm_gender(r["gender"]) for r in rows)
        v.excel_net = [k["M"], k["F"], len(rows) - k["M"] - k["F"], len(rows)]
    else:
        v.excel_net = [None, None, None, len(rows)]
    if v.pdf_net and v.excel_net != v.pdf_net:
        parts = []
        for lab, e, p in zip(("Male", "Female", "Other", "Total"), v.excel_net, v.pdf_net):
            if e is not None and e != p:
                parts.append(f"{lab}: Excel {e}, PDF {p} ({abs(e - p)} {'more' if e > p else 'fewer'} in Excel)")
        diffs.append(_diff("Totals mismatch", fld="M / F / O / Total", sort=10**9 + 1,
                           excel=_fmt(v.excel_net), pdf=_fmt(v.pdf_net),
                           details="Counts in the Excel file do not match the PDF summary page (net electors). "
                                   + "; ".join(parts) + ".",
                           fix="Fix the missing, extra, duplicate and gender rows listed above; the totals will then match."))

    order = {"Missing in Excel": 0, "Extra in Excel": 1, "Deleted voter included": 2, "Duplicate in Excel": 3,
             "Field mismatch": 4, "S.No out of sequence": 5, "Out of order": 6, "Totals mismatch": 7}
    fo = {lab: i for i, lab in enumerate(LABELS.values())}
    diffs.sort(key=lambda d: (d["_sort"], order[d["type"]], fo.get(d["field"], 99), d["pdf_serial"] or 0))
    for d in diffs:
        del d["_sort"]
    v.diffs = diffs
    v.errors = sum(d["severity"] == "Error" for d in diffs)
    v.accuracy = round(100 * v.exact / v.pdf_voters, 2) if v.pdf_voters else 0.0
    v.status = "FAIL" if v.errors else "PASS"
    return v


# ----------------------------------------------------------------- pairing
def _stem(p: str) -> str:
    return _key(os.path.splitext(os.path.basename(p))[0])


def pair_files(pdfs: list[str], excels: list[str]):
    """Pair PDFs with Excel files by name. Exactly one of each always pairs. Otherwise an Excel file
    pairs with the PDF whose name it equals or contains (longest match wins), e.g.
    SP30051.pdf <-> SP30051_manual.xlsx. Returns (pairs, unpaired_pdfs, unpaired_excels)."""
    if len(pdfs) == 1 and len(excels) == 1:
        return [(pdfs[0], excels[0])], [], []
    pairs, free = [], list(pdfs)
    left = []
    for x in sorted(excels, key=_stem):
        xs = _stem(x)
        cands = [p for p in free if _stem(p) and (_stem(p) == xs or _stem(p) in xs)]
        if not cands:
            left.append(x)
            continue
        p = max(cands, key=lambda p: (_stem(p) == xs, len(_stem(p))))
        free.remove(p)
        pairs.append((p, x))
    return pairs, free, left


# ----------------------------------------------------------------- report
SUM_HEADERS = ["Excel File", "PDF File", "Layout", "State", "AC", "Part", "PDF Voters", "Excel Rows", "Matched",
               "Exact Rows", "Field Mismatches", "Missing in Excel", "Extra in Excel", "Duplicates",
               "Errors", "Warnings", "Accuracy %", "PDF Net (M/F/O/T)", "Excel Net (M/F/O/T)", "Status", "Warnings / Error"]
DIFF_HEADERS = ["Excel File", "Severity", "Issue", "Excel Row", "PDF Serial", "PDF Page", "Voter ID", "Name",
                "Field", "Excel Value", "PDF Value", "Details", "How to Fix"]
STATUS_FILL = {"PASS": "C6EFCE", "FAIL": "FFC7CE", "ERROR": "FFC7CE"}
ISSUE_FILL = {"Field mismatch": "FFEB9C", "Missing in Excel": "FFC7CE", "Extra in Excel": "FFC7CE",
              "Deleted voter included": "FFC7CE", "Duplicate in Excel": "FCE4D6", "Totals mismatch": "FFC7CE",
              "S.No out of sequence": "DDEBF7", "Out of order": "DDEBF7"}


def _fmt(n):
    return " / ".join("?" if x is None else str(x) for x in n) if n else "?"


def _style(ws, ncols):
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F4E78")
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.freeze_panes = "A2"
    for col in ws.columns:
        L = max([len(str(x.value or "")) for x in col] + [6])
        ws.column_dimensions[col[0].column_letter].width = min(L + 2, 60)
    ws.auto_filter.ref = f"A1:{ws.cell(1, ncols).column_letter}{max(ws.max_row, 2)}"


def write_validation_report(path: str, results: list[Validation]) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Summary"
    ws.append(SUM_HEADERS)
    for v in results:
        ws.append([v.excel, v.pdf, v.layout, v.state, v.ac, v.part, v.pdf_voters, v.excel_rows, v.matched,
                   v.exact, v.field_mismatches, v.missing, v.extra, v.duplicates,
                   v.errors, v.row_warnings + len(v.warnings), v.accuracy,
                   _fmt(v.pdf_net), _fmt(v.excel_net), v.status, "; ".join([v.error] if v.error else v.warnings)])
        ws.cell(ws.max_row, SUM_HEADERS.index("Status") + 1).fill = PatternFill("solid", fgColor=STATUS_FILL[v.status])
    _style(ws, len(SUM_HEADERS))

    wd = wb.create_sheet("Differences")
    wd.append(DIFF_HEADERS)
    for v in results:
        for d in v.diffs:
            wd.append([v.excel, d["severity"], d["type"], d["excel_row"], d["pdf_serial"], d["pdf_page"],
                       d["voter_id"], d["name"], d["field"], d["excel_value"], d["pdf_value"], d["details"], d["fix"]])
            wd.cell(wd.max_row, 3).fill = PatternFill("solid", fgColor=ISSUE_FILL[d["type"]])
            if d["severity"] == "Error":
                wd.cell(wd.max_row, 2).font = Font(bold=True, color="9C0006")
            for c in (12, 13):
                wd.cell(wd.max_row, c).alignment = Alignment(wrap_text=True, vertical="top")
    if wd.max_row == 1:
        wd.append(["", "", "No differences found"])
    _style(wd, len(DIFF_HEADERS))
    wd.column_dimensions["L"].width = 80
    wd.column_dimensions["M"].width = 45
    wb.save(path)


# ----------------------------------------------------------------- CLI
def _collect(paths):
    pdfs, xls = [], []
    for p in paths:
        files = [os.path.join(r, f) for r, _, fs in os.walk(p) for f in sorted(fs)] if os.path.isdir(p) else [p]
        for f in files:
            if os.path.basename(f).startswith("~$"):
                continue                               # Excel lock files
            if f.lower().endswith(".pdf"):
                pdfs.append(f)
            elif f.lower().endswith((".xlsx", ".xlsm")) and os.path.basename(f) not in ("Validation_Report.xlsx", "Batch_Report.xlsx"):
                xls.append(f)
    return pdfs, xls


def main(argv=None):
    ap = argparse.ArgumentParser(description="Validate Excel voter lists against Electoral Roll PDFs")
    ap.add_argument("inputs", nargs="+", help="PDF and Excel files and/or folders")
    ap.add_argument("--out", default="out", help="folder for Validation_Report.xlsx (default: out)")
    a = ap.parse_args(argv)

    pdfs, xls = _collect(a.inputs)
    pairs, lone_pdf, lone_xl = pair_files(pdfs, xls)
    for f in lone_pdf + lone_xl:
        print(f"skipping (no matching {'Excel' if f in lone_pdf else 'PDF'}): {f}", file=sys.stderr)
    if not pairs:
        sys.exit("No PDF + Excel pairs found.")
    results = []
    for p, x in pairs:
        v = validate(p, x)
        results.append(v)
        print(f"{v.status:6} {v.excel} vs {v.pdf}: {v.excel_rows} rows / {v.pdf_voters} in PDF, "
              f"{v.field_mismatches} field mismatches, {v.missing} missing, {v.extra} extra, "
              f"{v.duplicates} duplicates, accuracy {v.accuracy}%")
        if v.error:
            print("    !", v.error)
        for w in v.warnings:
            print("    ~", w)
        for d in v.diffs[:20]:
            print(f"    - [{d['severity']}] {d['type']}: {d['details']}\n        Fix: {d['fix']}")
        if len(v.diffs) > 20:
            print(f"    ... {len(v.diffs) - 20} more in the report")
    os.makedirs(a.out, exist_ok=True)
    rep = os.path.join(a.out, "Validation_Report.xlsx")
    write_validation_report(rep, results)
    ok = sum(v.status == "PASS" for v in results)
    print(f"\n{ok}/{len(results)} PASS. Report: {rep}")
    return 0 if ok == len(results) else 1


if __name__ == "__main__":
    sys.exit(main())
