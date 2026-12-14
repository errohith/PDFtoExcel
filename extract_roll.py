#!/usr/bin/env python3
"""
extract_roll.py - Electoral Roll PDF -> Excel extractor (reference implementation)

Usage:  python extract_roll.py <input.pdf> [<input2.pdf> ...] [--out <folder>]
Needs:  pip install pdfplumber openpyxl

Supports two text-based layouts:
  Layout A - "ELECTORAL ROLL 2014" (e.g. Delhi): serial + ID on the header line,
             labels "Name :", "Father's / Name :", "House No :", "Age : .. Sex : ..".
  Layout B - "Non Photo Electoral Roll - 2017" (e.g. Andhra Pradesh): labels
             "Elector's Name:", "Father's Name:", "House No:", "Age: .. Sex: ..",
             big diagonal "DELETED" stamps over deleted cards, "#" = modified card.
Scanned (image-only) PDFs are rejected - they need OCR, which is out of scope.
"""
import re, sys, os, json
from collections import Counter
import pdfplumber, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

REL = {"Father's": "Father", "Husband's": "Husband", "Mother's": "Mother",
       "Other's": "Other", "Wife's": "Wife", "Guardian's": "Guardian"}
STATUS = {"S": "Shifted / Change of Residence", "E": "Expired", "M": "Missing",
          "Q": "Disqualification", "R": "Duplicate"}
FIELDS = ["voter_id", "name", "rel_type", "rel_name", "house", "age", "sex"]
ID_RE = re.compile(r"[A-Z]{2,4}[A-Z0-9/]*\d{5,}")          # SJE1692481, AP010030261033, DL/01/002/024045
ID_STRICT = re.compile(r"[A-Z]{3}\d{7}|AP\d{12}|[A-Z]{2}/\d{2}/\d{3}/\d{6}")


def lines_of(words, tol=3.5):
    """Group words into visual lines (same 'top' within tol points), each sorted left->right."""
    words = sorted(words, key=lambda w: (w["top"], w["x0"]))
    out = []
    for w in words:
        if out and abs(w["top"] - out[-1][0]["top"]) <= tol:
            out[-1].append(w)
        else:
            out.append([w])
    return [sorted(l, key=lambda w: w["x0"]) for l in out]


def is_stamp_char(o):
    """Overlay "DELETED" stamp letters: very large or rotated (diagonal) characters."""
    if o.get("object_type") != "char":
        return False
    m = o.get("matrix") or (1, 0, 0, 1, 0, 0)
    return o.get("size", 0) > 15 or abs(m[1]) > 0.05 or abs(m[2]) > 0.05


def stamp_text(chars, x0, x1, top, bottom):
    """Letters of an overlay stamp falling inside a card's box, left to right."""
    bc = sorted([c for c in chars if x0 <= c["x0"] < x1 and top <= c["top"] <= bottom], key=lambda c: c["x0"])
    return "".join(c["text"] for c in bc).strip()


def is_deleted_stamp(s):
    """Tolerant match: the stamp may be clipped or partly hidden behind card text."""
    s = re.sub(r"[^A-Z]", "", (s or "").upper())
    return "DELET" in s or ("DEL" in s and len(s) >= 4) or (s.count("E") >= 2 and "D" in s and "L" in s)


def delete_reason(r):
    if r.get("delete_reason"):
        return r["delete_reason"]
    return STATUS.get(r.get("status", ""), r.get("status", "")) or "Listed in the deletion list"


def detect_layout(pdf):
    text = "\n".join((p.extract_text() or "") for p in pdf.pages[:4])
    if len(text.strip()) < 200:
        raise SystemExit("No text layer - scanned PDF. OCR needed; not supported.")
    if "Elector's Name" in text:
        return "B"
    if re.search(r"Name\s*:", text) and "House No" in text:
        return "A"
    raise SystemExit("Unknown layout - add a parser for it.")


# ----------------------------------------------------------------- Layout A
def parse_layout_a(pdf):
    cols = [(0, 195), (195, 385), (385, 600)]
    recs, section, supp = [], "Main Roll", ""
    for pno, page in enumerate(pdf.pages, 1):
        big = [c for c in page.chars if is_stamp_char(c) and c["text"].strip()]
        words = page.filter(lambda o: not is_stamp_char(o)).extract_words()
        markers = []
        for l in lines_of(words):
            t = " ".join(w["text"] for w in l)
            if "Supplement No. :" in t:
                supp = t.split(":")[-1].strip()
                markers.append((l[0]["top"], "Additions"))   # supplement starts with additions
            for key, name in [("List of Additions", "Additions"), ("List of Deletions", "Deletions"),
                              ("List of Corrections", "Corrections")]:
                if key in t:
                    markers.append((l[0]["top"], name))
            if t.startswith("SUMMARY OF ELECTORS"):
                markers.append((l[0]["top"], "END"))
        for ci, (x0, x1) in enumerate(cols):
            cw = [w for w in words if x0 <= w["x0"] < x1]
            ages = sorted([w for w in cw if w["text"] == "Age" and w["top"] < 800], key=lambda w: w["top"])
            prev = None
            for a in ages:
                top = (prev["top"] + 8) if prev else a["top"] - 75
                prev = a
                ls = lines_of([w for w in cw if top <= w["top"] <= a["top"] + 4 and w["top"] >= 40])
                ni = next((i for i, l in enumerate(ls) if l[0]["text"] == "Name"), None)
                if not ni:
                    continue
                hdr, ls = ls[ni - 1], ls[ni:]
                card_top = hdr[0]["top"]
                sec = section
                for mt, mn in sorted(markers):
                    if mt < card_top:
                        sec = mn
                if sec == "END":
                    continue
                toks = [w["text"] for w in hdr]
                marked = toks[0] == "#" or toks[-1].startswith("#") or any(t.startswith("#") for t in toks)
                toks = [t.lstrip("#").strip() for t in toks if t.lstrip("#").strip()]
                status = toks[0] if toks and toks[0] in STATUS else ""
                serial = next(t for t in toks if t.isdigit())
                vid = " ".join(t for t in toks if t not in (serial, status))
                name, rel, house, rtype, age, sex, state = [], [], [], "", "", "", None
                for l in ls:
                    ts = [w["text"] for w in l]
                    s = " ".join(ts)
                    if ts[0] == "Age":
                        m = re.search(r"Age\s*:\s*(\d+)", s); age = m.group(1) if m else ""
                        m = re.search(r"Sex\s*:\s*(\w+)", s); sex = m.group(1) if m else ""
                        extra = re.sub(r"Age\s*:\s*\d+", "", s.split("Sex")[0]).strip()
                        if extra:
                            house.append(extra)      # wrapped house no. printed on the Age line
                        continue
                    if ts[0] == "House":
                        state = "house"; house.append(s.split(":", 1)[1].strip() if ":" in s else ""); continue
                    if ts[0] in REL:
                        rtype, rest = REL[ts[0]], ts[1:]
                        j = next((k for k, t in enumerate(rest) if t.startswith(":")), None)
                        if j is None:
                            name += rest                 # wrapped elector name on the relation-label line
                        else:
                            name += rest[:j]; rest = rest[j:]; rest[0] = rest[0][1:]
                            rel += [t for t in rest if t]
                        state = "rel"; continue
                    if ts[0] == "Name":
                        rest = ts[1:]
                        if rest and rest[0].startswith(":"):
                            rest[0] = rest[0][1:]
                        rest = [t for t in rest if t]
                        if state is None:
                            name += rest; state = "name"
                        elif state == "rel":
                            rel += rest
                        continue
                    if state == "name": name += ts
                    elif state == "rel": rel += ts
                    elif state == "house": house.append(s)
                recs.append(dict(page=pno, top=card_top, col=ci, section=sec, supplement=supp,
                                 status=status, marked=marked,
                                 stamp=stamp_text(big, x0, x1, card_top - 2, a["top"] + 12), serial=int(serial),
                                 voter_id=vid, name=" ".join(name), rel_type=rtype,
                                 rel_name=" ".join(rel), house=" ".join(h for h in house if h),
                                 age=age, sex=sex, part_section="", complete=bool(age and sex)))
    recs.sort(key=lambda r: (r["page"], round(r["top"] / 20), r["col"]))
    return recs


# ----------------------------------------------------------------- Layout B
def parse_layout_b(pdf):
    cols = [(0, 195), (195, 382), (382, 600)]
    markers, cards = [], []
    for pno, page in enumerate(pdf.pages, 1):
        big = [c for c in page.chars if is_stamp_char(c) and c["text"].strip()]        # DELETED stamp
        clean = page.filter(lambda o: not is_stamp_char(o))
        # Keep everything above the "Age as on ... Electoral Registration Officer" footer (~top 813):
        # a full last card row on supplement pages ends just past top 800.
        foot = min([w["top"] for w in clean.extract_words() if w["text"] == "Officer"] + [page.height - 25])
        words = [w for w in clean.extract_words() if 35 < w["top"] < foot - 3]
        for l in lines_of(words):
            t = " ".join(w["text"] for w in l)
            if "ADDITIONS LIST" in t: markers.append((pno, l[0]["top"], "comp", "Additions"))
            elif "DELETIONS LIST" in t: markers.append((pno, l[0]["top"], "comp", "Deletions"))
            elif "CORRECTION LIST" in t: markers.append((pno, l[0]["top"], "comp", "Corrections"))
            elif "SUMMARY OF ELECTORS" in t: markers.append((pno, l[0]["top"], "comp", "END"))
            elif l[0]["x0"] < 25 and re.match(r"^\d+\.\S", t) and len(l) <= 3:
                markers.append((pno, l[0]["top"], "sec", t))
        for ci, (x0, x1) in enumerate(cols):
            cur = None
            for l in lines_of([w for w in words if x0 <= w["x0"] < x1]):
                ts = [w["text"] for w in l]
                t2, st, mk = list(ts), "", False
                if t2 and t2[0] == "#": mk = True; t2 = t2[1:]
                if t2 and t2[0] in STATUS and len(t2) >= 2: st = t2[0]; t2 = t2[1:]
                if len(t2) == 1:
                    m = re.fullmatch(r"(\d+)([A-Z].+)", t2[0])      # "38NJW0751991" glued
                    if m: t2 = [m.group(1), m.group(2)]
                if len(t2) == 2 and t2[0].isdigit() and ID_RE.fullmatch(t2[1]):
                    cur = dict(page=pno, top=l[0]["top"], col=ci, status=st, marked=mk,
                               serial=int(t2[0]), voter_id=t2[1], name=[], rel_type="", rel=[],
                               house=[], age="", sex="", state="hdr", stamp="")
                    cards.append(cur); continue
                if cur is None or cur["state"] == "done":
                    continue
                s = " ".join(ts)
                if ts[0] == "Elector's":
                    cur["state"] = "name"; cur["name"] += s.split("Name:", 1)[1].split(); continue
                if ts[0] in REL and "Name:" in s:
                    cur["rel_type"] = REL[ts[0]]; cur["state"] = "rel"
                    cur["rel"] += s.split("Name:", 1)[1].split(); continue
                if ts[0] == "House":
                    cur["state"] = "house"; cur["house"].append(s.split(":", 1)[1].strip() if ":" in s else ""); continue
                if "Age:" in s and cur["state"] != "age":
                    # A wrapped house no. ("D.NO.1-147, MAIN / STREET") can land on the Age line,
                    # and "Sex: .." can sit low enough to form its own line.
                    m = re.search(r"Age:\s*(\d+)", s); cur["age"] = m.group(1) if m else ""
                    m = re.search(r"Sex:\s*(.+)$", s); cur["sex"] = m.group(1).strip() if m else ""
                    extra = re.sub(r"Age:\s*\d*", "", s.split("Sex:")[0]).strip()
                    if extra: cur["house"].append(extra)
                    cur["state"] = "done" if cur["sex"] else "age"
                    cur["stamp"] = stamp_text(big, x0, x1, cur["top"] - 2, l[0]["top"] + 12)
                    continue
                if cur["state"] == "age":
                    m = re.search(r"Sex:\s*(.+)$", s)
                    if m: cur["sex"] = m.group(1).strip()
                    else: cur["house"].append(s)
                    cur["state"] = "done" if m else "age"
                    continue
                if cur["state"] == "name": cur["name"] += ts
                elif cur["state"] == "rel": cur["rel"] += ts
                elif cur["state"] == "house": cur["house"].append(s)
    markers.sort()
    out = []
    for c in cards:
        comp, sec = "Main Roll", ""
        for p, t, k, v in markers:
            if (p, t) < (c["page"], c["top"] - 1):
                if k == "comp": comp = v
                else: sec = v
        if comp == "END":
            continue
        out.append(dict(page=c["page"], top=c["top"], col=c["col"], section=comp, supplement="1",
                        part_section=sec, status=c["status"], marked=c["marked"], stamp=c["stamp"],
                        serial=c["serial"], voter_id=c["voter_id"], name=" ".join(c["name"]),
                        rel_type=c["rel_type"], rel_name=" ".join(c["rel"]),
                        house=" ".join(h for h in c["house"] if h), age=c["age"], sex=c["sex"],
                        complete=c["state"] == "done" and bool(c["age"] and c["sex"])))
    return out


# ----------------------------------------------------------------- Summary page (expected totals)
def read_net_summary(pdf):
    """Net electors (male, female, other, total) from the 'Net Elector(s)...' row of the last summary page."""
    for page in reversed(pdf.pages):
        ws = page.extract_words()
        net = [w for w in ws if w["text"] == "Net" and w["x0"] < 60]
        if not net:
            continue
        n = net[-1]
        nums = sorted([w for w in ws if n["top"] - 15 < w["top"] < n["top"] + 25
                       and w["x0"] > 330 and w["text"].isdigit()], key=lambda w: w["x0"])
        if len(nums) >= 4:
            return [int(w["text"]) for w in nums[-4:]]
    return None


# ----------------------------------------------------------------- Build final list + validation
def build(recs, expected_net):
    deleted = {r["serial"]: r for r in recs if r["section"] == "Deletions"}
    corr = {r["serial"]: r for r in recs if r["section"] == "Corrections"}
    base = sorted([r for r in recs if r["section"] in ("Main Roll", "Additions")], key=lambda r: r["serial"])
    listed = set(deleted)
    # A card stamped "DELETED" is a deleted voter even when the PDF has no matching deletion-list entry.
    stamped_only = []
    for r in base:
        if is_deleted_stamp(r["stamp"]) and r["serial"] not in deleted:
            deleted[r["serial"]] = dict(r, delete_reason="Card stamped DELETED")
            stamped_only.append(r["serial"])
    live = []
    for r in base:
        if r["serial"] in deleted:
            continue
        r = dict(r)
        r["source"] = "Mother Roll" if r["section"] == "Main Roll" else f"Addition - Supplement {r['supplement'] or 1}"
        if r["serial"] in corr:
            for k in FIELDS:
                r[k] = corr[r["serial"]][k]
            r["source"] += " (corrected)"
        live.append(r)

    issues = []
    serials = [r["serial"] for r in base]
    if serials != list(range(1, len(serials) + 1)):
        issues.append(f"Serial numbers not continuous: missing {sorted(set(range(1, max(serials)+1)) - set(serials))}")
    for r in recs:
        bad = [k for k in ("name", "rel_name", "house", "age", "sex", "rel_type") if not r[k]]
        if not r["complete"]: bad.append("incomplete card")
        if r["age"] and not (18 <= int(r["age"]) <= 120): bad.append("age out of range")
        if r["sex"] not in ("Male", "Female", "Third Gender", "Other"): bad.append("sex")
        if not ID_STRICT.fullmatch(r["voter_id"]): bad.append("voter_id format")
        if bad:
            issues.append(f"Serial {r['serial']} ({r['section']}): check {', '.join(bad)}")
    for s in listed:
        if s not in {b["serial"] for b in base}:
            issues.append(f"Deleted serial {s} not found in roll")
    stamped = {r["serial"] for r in base if is_deleted_stamp(r["stamp"])}
    if stamped and listed and listed - stamped:
        issues.append(f"In deletion list but card not stamped DELETED: {sorted(listed - stamped)}")
    ids = Counter(r["voter_id"] for r in live)
    issues += [f"Duplicate voter ID in final list: {i}" for i, c in ids.items() if c > 1]
    k = Counter(r["sex"] for r in live)
    got = [k["Male"], k["Female"], len(live) - k["Male"] - k["Female"], len(live)]
    if expected_net and got != expected_net:
        issues.append(f"Net totals {got} != PDF summary {expected_net}")
    if not expected_net:
        issues.append("Could not read PDF summary page totals")
    return live, list(deleted.values()), corr, got, issues


def age_val(a):
    """Age as a number for Excel; a missing/garbled age stays as text (already flagged in issues)."""
    a = str(a or "").strip()
    return int(a) if a.isdigit() else a


def hn(h):
    return int(h) if h.isdigit() and not h.startswith("0") else h


def write_excel(path, live, deleted, corr, got, expected, issues):
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "Voter List"
    ws.append(["S.No", "Voter ID", "Name", "Guardian Name", "H.No.", "Gender", "Age",
               "Relation", "Roll Serial No.", "Section", "Source"])
    for i, r in enumerate(live, 1):
        ws.append([i, r["voter_id"], r["name"], r["rel_name"], hn(r["house"]), r["sex"],
                   age_val(r["age"]), r["rel_type"], r["serial"], r.get("part_section", ""), r["source"]])
    ws2 = wb.create_sheet("Deleted Voters")
    ws2.append(["Roll Serial No.", "Voter ID", "Name", "Guardian Name", "H.No.", "Gender", "Age", "Relation", "Reason"])
    for r in sorted(deleted, key=lambda r: r["serial"]):
        ws2.append([r["serial"], r["voter_id"], r["name"], r["rel_name"], hn(r["house"]), r["sex"],
                    age_val(r["age"]), r["rel_type"], delete_reason(r)])
    ws3 = wb.create_sheet("Summary")
    ws3.append(["Check", "Male", "Female", "Other", "Total", "Result"])
    ws3.append(["Extracted (net)", *got, ""])
    ws3.append(["PDF summary page (net)", *(expected or ["?"] * 4), "OK" if expected == got else "NOT OK"])
    ws3.append([])
    ws3.append(["Corrections applied: " + (", ".join(str(s) for s in sorted(corr)) or "none")])
    ws3.append(["Validation issues: " + ("none" if not issues else str(len(issues)))])
    for x in issues:
        ws3.append([x])
    for w in (ws, ws2, ws3):
        for c in w[1]:
            c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="1F4E78")
            c.alignment = Alignment(horizontal="center")
        w.freeze_panes = "A2"
        for col in w.columns:
            L = max([len(str(x.value or "")) for x in col if not (w is ws3 and x.row > 3)] + [6])
            w.column_dimensions[col[0].column_letter].width = min(L + 2, 45)
    ws.auto_filter.ref = ws.dimensions
    wb.save(path)


def process(pdf_path, out_dir):
    with pdfplumber.open(pdf_path) as pdf:
        layout = detect_layout(pdf)
        recs = parse_layout_a(pdf) if layout == "A" else parse_layout_b(pdf)
        expected = read_net_summary(pdf)
    live, deleted, corr, got, issues = build(recs, expected)
    base = os.path.splitext(os.path.basename(pdf_path))[0]
    xlsx = os.path.join(out_dir, base + ".xlsx")
    write_excel(xlsx, live, deleted, corr, got, expected, issues)
    with open(os.path.join(out_dir, base + ".json"), "w", encoding="utf-8") as f:
        json.dump({"layout": layout, "expected_net": expected, "extracted_net": got,
                   "issues": issues, "records": recs}, f, indent=1, ensure_ascii=False)
    status = "OK" if (expected == got and not issues) else "NEEDS REVIEW"
    print(f"{status:12} {base}: layout {layout}, {len(live)} voters, {len(deleted)} deleted, "
          f"{len(corr)} corrected, net {got} vs PDF {expected}, issues {len(issues)}")
    for x in issues:
        print("    -", x)
    return status


if __name__ == "__main__":
    args = sys.argv[1:]
    out = "."
    if "--out" in args:
        i = args.index("--out"); out = args[i + 1]; args = args[:i] + args[i + 2:]
    os.makedirs(out, exist_ok=True)
    if not args:
        sys.exit(__doc__)
    results = [process(p, out) for p in args]
    sys.exit(0 if all(r == "OK" for r in results) else 1)
