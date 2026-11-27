# Electoral Roll PDF → Excel Extractor — Complete Build Specification

> **One-file handover.** This document contains everything needed to build, verify and extend a tool that converts Indian Electoral Roll PDFs into Excel: the input layouts, every extraction rule and edge case found so far, the business rules, the Excel output format, the verification checklist, LLM prompts (any provider), test data with expected results, and a **complete, tested reference implementation** (Section 12).
>
> Give this whole file to any LLM (ChatGPT, Claude, Gemini, Llama, …) together with the instruction in Section 9.1 and it has the full context to build or change the tool.

---

## 1. Goal and accuracy principle

**Input:** an Electoral Roll PDF (one polling-station "Part") that has a text layer.
**Output:** one `.xlsx` per PDF with the final voter list, deleted voters and a verification summary.

**Accuracy principle: the LLM never reads the voter data first.**

1. **Deterministic extraction** (Python + `pdfplumber`) reads the PDF's embedded text. That text is exactly what was printed, so nothing is guessed and nothing is "hallucinated".
2. **Deterministic verification** compares the extracted counts with the PDF's own summary page and runs field checks (Section 7).
3. **LLM verification (optional, any provider)** compares each card's image with the extracted values and reports mismatches. It **never edits data silently**. Anything it flags goes to a human-review list.
4. **LLM fallback** is used only for a *new, unknown layout*. It helps write a new parser (Section 9.4) rather than replacing the parser.

Why not "LLM reads the PDF": LLMs can drop rows, merge cards, misread IDs (0↔O, 1↔I), or invent plausible names. On 400+ cards per PDF, even 99.5% accuracy means about 2 wrong voters per file. The text layer gives 100%.

---

## 2. Architecture

```
PDF ──► detect_layout() ──► parse_layout_A / parse_layout_B ──► raw records (every card incl. supplements)
                                                                        │
                     read_net_summary() (PDF's own totals) ─────────────┤
                                                                        ▼
                                                     build(): remove deletions, apply corrections
                                                                        │
                                                     validate(): Section 7 checks ──► issues[]
                                                                        │
                                   (optional) LLM card-image verification ──► mismatches[]
                                                                        ▼
                                        Excel (3 sheets) + JSON audit file + console status OK / NEEDS REVIEW
```

**Tech:** Python 3.9+, `pdfplumber` (text with coordinates), `openpyxl` (Excel). Optional: `pypdfium2`/pdfplumber `.to_image()` for card crops sent to an LLM.

**Delivery options** (same core code):
- CLI script (Section 12), works now.
- Desktop: wrap with PyInstaller → `extract_roll.exe`; add a Tkinter "choose folder" dialog.
- Web: FastAPI/Flask endpoint that takes an uploaded PDF and returns the xlsx. Or port to JavaScript with `pdf.js` (`getTextContent()` gives the same items with x/y positions) to run fully in the browser.

---

## 3. PDF structure (all layouts)

Every roll PDF has these parts, in order:

| Part | Content | Use |
|---|---|---|
| Cover page | State, Assembly Constituency (AC), Part No., polling station, starting/ending serial, counts | metadata |
| Map / photo pages | images only | skip |
| **Mother roll** | voter cards, **3 per row**, ~10 rows per page, serials 1…N | main data |
| **Supplement(s)** | *Additions* (new serials N+1…), *Deletions* (status letter + original serial), *Corrections* (original serial with new values) | apply |
| **Summary page** | Mother roll, Additions, Deletions and **Net Electors** (Male / Female / Other / Total) | verification |

Each voter card contains: **serial no., voter ID (EPIC), elector name, relation type + relative's name, house no., age, sex.**

Page geometry (A4, 595 × 841 pt). The card columns are at x ≈ `0–195`, `195–385`, `385–600`. Page header is above y≈40 and the footer below y≈800.

---

## 4. Supported layouts

### 4.1 Layout A: "ELECTORAL ROLL 2014" (e.g. Delhi AC-40 Part 13)

```
┌───────────────┐
│       1       │                SJE1692481        ← serial (boxed)  + voter ID
Name :      Sobhit Pandey                          ← "Name :" label
Father's                                           ← relation label on its own line…
Name        : Sanjeev Pandey                       ← …relative's value on the "Name" line (":" may be glued: ":Sanjeev")
House No :  15
Age : 19            Sex : Male
```
Detection: text contains `Name :` / `House No` and **not** `Elector's Name`.
Supplement headers: `Supplement No. : 1`, `1 - List of Additions`, `2 - List of Deletions`, `3. List of Corrections`. Supplement II may start its additions **without** a "List of Additions" line, so treat the start of each supplement as Additions.
Deletion cards: header starts with a status letter: `S  222  SJE1651918`.
Modified cards in the mother roll: voter ID prefixed with `#` (e.g. `# SJE1651883`).

### 4.2 Layout B: "Non Photo Electoral Roll - 2017" (e.g. Andhra Pradesh AC-003 Part 51, AC-014 Part 3)

```
  1 NJW0724237                                     ← serial + voter ID on one line
Elector's Name: LODAGALA NAGAMMA
Husband's Name: SRINU                              ← "Name:" may be glued: "Name:SRINU"
House No:        00
Age: 23      Sex: Female
```
Detection: text contains `Elector's Name`.
Components: `Component - I : ADDITIONS LIST`, `Component - II : DELETIONS LIST`, `Component - III : CORRECTION LIST`.
Section markers inside the part: `1.Karlapudi,Karlapudi`, `2..,.` (left edge, x<25).
**Deleted cards in the mother roll carry a big diagonal "DELETED" stamp.** Each letter is a separate character of font size ≈ 20 (normal text is 7). These letters must be **removed before reading words**, or they get mixed into names (e.g. "AMMANNA" became "AMMANNDA").
Deletion-list headers may have serial and ID **glued**: `E  38NJW0751991`.
Modified cards: `#` before the serial (`#  8 NJW1000066`).

---

## 5. Field extraction rules and edge cases (all observed in real files)

| # | Rule / edge case | Example | Handling |
|---|---|---|---|
| 1 | Group words into lines by `top` within **±3.5 pt**. Values sit 1–2 pt lower than labels. | label top 90, value 92 | same line |
| 2 | **Names wrap** onto following lines | `THIRUPATHIRAO` / `TALAGANA` | append continuation lines to the current field until the next label |
| 3 | Layout A: elector name wraps onto the *relation-label* line with no `:` | `Father's  Singh` | words on the relation line **before** any `:` belong to the elector name |
| 4 | Layout A: relative's name wraps after the `Name :` line | `Manohar Prasad` / `Chamoli` | continuation → relative |
| 5 | Layout A: relation value on a line with no colon | `Husband's :` / `Name  Raju Saran` | words after `Name` → relative |
| 6 | `:` glued to the value | `:Sanjeev`, `Name:SRINU` | strip the leading `:`, split on `Name:` |
| 7 | **House no. wraps onto the Age line** | `167KBLOCKSCAVERSE` … `Age : 26  CTO  Sex : Female` | text between age and `Sex` → append to house: `167KBLOCKSCAVERSE CTO` |
| 8 | House no. with leading zeros | `00`, `0000`, `0-0` | keep as **text**, never convert to number |
| 9 | Numeric house no. | `15`, `188` | store as number (only if no leading zero) |
| 10 | Voter ID formats | `SJE1692481`, `AP010030261033`, `DL/01/002/024045`, `DEL1002102` | keep exactly as printed; strip a leading `#` |
| 11 | `#` marker | `# SJE1651883`, `# 8` | record `marked=True`; strip from the ID; the card **must** appear in Corrections |
| 12 | Status letter before deletion serial | `S`, `E`, `R`, `M`, `Q` | S=Shifted, E=Expired, M=Missing, Q=Disqualified, R=Duplicate |
| 13 | Glued serial+ID | `38NJW0751991` | regex `^(\d+)([A-Z].+)$` |
| 14 | Big-font stamp letters | `D E L E T E D` (size ≈ 20) | filter chars with `size > 15` from text; read them separately as `stamp` |
| 15 | Footer "Age as on 01-01-2014" contains the word `Age` | footer y ≈ 813 | ignore words with `top ≥ 800` |
| 16 | Name as printed, mixed case | `Gantam BangaraMma`, `Vakada Ramanamurty (S)` | keep exactly as printed, no case changes |
| 17 | Odd-looking but printed data | serial 4 SP30051 "MADHAVARAO KATA", Sex: Female | **keep as printed**; never "fix" data |
| 18 | Relation types | Father's, Husband's, Mother's, Other's, Wife's, Guardian's | map to Father / Husband / Mother / Other / Wife / Guardian |

---

## 6. Business rules

1. **Final list = mother roll + additions − deletions**, ordered by original serial.
2. **Deletions**: remove the serial from the final list. Put it in the *Deleted Voters* sheet with the reason (status letter → text).
3. **Corrections**: the correction card has the same serial. **Replace all fields** with the corrected values and mark Source "(corrected)". (Example: SP30051 serial 8, House `0` → `3-1`.)
4. S.No in Excel = running number 1…N of the final list. "Roll Serial No." = the number printed on the card.
5. Never change spelling, case or values. Output = what is printed (after applying corrections).

---

## 7. Verification (must all pass → status **OK**, else **NEEDS REVIEW**)

| Check | Rule |
|---|---|
| V1 Net totals | Extracted net Male / Female / Other / Total **= Summary page "Net Electors" row** (read automatically: numeric tokens with x>330 within ±20 pt of the `Net Elector(s)` line, last 4 by x) |
| V2 Serial continuity | Mother roll + additions serials are exactly 1…N, no gaps, no duplicates |
| V3 Card completeness | every card has ID, name, relation type, relative, house, age, sex; Age line was reached |
| V4 Age | integer 18–120 |
| V5 Sex | Male / Female / Third Gender / Other |
| V6 Voter ID format | `[A-Z]{3}\d{7}` or `AP\d{12}` or `[A-Z]{2}/\d{2}/\d{3}/\d{6}` (add new formats deliberately) |
| V7 Deletions exist | each deleted serial exists in the roll |
| V8 Stamps = deletions | (Layout B) set of DELETED-stamped serials == deletion-list serials |
| V9 `#` marks | every `#`-marked card appears in Corrections |
| V10 No duplicate IDs | in the final list |
| V11 Section counts (recommended) | mother roll / additions / deletions counts per gender = summary rows I, II, III |
| V12 LLM visual check (optional) | Section 8 |

The JSON audit file (`<name>.json`) stores every raw record with page, column and y-position, so any value can be traced back to its location in the PDF.

---

## 8. LLM verification layer (provider-agnostic)

### 8.1 Adapter interface: plug in any LLM

```python
class LLM:
    def complete(self, system: str, user_text: str, images: list[bytes] = ()) -> str:
        """Return the model's text reply. Implement once per provider."""
        raise NotImplementedError

# Implementations: OpenAIAdapter, AnthropicAdapter, GeminiAdapter, OllamaAdapter …
# Select with config:  LLM_PROVIDER=openai|anthropic|gemini|ollama, LLM_MODEL=..., API key via env var.
# Use temperature 0. Require a JSON-only reply and validate it against the schema below; retry once on invalid JSON.
```

### 8.2 Card image crop (tested)

```python
COLS = {0: (0, 195), 1: (195, 385), 2: (385, 600)}
def card_png(pdf, rec, path):
    page = pdf.pages[rec["page"] - 1]
    x0, x1 = COLS[rec["col"]]
    page.crop((max(x0, 5), rec["top"] - 6, min(x1, 590), rec["top"] + 72)).to_image(resolution=200).save(path)
```

### 8.3 Verification prompt (send image + extracted JSON, batch up to 9 cards per call)

**System:**
```
You are a meticulous data auditor. You compare voter-card images from an Indian electoral roll
with extracted data. You never guess: if text is unreadable, say "unreadable". Output JSON only.
```
**User:**
```
For each card image, compare the image with the extracted record that has the same serial.
Check: serial, voter_id, name, relation type, relative name, house no, age, sex.
Rules: compare character by character; case and spacing differences count as mismatches;
a name wrapped onto two lines in the image is one value joined with a single space;
big diagonal "DELETED" stamp letters are NOT part of any field.
Return: {"cards":[{"serial":<int>,"status":"match"|"mismatch"|"unreadable",
"mismatches":[{"field":"name","extracted":"...","image":"..."}]}]}
Extracted records: <JSON array>
```
**Policy:** any `mismatch` or `unreadable` → add to a "Review" sheet with page number and the card image. Never auto-overwrite the text-layer value. The text layer is authoritative and the LLM is a second reader.

**Cost control:** verify 100% of cards in Deletions / Corrections / `#`-marked / wrapped-name cards, and a random sample (e.g. 10%) of the rest. Use 100% if "verify everything" is required.

---

## 9. Prompts for building / extending the tool with an LLM

### 9.1 Build the tool
```
You are a senior Python developer. Using the attached specification (Sections 1–12) build
<CLI | Windows .exe with folder picker | FastAPI web app>. Reuse the reference implementation in
Section 12 unchanged for extraction and validation; only add the wrapper/UI. Then run it on the
test PDFs and confirm the results equal Section 10 exactly. Do not change extraction rules
without adding a new test case.
```

### 9.2 Add batch processing
```
Extend the tool to process every PDF in a folder (recursively), write one xlsx per PDF, and a
master "Batch_Report.xlsx" listing file, layout, AC, Part, voters, deleted, corrected,
net extracted vs PDF, status (OK / NEEDS REVIEW) and issues.
```

### 9.3 Add the LLM verification layer
```
Implement Section 8: an LLM adapter interface with OpenAI, Anthropic, Gemini and Ollama
implementations selected by environment variables, card cropping, batched verification with the
given prompt and JSON schema, and a "Review" sheet in the Excel output. The text-layer data must
never be overwritten by LLM output.
```

### 9.4 Support a new (unknown) layout
```
Here is `pdftotext -layout` output of 2 pages of a new electoral roll layout, plus a word dump
(x0, top, text, font size) from pdfplumber. Write parse_layout_<X>(pdf) returning records with
exactly the fields used in Section 12 (page, top, col, section, supplement, part_section, status,
marked, stamp, serial, voter_id, name, rel_type, rel_name, house, age, sex, complete).
Add detection to detect_layout(). Handle wrapping, glued tokens and stamps as in Section 5.
All Section 7 checks must pass against this PDF's summary page.
```

### 9.5 Scanned PDFs (no text layer). Accuracy is NOT guaranteed.
```
The PDF has no text layer. Render each page at 300 dpi, crop cards using the grid
(3 columns × ~10 rows), and extract each card with a vision LLM into the record JSON.
Run every Section 7 check. Run extraction twice (two different models or two passes) and send
any card where the two disagree to human review.
```

---

## 10. Test data and expected results (regression suite)

| PDF | Layout | Mother roll M/F/T | Additions | Deletions | Corrections | **Net M / F / O / T** | Status |
|---|---|---|---|---|---|---|---|
| `SAMPLE_A0400013.pdf`: Delhi AC-40 New Delhi, Part 13, 2014 | A | 219 / 153 / 372 | 30 (Supp I: 5, Supp II: 25) | 4 (serials 62 R, 222 S, 223 S, 225 S) | 5 (51, 278, 217, 383, 384, no value changes) | **234 / 164 / 0 / 398** | OK |
| `SP30051.pdf`: AP AC-003 Tekkali, Part 51, 2017 | B | 207 / 188 / 395 | 1 (serial 396) | 14 (11 E, 2 R, 1 S) | 2 (8: house 0→3-1; 344: name case) | **199 / 183 / 0 / 382** | OK |
| `DP00001.pdf`: AP AC-014 Bobbili, Part 3, 2017 | B | 243 / 250 / 493 | 3 | 0 | 0 | **246 / 250 / 0 / 496** | OK |

**Golden records** (must match exactly):

| File | Roll Sl | Voter ID | Name | Relation | Guardian | H.No. | Age | Sex | Tests |
|---|---|---|---|---|---|---|---|---|---|
| A0400013 | 1 | SJE1692481 | Sobhit Pandey | Father | Sanjeev Pandey | 15 | 19 | Male | basic |
| A0400013 | 182 | SJE1786671 | Aalo Devi | Husband | Virendra Kumar Yadav | 167KBLOCKSCAVERSE CTO | 26 | Female | house wrap onto Age line |
| A0400013 | 217 | SJE0090225 | Subhash Chandra Singh | Father | R N Singh | 183 | 56 | Male | `#` marker, name wrap onto relation line |
| A0400013 | 402 | SJE1883023 | Divyanshi Chamoli | Father | Manohar Prasad Chamoli | 155 | 18 | Female | relative wrap |
| A0400013 | 19 | DL/01/002/024045 | K S Rawat | Father | B S Rawat | 104 | 39 | Male | old ID format |
| SP30051 | 2 | NJW0778870 | THIRUPATHIRAO TALAGANA | Mother | ADILAKSHMI TALAGANA | 00 | 22 | Male | both names wrap, text house no |
| SP30051 | 8 | NJW1000066 | NARSINGARAO BELAMARA | Father | KANTAYYA BELAMARA | 3-1 | 63 | Male | correction applied |
| SP30051 | 374 | NJW0555623 | NEYYALA AMMANNA | Father | GOVINDU | 1-86 | 26 | Female | DELETED stamp: must NOT read "AMMANNDA"; excluded (S) |
| SP30051 | 38 | NJW0751991 | KONCHADA MANMADHAR | Father | RAMANNA | 1-10 | 78 | Male | glued "38NJW…", deleted (E) |
| DP00001 | 4 | YKS0770728 | ROHINI DHORA SENDRAPU | Father | RAJU DHORA SENDRAPU | 0000 | 25 | Male | wraps, leading-zero house |

Run: `python extract_roll.py SAMPLE_A0400013.pdf SP30051.pdf DP00001.pdf --out out` → all three lines print `OK`, exit code 0.

---

## 11. Excel output format

**Sheet "Voter List"** (frozen header, autofilter):
`S.No | Voter ID | Name | Guardian Name | H.No. | Gender | Age | Relation | Roll Serial No. | Section | Source`
- Source = `Mother Roll` / `Addition - Supplement N`, plus ` (corrected)` if a correction was applied.

**Sheet "Deleted Voters":** `Roll Serial No. | Voter ID | Name | Guardian Name | H.No. | Gender | Age | Relation | Reason`

**Sheet "Summary":** extracted net totals vs PDF summary-page totals, `OK` / `NOT OK`, list of corrections applied, list of validation issues.

**Optional sheet "Review"** (with LLM layer): serial, page, field, extracted, LLM reading, card image.

**Audit file** `<pdf-name>.json`: layout, expected/extracted totals, issues, every raw record with page/col/top.

---

## 12. Reference implementation (tested: all three test PDFs → OK, output identical to hand-verified files)

Save as `extract_roll.py`. Install: `pip install pdfplumber openpyxl`.

```python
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
        words = page.extract_words()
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
                                 status=status, marked=marked, stamp="", serial=int(serial),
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
        big = [c for c in page.chars if c["size"] > 15 and c["text"].strip()]          # DELETED stamp
        clean = page.filter(lambda o: not (o.get("object_type") == "char" and o.get("size", 0) > 15))
        words = [w for w in clean.extract_words() if 35 < w["top"] < 800]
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
                if ts[0].startswith("Age:"):
                    m = re.search(r"Age:\s*(\d+)", s); cur["age"] = m.group(1) if m else ""
                    m = re.search(r"Sex:\s*(.+)$", s); cur["sex"] = m.group(1).strip() if m else ""
                    cur["state"] = "done"
                    bc = sorted([c for c in big if x0 <= c["x0"] < x1 and cur["top"] - 2 <= c["top"] <= l[0]["top"] + 5],
                                key=lambda c: c["x0"])
                    cur["stamp"] = "".join(c["text"] for c in bc)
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
                        complete=c["state"] == "done"))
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
    for s, r in deleted.items():
        if s not in {b["serial"] for b in base}:
            issues.append(f"Deleted serial {s} not found in roll")
    stamped = {r["serial"] for r in recs if r["stamp"]}
    if stamped and stamped != set(deleted):
        issues.append(f"DELETED stamps {sorted(stamped)} != deletion list {sorted(deleted)}")
    ids = Counter(r["voter_id"] for r in live)
    issues += [f"Duplicate voter ID in final list: {i}" for i, c in ids.items() if c > 1]
    k = Counter(r["sex"] for r in live)
    got = [k["Male"], k["Female"], len(live) - k["Male"] - k["Female"], len(live)]
    if expected_net and got != expected_net:
        issues.append(f"Net totals {got} != PDF summary {expected_net}")
    if not expected_net:
        issues.append("Could not read PDF summary page totals")
    return live, list(deleted.values()), corr, got, issues


def hn(h):
    return int(h) if h.isdigit() and not h.startswith("0") else h


def write_excel(path, live, deleted, corr, got, expected, issues):
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "Voter List"
    ws.append(["S.No", "Voter ID", "Name", "Guardian Name", "H.No.", "Gender", "Age",
               "Relation", "Roll Serial No.", "Section", "Source"])
    for i, r in enumerate(live, 1):
        ws.append([i, r["voter_id"], r["name"], r["rel_name"], hn(r["house"]), r["sex"],
                   int(r["age"]), r["rel_type"], r["serial"], r.get("part_section", ""), r["source"]])
    ws2 = wb.create_sheet("Deleted Voters")
    ws2.append(["Roll Serial No.", "Voter ID", "Name", "Guardian Name", "H.No.", "Gender", "Age", "Relation", "Reason"])
    for r in sorted(deleted, key=lambda r: r["serial"]):
        ws2.append([r["serial"], r["voter_id"], r["name"], r["rel_name"], hn(r["house"]), r["sex"],
                    int(r["age"]), r["rel_type"], STATUS.get(r["status"], r["status"])])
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
```

---

## 13. Known limitations and how to handle them

| Limitation | Handling |
|---|---|
| Scanned / image-only PDFs | `detect_layout` stops with a message. Use 9.5 (OCR/vision with double extraction + human review). Do not promise 100%. |
| New state/year layout | Detection fails or V1/V3 fail → status NEEDS REVIEW. Add a parser with prompt 9.4 and add its PDF to Section 10. |
| Column boundaries differ | Derive columns from x-positions of the `Name`/`Elector's` labels instead of fixed values. |
| Regional-language rolls (Hindi, Telugu …) | Text may use legacy (non-Unicode) fonts and extract as garbage. Check a sample first; may need font mapping or OCR. |
| Third gender | Supported in totals as "Other"; verify the label text in new layouts. |
| Multiple supplements in Layout B | Currently all tagged "1". Read `Supplement No. : N` the same way as Layout A. |

---

## 14. Definition of done

- [ ] All Section 10 PDFs → `OK`, golden records identical.
- [ ] Every output has 3 sheets and the JSON audit file.
- [ ] Any failed check → `NEEDS REVIEW`, never a silent pass.
- [ ] LLM layer (if built) only *flags*, never overwrites.
- [ ] Each new layout ships with its own test PDF + expected totals.
