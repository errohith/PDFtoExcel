"""
core.py - orchestration layer shared by the batch CLI and the web app.

Extraction and validation come unchanged from the reference implementation in
extract_roll.py (spec Section 12). This module only adds:
  * cover-page metadata (state, AC, part, year) for reports,
  * a structured result object instead of console printing,
  * the master Batch_Report.xlsx (spec Section 9.2).
"""
from __future__ import annotations

import json
import os
import re
from dataclasses import asdict, dataclass, field

import openpyxl
import pdfplumber
from openpyxl.styles import Alignment, Font, PatternFill

import extract_roll as er


@dataclass
class Result:
    file: str                      # input path
    status: str = "FAILED"         # OK | NEEDS REVIEW | FAILED
    layout: str = ""
    state: str = ""
    ac: str = ""
    part: str = ""
    year: str = ""
    voters: int = 0
    deleted: int = 0
    corrected: int = 0
    extracted_net: list | None = None
    pdf_net: list | None = None
    issues: list = field(default_factory=list)
    xlsx: str = ""                 # output paths (empty on failure)
    json: str = ""
    error: str = ""

    @property
    def name(self) -> str:
        return os.path.splitext(os.path.basename(self.file))[0]

    def to_dict(self) -> dict:
        d = asdict(self)
        d["name"] = self.name
        return d


# ----------------------------------------------------------------- cover-page metadata
def read_metadata(pdf) -> dict:
    """Best-effort State / AC / Part / Year from the cover page. Used for reporting only."""
    text = pdf.pages[0].extract_text() or ""
    meta = {"state": "", "ac": "", "part": "", "year": ""}

    m = re.search(r"Year of Revision\s*:\s*(\d{4})", text) or re.search(r"ROLL\s*-?\s*(\d{4})", text, re.I)
    if m:
        meta["year"] = m.group(1)

    # Layout A: "ELECTORAL ROLL 2014, STATE- (U05) DELHI" / "40 - NEW DELHI, GEN Part No. - 13"
    m = re.search(r"STATE\s*-\s*(?:\([^)]*\)\s*)?(.+)", text)
    if m:
        meta["state"] = m.group(1).strip()
    m = re.search(r"^\s*(\d+)\s*-\s*(.+?),\s*\w+\s+Part No\.\s*-\s*(\d+)", text, re.M)
    if m:
        meta["ac"] = f"{m.group(1)} - {m.group(2).strip()}"
        meta["part"] = m.group(3)

    # Layout B: "State - Andhra Pradesh" / "...Reservation Status of 003 Tekkali" / "Assembly Constituency : GENERAL 51"
    if not meta["state"]:
        m = re.search(r"^State\s*-\s*(.+)$", text, re.M)
        if m:
            meta["state"] = m.group(1).strip()
    if not meta["ac"]:
        m = re.search(r"Reservation Status of\s+(\d+)\s+(.+)$", text, re.M)
        if m:
            meta["ac"] = f"{m.group(1)} - {m.group(2).strip()}"
    if not meta["part"]:
        m = re.search(r"Assembly Constituency\s*:\s*\w+\s+(\d+)", text)
        if m:
            meta["part"] = m.group(1)
    return meta


# ----------------------------------------------------------------- Excel output
VOTER_COLS = ["S.No", "Voter ID", "Name", "Guardian Name", "H.No.", "Gender", "Age"]
WIDTHS = [7, 18, 32, 32, 14, 9, 6]


def write_excel(path, live):
    """One sheet, exactly the 7 required columns. Deleted voters, corrections and the
    totals check are kept in the .json audit file and the batch report, not in the xlsx."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Voter List"
    ws.append(VOTER_COLS)
    for i, r in enumerate(live, 1):
        ws.append([i, r["voter_id"], r["name"], r["rel_name"], er.hn(r["house"]), r["sex"], int(r["age"])])
    head_fill = PatternFill("solid", fgColor="1F4E78")
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 22
    for col, w in zip("ABCDEFG", WIDTHS):
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows(min_row=2):
        for idx in (0, 4, 5, 6):          # S.No, H.No., Gender, Age centred
            row[idx].alignment = Alignment(horizontal="center")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    wb.save(path)


# ----------------------------------------------------------------- single file
def extract(pdf_path: str) -> dict:
    """Parse one PDF with the reference extractor. Raises ValueError for unsupported PDFs."""
    with pdfplumber.open(pdf_path) as pdf:
        meta = read_metadata(pdf)
        try:
            layout = er.detect_layout(pdf)
        except SystemExit as e:          # reference code signals unsupported PDFs this way
            raise ValueError(str(e)) from None
        recs = er.parse_layout_a(pdf) if layout == "A" else er.parse_layout_b(pdf)
        expected = er.read_net_summary(pdf)
    live, deleted, corr, got, issues = er.build(recs, expected)
    return dict(meta=meta, layout=layout, recs=recs, expected=expected, live=live,
                deleted=deleted, corr=corr, got=got, issues=issues)


def process_file(pdf_path: str, out_dir: str, out_name: str | None = None) -> Result:
    """Run the full pipeline on one PDF. Never raises; failures come back as status FAILED."""
    res = Result(file=pdf_path)
    try:
        x = extract(pdf_path)
        meta, layout, recs, expected = x["meta"], x["layout"], x["recs"], x["expected"]
        live, deleted, corr, got, issues = x["live"], x["deleted"], x["corr"], x["got"], x["issues"]

        os.makedirs(out_dir, exist_ok=True)
        base = out_name or res.name
        xlsx = os.path.join(out_dir, base + ".xlsx")
        jpath = os.path.join(out_dir, base + ".json")
        write_excel(xlsx, live)
        with open(jpath, "w", encoding="utf-8") as f:
            json.dump({"layout": layout, "metadata": meta, "expected_net": expected,
                       "extracted_net": got, "issues": issues, "corrected_serials": sorted(corr),
                       "deleted_voters": [{**d, "reason": er.STATUS.get(d["status"], d["status"])}
                                          for d in sorted(deleted, key=lambda d: d["serial"])],
                       "records": recs},
                      f, indent=1, ensure_ascii=False)

        res.layout, res.voters, res.deleted, res.corrected = layout, len(live), len(deleted), len(corr)
        res.extracted_net, res.pdf_net, res.issues = got, expected, issues
        res.xlsx, res.json = xlsx, jpath
        res.state, res.ac, res.part, res.year = meta["state"], meta["ac"], meta["part"], meta["year"]
        res.status = "OK" if (expected == got and not issues) else "NEEDS REVIEW"
    except Exception as e:  # noqa: BLE001 - one bad PDF must not stop a batch
        res.status, res.error = "FAILED", f"{type(e).__name__}: {e}"
        res.issues = [res.error]
    return res


# ----------------------------------------------------------------- batch report
HEADERS = ["File", "Layout", "State", "AC", "Part", "Year", "Voters", "Deleted", "Corrected",
           "Net Extracted (M/F/O/T)", "Net PDF (M/F/O/T)", "Status", "Issues"]
FILLS = {"OK": "C6EFCE", "NEEDS REVIEW": "FFEB9C", "FAILED": "FFC7CE"}


def _fmt(n):
    return " / ".join(map(str, n)) if n else "?"


def write_batch_report(path: str, results: list[Result]) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Batch Report"
    ws.append(HEADERS)
    for r in results:
        ws.append([os.path.basename(r.file), r.layout, r.state, r.ac, r.part, r.year,
                   r.voters, r.deleted, r.corrected, _fmt(r.extracted_net), _fmt(r.pdf_net),
                   r.status, "; ".join(r.issues) or "none"])
        ws.cell(ws.max_row, HEADERS.index("Status") + 1).fill = PatternFill("solid", fgColor=FILLS[r.status])
    ok = sum(r.status == "OK" for r in results)
    ws.append([])
    ws.append([f"{ok} of {len(results)} files OK", "", "", "", "", "",
               sum(r.voters for r in results), sum(r.deleted for r in results),
               sum(r.corrected for r in results)])
    ws.cell(ws.max_row, 1).font = Font(bold=True)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F4E78")
        c.alignment = Alignment(horizontal="center")
    ws.freeze_panes = "A2"
    for col in ws.columns:
        L = max([len(str(x.value or "")) for x in col] + [6])
        ws.column_dimensions[col[0].column_letter].width = min(L + 2, 60)
    ws.auto_filter.ref = f"A1:{ws.cell(1, len(HEADERS)).column_letter}{len(results) + 1}"
    wb.save(path)
