"""QA validation: Excel (generated or manual) vs PDF. Run: .venv/bin/pytest -q"""
import os
import shutil
import sys

import openpyxl
import pytest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
from core import process_file  # noqa: E402
from validate import classify_header, pair_files, validate, write_validation_report  # noqa: E402

DATA = os.path.join(ROOT, "tests", "data")
NAMES = ["SAMPLE_A0400013", "SP30051", "DP00001"]


def _pdf(name):
    p = os.path.join(DATA, name + ".pdf")
    if not os.path.exists(p):
        pytest.skip(f"test PDF missing: {p}")
    return p


@pytest.fixture(scope="module")
def generated(tmp_path_factory):
    out = tmp_path_factory.mktemp("gen")
    return {n: process_file(_pdf(n), str(out)).xlsx for n in NAMES}


@pytest.mark.parametrize("name", NAMES)
def test_generated_excel_passes(generated, name):
    v = validate(_pdf(name), generated[name])
    assert v.status == "PASS", v.diffs[:5]
    assert v.accuracy == 100.0 and v.matched == v.pdf_voters == v.excel_rows
    assert v.excel_net == v.pdf_net


def _manual_copy(src, dst):
    """Make the generated sheet look hand-made: title rows, other header names, M/F genders."""
    wb = openpyxl.load_workbook(src)
    ws = wb.active
    ws.insert_rows(1, 2)
    ws["A1"] = "Manual entry"
    for c, h in zip("ABCDEFG", ["Sl No", "EPIC No", "Elector's Name", "Father/Husband Name", "House No", "Sex", "Age"]):
        ws[c + "3"] = h
    for r in range(4, ws.max_row + 1):
        ws[f"F{r}"] = {"Male": "M", "Female": "F"}.get(ws[f"F{r}"].value, ws[f"F{r}"].value)
        if r % 7 == 0 and ws[f"C{r}"].value:
            ws[f"C{r}"] = "  " + ws[f"C{r}"].value.lower() + " "     # case / spacing only
    wb.save(dst)
    return wb


def test_manual_format_passes(generated, tmp_path):
    x = tmp_path / "SP30051_manual.xlsx"
    _manual_copy(generated["SP30051"], x)
    v = validate(_pdf("SP30051"), str(x))
    assert v.status == "PASS", v.diffs[:5]
    assert v.sheet == "Voter List" and "Voter ID" in v.columns


def test_errors_are_detected(generated, tmp_path):
    x = tmp_path / "SP30051_bad.xlsx"
    wb = _manual_copy(generated["SP30051"], x)
    ws = wb.active
    first_name_row = 4
    ws[f"C{first_name_row}"] = "WRONG NAME"            # field mismatch
    ws["G5"] = 99                                       # age mismatch
    typo_id = ws["B6"].value
    ws["B6"] = "NJW0000000"                            # mistyped voter id -> paired by name+age
    missing_id = ws["B9"].value
    ws.delete_rows(9)                                   # missing voter
    ws.append([999, "NJW0555623", "NEYYALA AMMANNA", "GOVINDU", "1-86", "F", 26])   # deleted voter
    ws.append([1000, "ZZZ9999999", "NOBODY", "X", "1", "M", 30])                     # extra
    ws.append([1001, ws["B10"].value, "DUP", "X", "1", "M", 30])                     # duplicate
    wb.save(x)

    v = validate(_pdf("SP30051"), str(x))
    assert v.status == "FAIL"
    kinds = {}
    for d in v.diffs:
        kinds.setdefault(d["type"], []).append(d)
    fm = {(d["field"], d["excel_value"]) for d in kinds["Field mismatch"]}
    assert ("Name", "WRONG NAME") in fm and ("Age", "99") in fm and ("Voter ID", "NJW0000000") in fm
    assert next(d for d in kinds["Field mismatch"] if d["field"] == "Voter ID")["pdf_value"] == typo_id
    assert [d["voter_id"] for d in kinds["Missing in Excel"]] == [missing_id]
    assert kinds["Deleted voter included"][0]["pdf_serial"] == 374
    assert [d["voter_id"] for d in kinds["Extra in Excel"]] == ["ZZZ9999999"]
    assert len(kinds["Duplicate in Excel"]) == 1
    assert "Totals mismatch" in kinds
    assert (v.missing, v.extra, v.duplicates, v.field_mismatches) == (1, 2, 1, 3)

    # every issue says which row and what is wrong, and how to fix it
    assert all(d["details"] and d["fix"] and d["severity"] in ("Error", "Warning") for d in v.diffs)
    name_d = next(d for d in kinds["Field mismatch"] if d["field"] == "Name")
    assert name_d["excel_row"] == first_name_row and f"Excel row {first_name_row}" in name_d["details"]
    assert "WRONG NAME" in name_d["details"] and name_d["pdf_value"] in name_d["fix"]
    assert "Insert it after Excel row" in kinds["Missing in Excel"][0]["fix"]
    assert "Shifted" in kinds["Deleted voter included"][0]["details"]
    assert "Male: Excel" in kinds["Totals mismatch"][0]["details"]
    assert kinds["S.No out of sequence"][0]["severity"] == "Warning"
    assert v.errors == sum(d["severity"] == "Error" for d in v.diffs) and v.row_warnings >= 1
    rows = [d["excel_row"] for d in v.diffs if d["excel_row"]]
    assert rows == sorted(rows)                         # listed in Excel row order

    rep = tmp_path / "Validation_Report.xlsx"
    write_validation_report(str(rep), [v])
    wbr = openpyxl.load_workbook(rep)
    assert wbr.sheetnames == ["Summary", "Differences"]
    assert wbr["Differences"].max_row == len(v.diffs) + 1
    hdr = [c.value for c in wbr["Differences"][1]]
    assert hdr[-2:] == ["Details", "How to Fix"] and "Severity" in hdr


def test_bad_inputs(tmp_path, generated):
    junk = tmp_path / "junk.xlsx"
    wb = openpyxl.Workbook()
    wb.active.append(["foo", "bar"])
    wb.save(junk)
    v = validate(_pdf("DP00001"), str(junk))
    assert v.status == "ERROR" and "No voter table" in v.error
    bad = tmp_path / "x.pdf"
    bad.write_bytes(b"not a pdf")
    v = validate(str(bad), generated["DP00001"])
    assert v.status == "ERROR" and "PDF" in v.error


def test_headers_and_pairing():
    assert classify_header("EPIC No.") == "voter_id"
    assert classify_header("Father's / Husband's Name") == "guardian"
    assert classify_header("Elector Name") == "name"
    assert classify_header("H.No.") == "house"
    assert classify_header("Sex") == "gender"
    pairs, lp, lx = pair_files(["a/SP30051.pdf", "a/DP00001.pdf", "a/SP3.pdf"],
                               ["b/SP30051_manual.xlsx", "b/dp00001.xlsx", "b/other.xlsx"])
    assert sorted(pairs) == [("a/DP00001.pdf", "b/dp00001.xlsx"), ("a/SP30051.pdf", "b/SP30051_manual.xlsx")]
    assert lp == ["a/SP3.pdf"] and lx == ["b/other.xlsx"]
    assert pair_files(["x.pdf"], ["y.xlsx"])[0] == [("x.pdf", "y.xlsx")]


def test_web_validate(generated, tmp_path, monkeypatch):
    pytest.importorskip("httpx")
    import webapp
    from fastapi.testclient import TestClient
    monkeypatch.setattr(webapp, "JOBS_DIR", str(tmp_path / "jobs"))
    c = TestClient(webapp.app)
    x = tmp_path / "SP30051_manual.xlsx"
    shutil.copy(generated["SP30051"], x)
    files = [("files", ("SP30051.pdf", open(_pdf("SP30051"), "rb"), "application/pdf")),
             ("files", ("SP30051_manual.xlsx", open(x, "rb"), "application/octet-stream")),
             ("files", ("notes.txt", b"hello", "text/plain"))]
    r = c.post("/api/validate", files=files)
    assert r.status_code == 200
    res = r.json()["results"]
    assert [v["status"] for v in res] == ["PASS", "ERROR"]
    assert res[0]["pdf"] == "SP30051.pdf"
    rep = c.get(f"/api/download/{r.json()['job']}/Validation_Report.xlsx")
    assert rep.status_code == 200
    assert "Validate (QA)" in c.get("/").text


def test_deleted_stamped_voter_flagged(generated, tmp_path):
    """Adding a voter whose card is stamped DELETED (serial 171) to the Excel is reported."""
    src = generated["SP30051"]
    wb = openpyxl.load_workbook(src)
    ws = wb.active
    ws.append([ws.max_row, "NJW0000000", "x", "x", "x", "Male", 30])
    import pdfplumber
    import extract_roll as er
    with pdfplumber.open(_pdf("SP30051")) as pdf:
        r = next(r for r in er.parse_layout_b(pdf) if r["serial"] == 171 and r["section"] == "Main Roll")
    ws.cell(ws.max_row, 2).value = r["voter_id"]
    dst = tmp_path / "SP30051.xlsx"
    wb.save(dst)
    v = validate(_pdf("SP30051"), str(dst))
    assert v.status == "FAIL"
    assert any(d["type"] == "Deleted voter included" and d["pdf_serial"] == 171 for d in v.diffs)
