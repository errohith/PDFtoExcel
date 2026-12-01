"""Regression suite - spec Section 10. Run: .venv/bin/pytest -q"""
import json
import os
import sys

import openpyxl
import pytest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
from core import process_file  # noqa: E402

DATA = os.path.join(ROOT, "tests", "data")

EXPECTED = {
    # name: (layout, net M/F/O/T, deleted, corrected, deleted serials (if spec lists them))
    "SAMPLE_A0400013": ("A", [234, 164, 0, 398], 4, 5, {62: "Duplicate", 222: "Shifted / Change of Residence",
                                                        223: "Shifted / Change of Residence",
                                                        225: "Shifted / Change of Residence"}),
    "SP30051": ("B", [199, 183, 0, 382], 14, 2, None),
    "DP00001": ("B", [246, 250, 0, 496], 0, 0, None),
}

# file, roll serial, voter id, name, relation, guardian, house, age, sex, sheet
GOLDEN = [
    ("SAMPLE_A0400013", 1, "SJE1692481", "Sobhit Pandey", "Father", "Sanjeev Pandey", 15, 19, "Male", "Voter List"),
    ("SAMPLE_A0400013", 182, "SJE1786671", "Aalo Devi", "Husband", "Virendra Kumar Yadav", "167KBLOCKSCAVERSE CTO", 26, "Female", "Voter List"),
    ("SAMPLE_A0400013", 217, "SJE0090225", "Subhash Chandra Singh", "Father", "R N Singh", 183, 56, "Male", "Voter List"),
    ("SAMPLE_A0400013", 402, "SJE1883023", "Divyanshi Chamoli", "Father", "Manohar Prasad Chamoli", 155, 18, "Female", "Voter List"),
    ("SAMPLE_A0400013", 19, "DL/01/002/024045", "K S Rawat", "Father", "B S Rawat", 104, 39, "Male", "Voter List"),
    ("SP30051", 2, "NJW0778870", "THIRUPATHIRAO TALAGANA", "Mother", "ADILAKSHMI TALAGANA", "00", 22, "Male", "Voter List"),
    ("SP30051", 8, "NJW1000066", "NARSINGARAO BELAMARA", "Father", "KANTAYYA BELAMARA", "3-1", 63, "Male", "Voter List"),
    ("SP30051", 374, "NJW0555623", "NEYYALA AMMANNA", "Father", "GOVINDU", "1-86", 26, "Female", "Deleted Voters"),
    ("SP30051", 38, "NJW0751991", "KONCHADA MANMADHAR", "Father", "RAMANNA", "1-10", 78, "Male", "Deleted Voters"),
    ("DP00001", 4, "YKS0770728", "ROHINI DHORA SENDRAPU", "Father", "RAJU DHORA SENDRAPU", "0000", 25, "Male", "Voter List"),
]


def _pdf(name):
    p = os.path.join(DATA, name + ".pdf")
    if not os.path.exists(p):
        pytest.skip(f"test PDF missing: {p}")
    return p


@pytest.fixture(scope="session")
def results(tmp_path_factory):
    out = tmp_path_factory.mktemp("out")
    return {n: process_file(_pdf(n), str(out)) for n in EXPECTED}


def _sheet(xlsx, title):
    wb = openpyxl.load_workbook(xlsx)
    rows = list(wb[title].iter_rows(values_only=True))
    hdr = rows[0]
    return [dict(zip(hdr, r)) for r in rows[1:]]


@pytest.mark.parametrize("name", list(EXPECTED))
def test_totals_and_status(results, name):
    layout, net, n_del, n_corr, _ = EXPECTED[name]
    r = results[name]
    assert r.status == "OK", r.issues
    assert r.layout == layout
    assert r.extracted_net == net == r.pdf_net
    assert (r.deleted, r.corrected, r.voters) == (n_del, n_corr, net[3])
    assert os.path.exists(r.json)
    wb = openpyxl.load_workbook(r.xlsx)
    assert wb.sheetnames == ["Voter List"]
    assert [c.value for c in wb["Voter List"][1]] == ["S.No", "Voter ID", "Name", "Guardian Name", "H.No.", "Gender", "Age"]


def _deleted(r):
    with open(r.json, encoding="utf-8") as f:
        return json.load(f)["deleted_voters"]


@pytest.mark.parametrize("g", GOLDEN, ids=[f"{g[0]}-{g[1]}" for g in GOLDEN])
def test_golden_record(results, g):
    name, serial, vid, nm, rel, guard, house, age, sex, sheet = g
    r = results[name]
    if sheet == "Deleted Voters":
        d = next(x for x in _deleted(r) if x["voter_id"] == vid)
        assert (d["serial"], d["name"], d["rel_type"], d["rel_name"], d["sex"], int(d["age"])) \
            == (serial, nm, rel, guard, sex, age)
        assert all(x["Voter ID"] != vid for x in _sheet(r.xlsx, "Voter List"))
        return
    row = next(x for x in _sheet(r.xlsx, "Voter List") if x["Voter ID"] == vid)
    assert (row["Voter ID"], row["Name"], row["Guardian Name"], row["H.No."], row["Age"], row["Gender"]) \
        == (vid, nm, guard, house, age, sex)


def test_deletion_reasons(results):
    rows = _deleted(results["SAMPLE_A0400013"])
    assert {x["serial"]: x["reason"] for x in rows} == EXPECTED["SAMPLE_A0400013"][4]
    reasons = [x["reason"] for x in _deleted(results["SP30051"])]
    assert (reasons.count("Expired"), reasons.count("Duplicate")) == (11, 2)


def test_correction_applied_and_sno(results):
    rows = _sheet(results["SP30051"].xlsx, "Voter List")
    assert [x["S.No"] for x in rows] == list(range(1, len(rows) + 1))
    assert list(rows[0]) == ["S.No", "Voter ID", "Name", "Guardian Name", "H.No.", "Gender", "Age"]
    r8 = next(x for x in rows if x["Voter ID"] == "NJW1000066")
    assert r8["H.No."] == "3-1"                       # correction applied (was 0)


def test_metadata(results):
    a, b, c = results["SAMPLE_A0400013"], results["SP30051"], results["DP00001"]
    assert (a.ac, a.part, a.year) == ("40 - NEW DELHI", "13", "2014")
    assert (b.state, b.ac, b.part) == ("Andhra Pradesh", "003 - Tekkali", "51")
    assert (c.ac, c.part) == ("014 - Bobbili", "3")


def test_bad_input_does_not_crash(tmp_path):
    bad = tmp_path / "x.pdf"
    bad.write_bytes(b"not a pdf")
    r = process_file(str(bad), str(tmp_path))
    assert r.status == "FAILED" and r.error


def test_deleted_stamp_without_deletion_list():
    """Cards stamped DELETED are excluded even when the PDF has no matching deletion-list entry."""
    import pdfplumber
    import extract_roll as er
    with pdfplumber.open(_pdf("SP30051")) as pdf:
        recs, expected = er.parse_layout_b(pdf), er.read_net_summary(pdf)
    no_list = [r for r in recs if r["section"] != "Deletions"]
    live, deleted, _, got, issues = er.build(no_list, expected)
    assert 171 in {d["serial"] for d in deleted} and 171 not in {r["serial"] for r in live}
    assert len(deleted) == 14 and got == expected == [199, 183, 0, 382] and not issues
    assert all(er.delete_reason(d) == "Card stamped DELETED" for d in deleted)
    stamped = next(r for r in recs if r["serial"] == 171 and r["section"] == "Main Roll")
    assert stamped["name"] == "CHANDRAIAH PITTA" and stamped["rel_name"] == "LACCHUMAIAH"   # stamp letters not mixed in
