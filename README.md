# Electoral Roll PDF → Excel

Converts Indian Electoral Roll PDFs that have a text layer into Excel files. Built from
`Electoral_Roll_Extractor_Spec.md`. Extraction reads the PDF's embedded text, with no OCR and no LLM,
and every file is checked against the PDF's own summary page.

## Setup
```bash
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
```

## Use
| How | Command |
|---|---|
| Web UI (drag and drop, download xlsx/zip) | `.venv/bin/python webapp.py` → open http://127.0.0.1:8000 |
| Batch: files and/or folders, recursive | `.venv/bin/python batch.py <pdf-or-folder> ... --out out` |
| Reference CLI (spec §12) | `.venv/bin/python extract_roll.py a.pdf b.pdf --out out` |
| Regression tests (spec §10) | `.venv/bin/pytest -q` (needs the 3 test PDFs in `tests/data/`) |

Outputs per PDF: `<name>.xlsx` (one sheet, columns S.No, Voter ID, Name, Guardian Name, H.No., Gender, Age) and a `<name>.json` audit file (deleted voters with reasons, corrections, totals check).
The batch CLI and the web UI also write `Batch_Report.xlsx` with layout, state, AC, part, counts, net totals
compared with the PDF, status and issues. Exit code / status is `OK` only when every Section 7 check passes.

## Files
- `extract_roll.py`: reference extractor from spec §12, **unchanged** (the extraction and validation rules).
- `core.py`: wrapper: cover-page metadata, structured results, batch report.
- `batch.py`: folder or batch CLI (spec §9.2).
- `webapp.py`: FastAPI local web UI. Uploaded PDFs are deleted after processing; outputs stay in `web_jobs/`.
- `tests/test_regression.py`: Section 10 totals, all golden records, deletion reasons, corrections, metadata.

## Not yet built
- The optional LLM card-image verification layer (spec §8 / §9.3).
- Scanned PDFs (they are rejected as `FAILED`, see spec §9.5) and new layouts (spec §9.4).
