# Electoral Roll PDF → Excel

Converts Indian Electoral Roll PDFs that have a text layer into Excel files. Built from
`Electoral_Roll_Extractor_Spec.md`. Extraction reads the PDF's embedded text, with no OCR and no LLM,
and every file is checked against the PDF's own summary page.

## Setup
```bash
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
```
Starting every command with `.venv/bin/python` means the venv never has to be activated.
The project's `.vscode/settings.json` turns off automatic venv activation in VS Code terminals
(`"python.terminal.activateEnvironment": false`). To activate it by hand, run `source .venv/bin/activate`.

## Run: step by step

### Option A: Web UI
1. Open a terminal in the project folder: `cd ~/PDFtoExcelTool`.
2. Make sure nothing else is using port 8000: `lsof -ti tcp:8000 | xargs kill` (prints nothing if the port is free).
3. Start the server: `.venv/bin/python webapp.py`. It prints `Open http://127.0.0.1:8000`.
4. Open http://127.0.0.1:8000 in a browser.
   - **Convert** tab: upload PDFs, click Convert, and download the Excel files and `Batch_Report.xlsx`.
   - **Validate (QA)** tab: upload PDFs with their Excel files, click Validate, and download `Validation_Report.xlsx`.
5. When you're done, press **Ctrl+C** in the terminal to stop the server. Closing the terminal tab also stops it.

Use another port with `.venv/bin/python webapp.py --port 8001`, or allow other machines on the network with `--host 0.0.0.0`.

### Option B: Command line
1. Convert PDFs to Excel. Give it a folder (subfolders are searched too) or individual files:
   ```bash
   .venv/bin/python batch.py ~/Downloads/rolls --out out
   ```
   Output in `out/`: one `<name>.xlsx` and `<name>.json` per PDF, plus `Batch_Report.xlsx`.
2. Validate Excel files against their PDFs:
   ```bash
   .venv/bin/python validate.py roll.pdf list.xlsx --out out
   .venv/bin/python validate.py ~/Downloads/check --out out
   ```
   Output: `out/Validation_Report.xlsx`.
3. Open the output folder: `open out`.

## Troubleshooting
| Problem | Fix |
|---|---|
| `[Errno 48] ... address already in use` | Another server, often an old copy of `webapp.py`, is still on port 8000. Find it with `lsof -i tcp:8000`, stop it with `kill <PID>` (or `kill -9 <PID>` if it won't stop), then start again. Or use `--port 8001`. |
| Server keeps running after the terminal or VS Code is closed | It was started in the background, with `&`, `nohup` or a tool. Stop it with `lsof -ti tcp:8000 \| xargs kill`. Start it in the foreground (`.venv/bin/python webapp.py`) so that Ctrl+C or closing the terminal stops it. |
| Every new terminal shows `(.venv)` | That's VS Code auto-activation. It's turned off in `.vscode/settings.json`; open a new terminal for the change to apply. |
| Only `python3.13` is in `.venv/lib` | That's normal. A venv belongs to the one Python that created it. For another version, recreate it with that version, for example `python3.12 -m venv .venv`. |
| `ModuleNotFoundError` | Run `.venv/bin/pip install -r requirements.txt` and use `.venv/bin/python`, not the system `python3`. |

## Use: command reference
| How | Command |
|---|---|
| Web UI: **Convert** and **Validate (QA)** tabs | `.venv/bin/python webapp.py` → open http://127.0.0.1:8000 |
| Batch: files and/or folders, recursive | `.venv/bin/python batch.py <pdf-or-folder> ... --out out` |
| Reference CLI (spec §12) | `.venv/bin/python extract_roll.py a.pdf b.pdf --out out` |
| QA: check an Excel file (generated or typed by hand) against its PDF | `.venv/bin/python validate.py roll.pdf list.xlsx --out out` or `validate.py <folder> --out out` |
| Regression tests (spec §10) | `.venv/bin/pytest -q` (needs the 3 test PDFs in `tests/data/`) |

Outputs per PDF: `<name>.xlsx` (one sheet, columns S.No, Voter ID, Name, Guardian Name, H.No., Gender, Age) and a `<name>.json` audit file (deleted voters with reasons, corrections, totals check).
The batch CLI and the web UI also write `Batch_Report.xlsx` with layout, state, AC, part, counts, net totals
compared with the PDF, status and issues. Exit code / status is `OK` only when every Section 7 check passes.

## Validation (QA)
Use this for Excel files made by hand or by another tool. The PDF is parsed with the same extractor and taken as
the reference. The Excel rows are matched to it by **Voter ID**, and the report lists:

| Issue | Meaning |
|---|---|
| Field mismatch | Name, Guardian Name, H.No., Gender, Age or Voter ID differs (a mistyped Voter ID is found by matching name + age) |
| Missing in Excel | A voter in the PDF's final list is not in the Excel file |
| Extra in Excel | An Excel row matches no voter in the PDF |
| Deleted voter included | The Excel file contains a voter from the PDF's deletion list (the reason is shown) |
| Duplicate in Excel | The same Voter ID appears more than once |
| Totals mismatch | The Excel M / F / O / Total counts differ from the PDF summary page |

Warnings, which do not cause a FAIL, are also listed row by row: **S.No out of sequence** (each place where it skips or repeats) and **Out of order** (a row placed after a higher PDF serial). File-level notes cover a column the Excel file lacks and issues in the PDF extraction itself.

Every issue says **which Excel row**, the **PDF serial and page**, the Voter ID and field, the Excel and PDF values,
a plain-language **Details** sentence (e.g. *"Excel row 6, voter NJW0958803 (MOHANARAO GANTAM), PDF serial 3 on page 3: Age is '99' in Excel but 33 in the PDF (66 year(s) more)."*)
and a **How to fix** step (e.g. *"Change Age in Excel row 6 to '33'."* or *"Add this voter. Insert it after Excel row 9 (PDF serial 6)."*).
Issues are listed in Excel row order, and each is tagged **Error** (causes FAIL) or **Warning**.
The header row can be anywhere in the first 15 rows of any sheet. Common names are recognised
(`EPIC No`, `Elector's Name`, `Father/Husband Name`, `House No`, `Sex`, ...). Formatting differences are ignored:
case, spaces, `.` and `,`, `M`/`Male`, and `00`/`0` house numbers.
For multiple files, give each Excel file a name that contains its PDF's name (`SP30051.pdf` ↔ `SP30051_manual.xlsx`).
Output: `Validation_Report.xlsx` with a **Summary** sheet (one row per pair: PASS/FAIL, accuracy %, counts) and a
**Differences** sheet (severity, issue, Excel row, PDF serial and page, Voter ID, field, Excel value vs PDF value, Details, How to Fix).

## Files
- `extract_roll.py`: reference extractor from spec §12, **unchanged** (the extraction and validation rules).
- `core.py`: wrapper: cover-page metadata, structured results, batch report.
- `batch.py`: folder or batch CLI (spec §9.2).
- `validate.py`: QA validator (Excel vs PDF) and CLI.
- `webapp.py`: FastAPI local web UI. Uploaded PDFs are deleted after processing; outputs stay in `web_jobs/`.
- `tests/test_regression.py`: Section 10 totals, all golden records, deletion reasons, corrections, metadata.
- `tests/test_validate.py`: validator passes generated or reformatted files and catches each issue type; web endpoint.
- `.vscode/settings.json`: turns off automatic venv activation in VS Code terminals.

## Not yet built
- The optional LLM card-image verification layer (spec §8 / §9.3).
- Scanned PDFs (they are rejected as `FAILED`, see spec §9.5) and new layouts (spec §9.4).
