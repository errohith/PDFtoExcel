#!/usr/bin/env python3
"""
webapp.py - local web UI for the Electoral Roll extractor.

Run:   python webapp.py            (then open http://127.0.0.1:8000)
       python webapp.py --port 9000 --host 0.0.0.0

Upload one or more PDFs; each is processed with the reference extractor and the
result (status, totals vs PDF summary, issues) is shown with download links for
the .xlsx, the .json audit file, a Batch_Report.xlsx and a zip of everything.
"""
from __future__ import annotations

import argparse
import io
import os
import re
import shutil
import uuid
import zipfile

import openpyxl
from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.responses import FileResponse, HTMLResponse, StreamingResponse

from core import Result, process_file, write_batch_report
from validate import Validation, pair_files, validate, write_validation_report

JOBS_DIR = os.environ.get("ROLL_JOBS_DIR", os.path.join(os.path.dirname(os.path.abspath(__file__)), "web_jobs"))
MAX_BYTES = 60 * 1024 * 1024
PREVIEW_ROWS = 15
DIFF_ROWS = 1000          # differences shown in the page per pair; all are in Validation_Report.xlsx

app = FastAPI(title="Electoral Roll PDF to Excel")


def _safe_name(name: str, used: set) -> str:
    base = os.path.splitext(os.path.basename(name or "upload"))[0]
    base = re.sub(r"[^A-Za-z0-9._-]+", "_", base).strip("._") or "upload"
    out, i = base, 2
    while out.lower() in used:
        out, i = f"{base}_{i}", i + 1
    used.add(out.lower())
    return out


def _job_dir(job: str) -> str:
    if not re.fullmatch(r"[0-9a-f]{32}", job):
        raise HTTPException(404, "Unknown job")
    d = os.path.join(JOBS_DIR, job)
    if not os.path.isdir(d):
        raise HTTPException(404, "Unknown job")
    return d


def _preview(xlsx: str):
    wb = openpyxl.load_workbook(xlsx, read_only=True)
    rows = list(wb["Voter List"].iter_rows(values_only=True, max_row=PREVIEW_ROWS + 1))
    wb.close()
    return {"header": list(rows[0]), "rows": [list(r) for r in rows[1:]]} if rows else None


@app.get("/", response_class=HTMLResponse)
def index():
    return PAGE


@app.post("/api/convert")
def convert(files: list[UploadFile] = File(...)):
    job = uuid.uuid4().hex
    jdir = os.path.join(JOBS_DIR, job)
    src = os.path.join(jdir, "src")
    os.makedirs(src)
    used, results, reports = set(), [], []
    for up in files:
        name = _safe_name(up.filename, used)
        data = up.file.read(MAX_BYTES + 1)
        err = ("Not a PDF file" if not (up.filename or "").lower().endswith(".pdf") or not data.startswith(b"%PDF")
               else "File larger than 60 MB" if len(data) > MAX_BYTES else "")
        if err:
            r = Result(file=name + ".pdf", issues=[err], error=err)
        else:
            path = os.path.join(src, name + ".pdf")
            with open(path, "wb") as f:
                f.write(data)
            r = process_file(path, jdir, name)
        reports.append(r)
        d = r.to_dict()
        d["name"] = name
        d["outputs"] = [os.path.basename(p) for p in (r.xlsx, r.json) if p]
        d["preview"] = _preview(r.xlsx) if r.xlsx else None
        for k in ("file", "xlsx", "json", "error"):
            d.pop(k, None)
        results.append(d)
    write_batch_report(os.path.join(jdir, "Batch_Report.xlsx"), reports)
    shutil.rmtree(src, ignore_errors=True)  # do not keep uploaded voter PDFs on disk
    return {"job": job, "results": results}


@app.post("/api/validate")
def validate_api(files: list[UploadFile] = File(...)):
    """QA: upload PDFs and Excel files together; they are paired by file name and compared."""
    job = uuid.uuid4().hex
    jdir = os.path.join(JOBS_DIR, job)
    src = os.path.join(jdir, "src")
    os.makedirs(src)
    used, pdfs, xls, rejected = set(), [], [], []
    for up in files:
        fname = up.filename or "upload"
        ext = os.path.splitext(fname)[1].lower()
        data = up.file.read(MAX_BYTES + 1)
        if len(data) > MAX_BYTES:
            rejected.append((fname, "File larger than 60 MB"))
            continue
        if ext == ".pdf" and data.startswith(b"%PDF"):
            kind = pdfs
        elif ext in (".xlsx", ".xlsm") and data.startswith(b"PK"):
            kind = xls
        else:
            rejected.append((fname, "Not a PDF or .xlsx file (old .xls files must be saved as .xlsx)"))
            continue
        path = os.path.join(src, _safe_name(fname, used) + ext)
        with open(path, "wb") as f:
            f.write(data)
        kind.append((path, os.path.basename(fname)))
    orig = dict(pdfs + xls)
    pairs, lone_pdf, lone_xl = pair_files([p for p, _ in pdfs], [p for p, _ in xls])
    results = []
    for p, x in pairs:
        v = validate(p, x, os.path.splitext(orig[x])[0])
        v.pdf, v.excel = orig[p], orig[x]
        results.append(v)
    for p in lone_pdf:
        results.append(Validation(name=os.path.splitext(orig[p])[0], pdf=orig[p], excel="",
                                  error="No Excel file with a matching name was uploaded"))
    for x in lone_xl:
        results.append(Validation(name=os.path.splitext(orig[x])[0], pdf="", excel=orig[x],
                                  error="No PDF with a matching name was uploaded"))
    for fname, err in rejected:
        results.append(Validation(name=os.path.splitext(fname)[0], pdf="", excel=fname, error=err))
    write_validation_report(os.path.join(jdir, "Validation_Report.xlsx"), results)
    shutil.rmtree(src, ignore_errors=True)  # do not keep uploaded voter files on disk
    out = []
    for v in results:
        d = v.to_dict()
        d["diff_total"] = len(v.diffs)
        d["diffs"] = v.diffs[:DIFF_ROWS]
        out.append(d)
    return {"job": job, "results": out}


@app.get("/api/download/{job}/all.zip")
def download_zip(job: str):
    jdir = _job_dir(job)
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for f in sorted(os.listdir(jdir)):
            p = os.path.join(jdir, f)
            if os.path.isfile(p):
                z.write(p, f)
    buf.seek(0)
    return StreamingResponse(buf, media_type="application/zip",
                             headers={"Content-Disposition": 'attachment; filename="electoral_roll_excel.zip"'})


@app.get("/api/download/{job}/{fname}")
def download(job: str, fname: str):
    jdir = _job_dir(job)
    if fname != os.path.basename(fname) or not fname.endswith((".xlsx", ".json")):
        raise HTTPException(404, "Not found")
    p = os.path.join(jdir, fname)
    if not os.path.isfile(p):
        raise HTTPException(404, "Not found")
    return FileResponse(p, filename=fname)


PAGE = r"""<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Electoral Roll PDF to Excel</title>
<style>
:root{--bg:#f4f6f9;--card:#fff;--ink:#101828;--mute:#667085;--line:#e4e7ec;--soft:#f9fafb;--accent:#1f4e78;--accent2:#2e6aa3;
--ok:#067647;--okbg:#dcfae6;--warn:#93370d;--warnbg:#fef0c7;--bad:#b42318;--badbg:#fee4e2;--shadow:0 1px 2px rgba(16,24,40,.06),0 1px 3px rgba(16,24,40,.08)}
@media (prefers-color-scheme:dark){:root{--bg:#0d1017;--card:#161a22;--ink:#e6e8ec;--mute:#98a2b3;--line:#2a303c;--soft:#1b2029;
--accent:#5b9bd5;--accent2:#7ab0e0;--ok:#75e0a7;--okbg:#0b3a24;--warn:#fec84b;--warnbg:#3d2a07;--bad:#fda29b;--badbg:#45130f;--shadow:none}}
*{box-sizing:border-box}
body{margin:0;font:15px/1.5 system-ui,-apple-system,"Segoe UI",Roboto,sans-serif;background:var(--bg);color:var(--ink)}
main{max-width:1200px;margin:0 auto;padding:48px 24px 80px}
header{margin-bottom:28px}
h1{font-size:26px;line-height:1.2;margin:0 0 8px;letter-spacing:-.01em}
.sub{color:var(--mute);margin:0;max-width:680px}
.panel{background:var(--card);border:1px solid var(--line);border-radius:14px;box-shadow:var(--shadow);padding:24px}
.drop{display:flex;flex-direction:column;align-items:center;justify-content:center;gap:6px;text-align:center;
  min-height:180px;padding:28px 20px;border:2px dashed var(--line);border-radius:12px;background:var(--soft);cursor:pointer;transition:border-color .15s,background .15s}
.drop:hover,.drop:focus-visible,.drop.over{border-color:var(--accent);outline:none}
.drop.over{background:color-mix(in srgb,var(--accent) 8%,var(--soft))}
.drop svg{width:40px;height:40px;color:var(--accent);margin-bottom:4px}
.drop .big{font-size:16px;font-weight:600}.drop .big span{color:var(--accent)}
.drop .hint{font-size:13px;color:var(--mute)}
.chips{display:flex;flex-wrap:wrap;gap:8px;margin:16px 0 0}
.chip{display:inline-flex;align-items:center;gap:8px;padding:6px 8px 6px 12px;border:1px solid var(--line);border-radius:99px;background:var(--card);font-size:13px}
.chip small{color:var(--mute)}
.chip button{all:unset;cursor:pointer;width:20px;height:20px;border-radius:50%;text-align:center;line-height:20px;color:var(--mute)}
.chip button:hover{background:var(--soft);color:var(--ink)}
.actions{display:flex;align-items:center;gap:12px;margin-top:20px}
.btn{display:inline-flex;align-items:center;gap:8px;font:inherit;font-weight:600;border:0;border-radius:10px;padding:11px 20px;background:var(--accent);color:#fff;cursor:pointer;text-decoration:none}
.btn:hover{background:var(--accent2)}.btn:disabled{opacity:.45;cursor:not-allowed;background:var(--accent)}
.btn.ghost{background:transparent;color:var(--accent);border:1px solid var(--line);font-weight:500;padding:8px 14px;font-size:14px}
.btn.ghost:hover{background:var(--soft)}
.actions .note{color:var(--mute);font-size:13px}
.spin{width:14px;height:14px;border:2px solid #fff6;border-top-color:#fff;border-radius:50%;animation:s .8s linear infinite}
@keyframes s{to{transform:rotate(360deg)}}
.summary{display:flex;align-items:center;gap:12px;flex-wrap:wrap;margin-top:28px;padding:16px 20px}
.summary .txt{margin-right:auto;font-size:15px}
.result{margin-top:16px}
.rhead{display:flex;align-items:center;gap:10px;flex-wrap:wrap}
.rname{font-weight:700;font-size:17px}
.badge{font-size:12px;font-weight:700;padding:3px 10px;border-radius:99px;letter-spacing:.02em}
.OK{background:var(--okbg);color:var(--ok)}.NEEDS{background:var(--warnbg);color:var(--warn)}.FAILED{background:var(--badbg);color:var(--bad)}
.meta{color:var(--mute);font-size:13px;margin-top:2px}
.stats{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:10px;margin:16px 0}
.stat{background:var(--soft);border:1px solid var(--line);border-radius:10px;padding:10px 14px}
.stat b{display:block;font-size:20px;font-variant-numeric:tabular-nums}.stat span{color:var(--mute);font-size:12px}
.stat.match b{color:var(--ok)}.stat.nomatch b{color:var(--bad)}
.dls{display:flex;gap:8px;flex-wrap:wrap}
ul.issues{margin:12px 0 0;padding:10px 14px 10px 30px;background:var(--warnbg);color:var(--warn);border-radius:8px;font-size:13px}
.tblwrap{margin-top:16px;border:1px solid var(--line);border-radius:10px;overflow:auto;max-height:560px}
.tbltitle{font-size:13px;color:var(--mute);margin-top:16px}
table{border-collapse:collapse;width:100%;font-size:13px}
th,td{padding:8px 12px;text-align:left;white-space:nowrap;border-bottom:1px solid var(--line)}
th{position:sticky;top:0;background:var(--accent);color:#fff;font-weight:600}
tr:nth-child(even) td{background:var(--soft)}tr:last-child td{border-bottom:0}
td.c{text-align:center}th.c{text-align:center}
.hide{display:none!important}
.tabs{display:flex;gap:4px;margin-bottom:20px;border-bottom:1px solid var(--line)}
.tab{all:unset;cursor:pointer;padding:10px 18px;font-weight:600;color:var(--mute);border-bottom:2px solid transparent;margin-bottom:-1px}
.tab:hover{color:var(--ink)}.tab[aria-selected=true]{color:var(--accent);border-bottom-color:var(--accent)}
.tab:focus-visible{outline:2px solid var(--accent);outline-offset:-2px;border-radius:6px 6px 0 0}
.tabdesc{color:var(--mute);margin:0 0 16px;font-size:14px}
.PASS{background:var(--okbg);color:var(--ok)}.FAIL,.ERROR{background:var(--badbg);color:var(--bad)}
.kind{font-size:11px;font-weight:700;padding:1px 6px;border-radius:4px;background:var(--soft);border:1px solid var(--line);color:var(--mute)}
.qasum{margin-top:28px;padding:0;overflow:hidden}
.qasum .bar{display:flex;align-items:center;gap:12px;flex-wrap:wrap;padding:16px 20px;border-bottom:1px solid var(--line)}
.qasum .bar .txt{margin-right:auto}
.qasum table th{position:static}
td.n,th.n{text-align:right;font-variant-numeric:tabular-nums}
td.bad{color:var(--bad);font-weight:600}
table.diffs td.t div:first-of-type{font-weight:600;margin-top:4px}
table.diffs td.w{white-space:normal;min-width:420px;line-height:1.45}
table.diffs td.v{white-space:normal;min-width:110px;max-width:200px;word-break:break-word}
table.diffs td.t{white-space:normal;min-width:130px}
.fix{margin-top:6px;padding:6px 10px;border-left:3px solid var(--accent);background:var(--soft);border-radius:4px}
.qasum table{font-size:12.5px}.qasum th{white-space:normal;vertical-align:bottom}
.qasum th,.qasum td{padding:8px 9px}
table.diffs td{vertical-align:top}
.sev{display:inline-block;font-size:11px;font-weight:700;padding:1px 6px;border-radius:4px;margin-right:4px}
.sev.Error{background:var(--badbg);color:var(--bad)}.sev.Warning{background:var(--warnbg);color:var(--warn)}
.mute{color:var(--mute)}
td.xv{background:color-mix(in srgb,var(--bad) 10%,transparent)!important}
.filter{display:flex;gap:8px;align-items:center;margin-top:16px;font-size:13px;color:var(--mute)}
.filter select{font:inherit;padding:4px 8px;border-radius:8px;border:1px solid var(--line);background:var(--card);color:var(--ink)}
ul.warns{margin:12px 0 0;padding:10px 14px 10px 30px;background:var(--soft);border:1px solid var(--line);color:var(--mute);border-radius:8px;font-size:13px}
footer{color:var(--mute);font-size:12px;margin-top:36px;text-align:center}
</style></head><body><main>
<header>
<h1>Electoral Roll PDF → Excel</h1>
<p class="sub">Convert roll PDFs to Excel, or check an existing Excel file against its PDF.</p>
</header>

<nav class="tabs" role="tablist">
  <button class="tab" role="tab" id="tb-convert" aria-controls="t-convert" aria-selected="true">Convert</button>
  <button class="tab" role="tab" id="tb-validate" aria-controls="t-validate" aria-selected="false">Validate (QA)</button>
</nav>

<div id="t-convert" role="tabpanel" aria-labelledby="tb-convert">
<p class="tabdesc">Reads the PDF's own text layer, then checks the totals against the PDF's summary page. Each file is marked <b>OK</b> or <b>NEEDS REVIEW</b>.</p>
<section class="panel">
  <div id="drop" class="drop" tabindex="0" role="button" aria-label="Choose PDF files">
    <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><path d="M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z"/><path d="M14 3v5h5"/><path d="M12 17v-6"/><path d="m9 13 3-3 3 3"/></svg>
    <div class="big"><span>Choose PDF files</span> or drag them here</div>
    <div class="hint">Electoral Roll 2014 and Non Photo Electoral Roll 2017 layouts. Scanned PDFs are not supported.</div>
  </div>
  <input id="inp" type="file" accept="application/pdf,.pdf" multiple hidden>
  <div id="chips" class="chips hide"></div>
  <div class="actions">
    <button id="go" class="btn" disabled>Convert to Excel</button>
    <button id="clear" class="btn ghost" disabled title="Remove all files and results">Clear</button>
    <span id="note" class="note">No files selected</span>
  </div>
</section>

<section id="summary" class="panel summary hide">
  <span id="sumtxt" class="txt"></span>
  <a class="btn ghost" id="zip">Download all (.zip)</a>
  <a class="btn ghost" id="rep">Batch report (.xlsx)</a>
</section>
<div id="out"></div>
</div>

<div id="t-validate" class="hide" role="tabpanel" aria-labelledby="tb-validate">
<p class="tabdesc">Upload a PDF and its Excel file, including Excel files typed by hand. The PDF is the reference.
Rows are matched by Voter ID, and every field, missing or extra voter, deleted voter and total is checked.
To check several files at once, give each Excel file a name that contains its PDF's name, e.g. <i>SP30051.pdf</i> + <i>SP30051_manual.xlsx</i>.</p>
<section class="panel">
  <div id="vdrop" class="drop" tabindex="0" role="button" aria-label="Choose PDF and Excel files">
    <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><path d="M9 11l3 3 8-8"/><path d="M20 12v7a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h9"/></svg>
    <div class="big"><span>Choose PDF + Excel files</span> or drag them here</div>
    <div class="hint">.pdf and .xlsx files, any number of pairs. Column names such as EPIC No, Elector Name, Father/Husband Name and Sex are recognised.</div>
  </div>
  <input id="vinp" type="file" accept=".pdf,.xlsx,.xlsm,application/pdf,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" multiple hidden>
  <div id="vchips" class="chips hide"></div>
  <div class="actions">
    <button id="vgo" class="btn" disabled>Validate</button>
    <button id="vclear" class="btn ghost" disabled title="Remove all files and results">Clear</button>
    <span id="vnote" class="note">No files selected</span>
  </div>
</section>
<section id="vsum" class="panel qasum hide">
  <div class="bar"><span id="vsumtxt" class="txt"></span><a class="btn ghost" id="vrep">Validation report (.xlsx)</a></div>
  <div style="overflow:auto"><table id="vtable"></table></div>
</section>
<div id="vout"></div>
</div>

<footer>Files are processed on this computer. Uploaded files are deleted after processing.</footer>
</main><script>
const $=s=>document.querySelector(s),inp=$('#inp'),drop=$('#drop'),go=$('#go');let files=[],busy=false;
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const size=b=>b>1048576?(b/1048576).toFixed(1)+' MB':Math.max(1,Math.round(b/1024))+' KB';
function render(){
  const c=$('#chips');c.classList.toggle('hide',!files.length);
  c.innerHTML=files.map((f,i)=>`<span class="chip">${esc(f.name)} <small>${size(f.size)}</small><button title="Remove" data-i="${i}">✕</button></span>`).join('');
  go.disabled=busy||!files.length;$('#clear').disabled=busy||!(files.length||$('#out').innerHTML);$('#note').textContent=files.length?files.length+' file(s) ready':'No files selected';
}
function add(fl){const seen=new Set(files.map(f=>f.name+f.size));for(const f of fl)if(/\.pdf$/i.test(f.name)&&!seen.has(f.name+f.size))files.push(f);render()}
$('#chips').onclick=e=>{const i=e.target.dataset.i;if(i!==undefined){files.splice(+i,1);render()}};
drop.onclick=()=>inp.click();drop.onkeydown=e=>{if(e.key==='Enter'||e.key===' '){e.preventDefault();inp.click()}};
inp.onchange=()=>{add(inp.files);inp.value=''};
['dragenter','dragover'].forEach(e=>drop.addEventListener(e,ev=>{ev.preventDefault();drop.classList.add('over')}));
['dragleave','drop'].forEach(e=>drop.addEventListener(e,ev=>{ev.preventDefault();drop.classList.remove('over')}));
drop.addEventListener('drop',ev=>add(ev.dataTransfer.files));
const net=n=>n?n.join(' / '):'?';
const CENTER=new Set(['S.No','H.No.','Gender','Age']);
go.onclick=async()=>{
  busy=true;render();go.innerHTML='<span class="spin"></span>Processing '+files.length+' file(s)…';
  $('#out').innerHTML='';$('#summary').classList.add('hide');
  const fd=new FormData();files.forEach(f=>fd.append('files',f));
  try{
    const r=await fetch('/api/convert',{method:'POST',body:fd});if(!r.ok)throw new Error(await r.text());
    const {job,results}=await r.json(),base='/api/download/'+job+'/';
    const ok=results.filter(x=>x.status==='OK').length,voters=results.reduce((a,x)=>a+(x.voters||0),0);
    $('#sumtxt').innerHTML=`<b>${ok} of ${results.length}</b> file(s) OK · <b>${voters.toLocaleString()}</b> voters`;
    $('#zip').href=base+'all.zip';$('#rep').href=base+'Batch_Report.xlsx';$('#summary').classList.remove('hide');
    $('#out').innerHTML=results.map(x=>{
      const cls=x.status.split(' ')[0],iss=x.issues||[],match=x.pdf_net&&net(x.extracted_net)===net(x.pdf_net);
      const meta=[x.state,x.ac&&'AC '+x.ac,x.part&&'Part '+x.part,x.year].filter(Boolean).map(esc).join(' · ');
      const xl=(x.outputs||[]).find(o=>o.endsWith('.xlsx'));
      const pv=x.preview?`<div class="tbltitle">Preview: first ${x.preview.rows.length} of ${x.voters} voters</div><div class="tblwrap"><table><thead><tr>${x.preview.header.map(h=>`<th class="${CENTER.has(h)?'c':''}">${esc(h)}</th>`).join('')}</tr></thead><tbody>${x.preview.rows.map(r=>`<tr>${r.map((c,i)=>`<td class="${CENTER.has(x.preview.header[i])?'c':''}">${esc(c)}</td>`).join('')}</tr>`).join('')}</tbody></table></div>`:'';
      return `<section class="panel result"><div class="rhead"><span class="rname">${esc(x.name)}</span><span class="badge ${cls}">${esc(x.status)}</span></div>
      ${meta?`<div class="meta">${meta}</div>`:''}
      ${x.status!=='FAILED'?`<div class="stats"><div class="stat"><b>${x.voters}</b><span>Voters in Excel</span></div><div class="stat"><b>${x.deleted}</b><span>Deleted (excluded)</span></div>
      <div class="stat"><b>${x.corrected}</b><span>Corrections applied</span></div><div class="stat ${match?'match':'nomatch'}"><b>${net(x.extracted_net)}</b><span>Extracted M / F / O / Total</span></div>
      <div class="stat"><b>${net(x.pdf_net)}</b><span>PDF summary M / F / O / Total</span></div></div>`:''}
      ${xl?`<div class="dls"><a class="btn" href="${base+encodeURIComponent(xl)}">Download ${esc(xl)}</a></div>`:''}
      ${iss.length?`<ul class="issues">${iss.map(i=>`<li>${esc(i)}</li>`).join('')}</ul>`:''}${pv}</section>`}).join('');
  }catch(e){$('#out').innerHTML=`<section class="panel result"><span class="badge FAILED">Error</span> ${esc(e.message)}</section>`}
  go.textContent='Convert to Excel';busy=false;render();
};
$('#clear').onclick=()=>{files=[];inp.value='';$('#out').innerHTML='';$('#summary').classList.add('hide');render()};

// ---------- tabs
const TABS=['convert','validate'];
function show(t){if(!TABS.includes(t))t='convert';for(const x of TABS){$('#t-'+x).classList.toggle('hide',x!==t);$('#tb-'+x).setAttribute('aria-selected',x===t)}
  if(location.hash!=='#'+t)history.replaceState(null,'','#'+t)}
TABS.forEach(t=>$('#tb-'+t).onclick=()=>show(t));show(location.hash.slice(1));

// ---------- validate
const vinp=$('#vinp'),vdrop=$('#vdrop'),vgo=$('#vgo');let vfiles=[],vbusy=false;
const kindOf=f=>/\.pdf$/i.test(f.name)?'PDF':/\.xlsx?m?$/i.test(f.name)?'XLSX':'';
function vrender(){
  const c=$('#vchips');c.classList.toggle('hide',!vfiles.length);
  c.innerHTML=vfiles.map((f,i)=>`<span class="chip"><span class="kind">${kindOf(f)}</span>${esc(f.name)} <small>${size(f.size)}</small><button title="Remove" data-i="${i}">✕</button></span>`).join('');
  const np=vfiles.filter(f=>kindOf(f)==='PDF').length,nx=vfiles.length-np;
  vgo.disabled=vbusy||!(np&&nx);$('#vclear').disabled=vbusy||!(vfiles.length||$('#vout').innerHTML);
  $('#vnote').textContent=!vfiles.length?'No files selected':`${np} PDF, ${nx} Excel`+(!(np&&nx)?' · add at least one of each':'');
}
function vadd(fl){const seen=new Set(vfiles.map(f=>f.name+f.size));for(const f of fl)if(kindOf(f)&&!seen.has(f.name+f.size))vfiles.push(f);vrender()}
$('#vchips').onclick=e=>{const i=e.target.dataset.i;if(i!==undefined){vfiles.splice(+i,1);vrender()}};
vdrop.onclick=()=>vinp.click();vdrop.onkeydown=e=>{if(e.key==='Enter'||e.key===' '){e.preventDefault();vinp.click()}};
vinp.onchange=()=>{vadd(vinp.files);vinp.value=''};
['dragenter','dragover'].forEach(e=>vdrop.addEventListener(e,ev=>{ev.preventDefault();vdrop.classList.add('over')}));
['dragleave','drop'].forEach(e=>vdrop.addEventListener(e,ev=>{ev.preventDefault();vdrop.classList.remove('over')}));
vdrop.addEventListener('drop',ev=>vadd(ev.dataTransfer.files));
const nett=n=>n?n.map(x=>x??'?').join(' / '):'?';
const SUMCOLS=[['Excel file','excel'],['PDF file','pdf'],['Status','status'],['PDF voters','pdf_voters','n'],['Excel rows','excel_rows','n'],
  ['Exact rows','exact','n'],['Field mismatches','field_mismatches','n'],['Missing','missing','n'],['Extra','extra','n'],['Duplicates','duplicates','n'],['Errors','errors','n'],['Warnings','row_warnings','n'],['Accuracy','accuracy','n']];
const DIFFCOLS=[['Excel row','excel_row','n'],['Issue','type','t'],['PDF serial / page','pdf_serial','n'],['Excel value','excel_value','v'],['PDF value','pdf_value','v'],['What is wrong · how to fix','details','w']];
function cell(r,c){
  if(c[1]==='type')return `<span class="sev ${r.severity}">${r.severity}</span><div>${esc(r.type)}</div>${r.field?`<div class="mute">${esc(r.field)}</div>`:''}`;
  if(c[1]==='details')return `${esc(r.details)}<div class="fix"><b>Fix:</b> ${esc(r.fix)}</div>`;
  if(c[1]==='excel_row')return r.excel_row?esc(r.excel_row):'<span class="mute">—</span>';
  if(c[1]==='pdf_serial')return r.pdf_serial?`${esc(r.pdf_serial)}${r.pdf_page?' / p.'+esc(r.pdf_page):''}`:'';
  return esc(r[c[1]]);
}
function diffTable(d){if(!d.length)return '<p class="meta" style="padding:12px">Nothing to show for this filter.</p>';
  return `<table class="diffs"><thead><tr>${DIFFCOLS.map(c=>`<th class="${c[2]||''}">${c[0]}</th>`).join('')}</tr></thead><tbody>${d.map(r=>
  `<tr class="${esc(r.type.split(' ')[0])}">${DIFFCOLS.map(c=>`<td class="${c[2]||''}${c[1]==='excel_value'&&r.type==='Field mismatch'?' xv':''}">${cell(r,c)}</td>`).join('')}</tr>`).join('')}</tbody></table>`}
let vres=[];
vgo.onclick=async()=>{
  vbusy=true;vrender();vgo.innerHTML='<span class="spin"></span>Validating…';
  $('#vout').innerHTML='';$('#vsum').classList.add('hide');
  const fd=new FormData();vfiles.forEach(f=>fd.append('files',f));
  try{
    const r=await fetch('/api/validate',{method:'POST',body:fd});if(!r.ok)throw new Error(await r.text());
    const {job,results}=await r.json();vres=results;
    const ok=results.filter(x=>x.status==='PASS').length;
    $('#vsumtxt').innerHTML=`<b>${ok} of ${results.length}</b> file(s) PASS`;
    $('#vrep').href='/api/download/'+job+'/Validation_Report.xlsx';
    $('#vtable').innerHTML=`<thead><tr>${SUMCOLS.map(c=>`<th class="${c[2]||''}">${c[0]}</th>`).join('')}</tr></thead><tbody>${results.map((x,i)=>`<tr>${SUMCOLS.map(c=>{
      const v=x[c[1]];if(c[1]==='status')return `<td><span class="badge ${v}">${v}</span></td>`;
      if(c[1]==='excel')return `<td>${x.status==='ERROR'?esc(v||'—'):`<a href="#vr${i}">${esc(v)}</a>`}</td>`;
      if(x.status==='ERROR'&&c[2])return '<td class="n">—</td>';
      const bad=['field_mismatches','missing','extra','duplicates','errors'].includes(c[1])&&v>0;
      return `<td class="${c[2]||''}${bad?' bad':''}">${c[1]==='accuracy'?v.toFixed(2)+'%':esc(v||(c[2]?0:'—'))}</td>`}).join('')}</tr>`).join('')}</tbody>`;
    $('#vsum').classList.remove('hide');
    $('#vout').innerHTML=results.map((x,i)=>{
      const meta=[x.state,x.ac&&'AC '+x.ac,x.part&&'Part '+x.part,x.sheet&&'sheet “'+x.sheet+'”'].filter(Boolean).map(esc).join(' · ');
      if(x.status==='ERROR')return `<section class="panel result" id="vr${i}"><div class="rhead"><span class="rname">${esc(x.excel||x.pdf)}</span><span class="badge ERROR">ERROR</span></div><ul class="issues"><li>${esc(x.error)}</li></ul></section>`;
      const types=[...new Set(x.diffs.map(d=>d.type))],tmatch=nett(x.pdf_net)===nett(x.excel_net);
      return `<section class="panel result" id="vr${i}"><div class="rhead"><span class="rname">${esc(x.excel)}</span><span class="badge ${x.status}">${x.status}</span></div>
      <div class="meta">vs ${esc(x.pdf)}${meta?' · '+meta:''}</div>
      <div class="stats"><div class="stat"><b>${x.accuracy.toFixed(2)}%</b><span>Rows exactly right</span></div>
      <div class="stat ${x.field_mismatches?'nomatch':''}"><b>${x.field_mismatches}</b><span>Field mismatches</span></div>
      <div class="stat ${x.missing?'nomatch':''}"><b>${x.missing}</b><span>Missing in Excel</span></div>
      <div class="stat ${x.extra?'nomatch':''}"><b>${x.extra}</b><span>Extra in Excel</span></div>
      <div class="stat ${x.errors?'nomatch':'match'}"><b>${x.errors}</b><span>Errors (cause FAIL)</span></div>
      <div class="stat"><b>${x.row_warnings}</b><span>Warnings (S.No / order)</span></div>
      <div class="stat ${tmatch?'match':'nomatch'}"><b>${nett(x.excel_net)}</b><span>Excel M / F / O / Total</span></div>
      <div class="stat"><b>${nett(x.pdf_net)}</b><span>PDF M / F / O / Total</span></div></div>
      ${x.warnings.length?`<ul class="warns">${x.warnings.map(w=>`<li>${esc(w)}</li>`).join('')}</ul>`:''}
      ${x.diffs.length?`<div class="filter"><label for="vf${i}">Show</label><select id="vf${i}" data-i="${i}"><option value="">All issues (${x.diff_total})</option><option value="@Error">Errors only (${x.errors})</option><option value="@Warning">Warnings only (${x.row_warnings})</option>${types.map(t=>`<option value="${esc(t)}">${esc(t)} (${x.diffs.filter(d=>d.type===t).length})</option>`).join('')}</select>
        ${x.diff_total>x.diffs.length?`<span>Showing the first ${x.diffs.length}; the report has all ${x.diff_total}.</span>`:''}</div>
        <div class="tblwrap" id="vd${i}">${diffTable(x.diffs)}</div>`:'<p class="meta" style="margin-top:12px">No differences. Every PDF voter is in the Excel file with the same details, and there are no extra rows.</p>'}</section>`}).join('');
  }catch(e){$('#vout').innerHTML=`<section class="panel result"><span class="badge ERROR">Error</span> ${esc(e.message)}</section>`}
  vgo.textContent='Validate';vbusy=false;vrender();
};
$('#vclear').onclick=()=>{vfiles=[];vres=[];vinp.value='';$('#vout').innerHTML='';$('#vsum').classList.add('hide');$('#vtable').innerHTML='';vrender()};
$('#vout').addEventListener('change',e=>{const i=e.target.dataset.i;if(i===undefined)return;const t=e.target.value;
  $('#vd'+i).innerHTML=diffTable(vres[i].diffs.filter(d=>!t||(t[0]==='@'?d.severity===t.slice(1):d.type===t)))});
</script></body></html>"""


if __name__ == "__main__":
    import uvicorn
    ap = argparse.ArgumentParser()
    ap.add_argument("--host", default="127.0.0.1")
    ap.add_argument("--port", type=int, default=8000)
    a = ap.parse_args()
    os.makedirs(JOBS_DIR, exist_ok=True)
    print(f"Open http://{a.host}:{a.port}")
    uvicorn.run(app, host=a.host, port=a.port)
