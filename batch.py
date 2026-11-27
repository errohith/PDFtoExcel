#!/usr/bin/env python3
"""
batch.py - process electoral roll PDFs (files and/or folders, recursively).

Usage:  python batch.py <pdf-or-folder> [...] [--out <folder>]

Writes one <name>.xlsx + <name>.json per PDF and a master Batch_Report.xlsx.
Exit code 0 only if every file is OK.
"""
import argparse
import os
import sys

from core import process_file, write_batch_report


def collect(paths):
    found = []
    for p in paths:
        if os.path.isdir(p):
            for root, _, files in os.walk(p):
                found += [os.path.join(root, f) for f in sorted(files) if f.lower().endswith(".pdf")]
        elif p.lower().endswith(".pdf") and os.path.isfile(p):
            found.append(p)
        else:
            print(f"skipping (not a PDF or folder): {p}", file=sys.stderr)
    return found


def unique_name(pdf, used):
    """Output base name; disambiguate same-named PDFs from different sub-folders."""
    base = os.path.splitext(os.path.basename(pdf))[0]
    name, i = base, 2
    while name.lower() in used:
        name, i = f"{base}_{i}", i + 1
    used.add(name.lower())
    return name


def main(argv=None):
    ap = argparse.ArgumentParser(description="Electoral Roll PDF -> Excel (batch)")
    ap.add_argument("inputs", nargs="+", help="PDF files and/or folders")
    ap.add_argument("--out", default="out", help="output folder (default: out)")
    a = ap.parse_args(argv)

    pdfs = collect(a.inputs)
    if not pdfs:
        sys.exit("No PDF files found.")
    os.makedirs(a.out, exist_ok=True)

    used, results = set(), []
    for pdf in pdfs:
        r = process_file(pdf, a.out, unique_name(pdf, used))
        results.append(r)
        print(f"{r.status:12} {r.name}: layout {r.layout or '-'}, {r.voters} voters, {r.deleted} deleted, "
              f"{r.corrected} corrected, net {r.extracted_net} vs PDF {r.pdf_net}, issues {len(r.issues)}")
        for x in r.issues:
            print("    -", x)

    report = os.path.join(a.out, "Batch_Report.xlsx")
    write_batch_report(report, results)
    ok = sum(r.status == "OK" for r in results)
    print(f"\n{ok}/{len(results)} OK. Batch report: {report}")
    return 0 if ok == len(results) else 1


if __name__ == "__main__":
    sys.exit(main())
