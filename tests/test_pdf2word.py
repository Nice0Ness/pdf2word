#!/usr/bin/env python3
"""End-to-end tests for pdf2word. Builds PDFs, converts them, inspects the .docx."""

import os
import shutil
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
SCRIPT = os.path.join(ROOT, "pdf2word.py")
sys.path.insert(0, ROOT)

from docx import Document  # noqa: E402

PASS = FAIL = 0


def check(name, cond, detail=""):
    global PASS, FAIL
    if cond:
        PASS += 1
        print(f"  PASS  {name}")
    else:
        FAIL += 1
        print(f"  FAIL  {name} {detail}")


def make_report(path):
    from docx import Document as D
    d = D()
    d.add_heading("Quarterly Report - Q4 2026", level=1)
    d.add_paragraph("Prepared by the Operations team. This paragraph exists to check "
                    "that a long body paragraph survives conversion as one paragraph "
                    "and does not get chopped at the line breaks.")
    d.add_heading("Summary", level=2)
    t = d.add_table(rows=4, cols=3)
    t.style = "Table Grid"
    for r, row in enumerate([["Region", "Revenue", "Growth"],
                             ["North", "1,240,000", "12%"],
                             ["South", "980,500", "-3%"],
                             ["East", "1,510,000", "8%"]]):
        for c, val in enumerate(row):
            t.cell(r, c).text = val
    d.add_paragraph("All figures are provisional and subject to audit.")
    d.save(path)


def make_contract(path):
    from docx import Document as D
    d = D()
    d.add_heading("Service Agreement", level=1)
    d.add_paragraph("This Service Agreement is entered into as of 7 December 2026 by "
                    "and between the Client and the Provider, and sets out the terms "
                    "under which the Provider will supply the services described in "
                    "Schedule A. The parties agree that work product created under "
                    "this Agreement remains the property of the Client once paid.")
    d.add_heading("1. Scope of Services", level=2)
    d.add_paragraph("The Provider will deliver the following:")
    for b in ["Weekly written progress reports, delivered every Friday before 18:00.",
              "A final handover pack with source files and deployment notes.",
              "Two rounds of revisions requested in writing within ten days."]:
        d.add_paragraph(b, style="List Bullet")
    d.add_heading("2. Fees and Payment", level=2)
    d.add_paragraph("Fees are payable within 14 days of invoice. Late payments accrue "
                    "interest at 1.5% per month. Amounts exclude applicable taxes.")
    d.save(path)


def to_pdf(docx, outdir):
    subprocess.run(["soffice", "--headless", "--convert-to", "pdf", docx,
                    "--outdir", outdir], check=True,
                   stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    return os.path.join(outdir, os.path.splitext(os.path.basename(docx))[0] + ".pdf")


def convert(pdf, out):
    r = subprocess.run([sys.executable, SCRIPT,
                        pdf, "-o", out, "--report", out + ".json"],
                       capture_output=True, text=True)
    if r.returncode != 0:
        print("CONVERT STDERR:", r.stderr[:800])
    return r.returncode == 0


def paragraph_texts(path):
    return [(p.style.name, p.text.strip()) for p in Document(path).paragraphs
            if p.text.strip()]


def main():
    if not shutil.which("soffice"):
        print("skipping: LibreOffice is required to build test PDFs")
        return 1
    tmp = tempfile.mkdtemp(prefix="pdf2word-test-")
    try:
        print("report.pdf -> docx")
        src = os.path.join(tmp, "report.docx")
        make_report(src)
        pdf = to_pdf(src, tmp)
        out = os.path.join(tmp, "report_out.docx")
        check("conversion succeeds", convert(pdf, out))
        paras = paragraph_texts(out)
        text = " ".join(t for _, t in paras)
        check("title present", "Quarterly Report" in text, text[:80])
        check("long paragraph kept whole",
              any(t.startswith("Prepared by the Operations team") and t.endswith("line breaks.")
                  for _, t in paras))
        check("summary is a heading",
              any("Summary" in t and s.startswith("Heading") for s, t in paras))
        tables = Document(out).tables
        check("one table recovered", len(tables) == 1, f"got {len(tables)}")
        if tables:
            grid = [[c.text.strip() for c in row.cells] for row in tables[0].rows]
            check("table header row", grid[0] == ["Region", "Revenue", "Growth"], grid[0])
            check("table body row", grid[1] == ["North", "1,240,000", "12%"], grid[1])
        check("no text boxes",
              '"uses_text_boxes": false' in open(out + ".json").read())

        print("contract.pdf -> docx")
        src = os.path.join(tmp, "contract.docx")
        make_contract(src)
        pdf = to_pdf(src, tmp)
        out = os.path.join(tmp, "contract_out.docx")
        check("conversion succeeds", convert(pdf, out))
        paras = paragraph_texts(out)
        text = " ".join(t for _, t in paras)
        check("clause heading kept",
              any(t.startswith("1. Scope") and s.startswith("Heading") for s, t in paras),
              [p for p in paras if "Scope" in p[1]])
        bullets = [t for s, t in paras if s == "List Bullet"]
        check("three bullet items", len(bullets) == 3, bullets)
        check("first bullet complete",
              bullets and bullets[0].endswith("18:00."), bullets[:1])
        check("payment paragraph complete",
              any("1.5% per month" in t for _, t in paras))
        check("no stray bullet glyphs",
              not any(t.strip() == "\uf0b7" for _, t in paras))
        check("character count sane",
              int(__import__("json").load(open(out + ".json"))["characters"]) > 600)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    print(f"\n{PASS} passed, {FAIL} failed")
    return 0 if FAIL == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())
