#!/usr/bin/env python3
"""
pdf2word — convert a text-based PDF into a clean, editable .docx.

Engines:
  flow   (default) Rebuild real Word paragraphs, lists and tables from the PDF
         text layer, using word geometry to recover structure. Output is
         editable and reflowable. Best for reports, contracts, papers,
         invoices and policies.
  layout Keep the exact visual positions using LibreOffice's PDF import, which
         places text inside frames. Best for posters and designed brochures.

Usage:
  python3 pdf2word.py input.pdf [-o out.docx] [--engine flow|layout]
  python3 pdf2word.py input.pdf --report report.json
  python3 pdf2word.py input.pdf --title "Service Agreement"
"""

import argparse
import html
import json
import os
import re
import shutil
import statistics
import subprocess
import sys
import tempfile
import zipfile
import xml.etree.ElementTree as ET

try:
    from docx import Document
    from docx.shared import Pt
except ImportError:
    sys.exit("python-docx is required: pip install python-docx")


NS = "{http://www.w3.org/1999/xhtml}"
BULLET_CHARS = "\u2022\u00b7\u25aa\u25e6\u2023\u2043\u25cf\u25cb\u25ba\u27a2\uf0b7"
BULLET_RE = re.compile(r"^\s*(?:[" + BULLET_CHARS + r"]|[-*\u2013\u2014](?=\s))\s*")
NUMBERED_RE = re.compile(r"^\s*(\d{1,3}[.)]|[a-zA-Z][.)]|[ivxIVX]{1,5}[.)])\s+")
SECTION_RE = re.compile(r"^\s*(\d+(?:\.\d+){0,3})\.?\s+(\S.*)$")
PAGE_NO_RE = re.compile(r"^\s*(?:page\s+)?\d{1,3}\s*(?:/|of)\s*\d{1,3}\s*$", re.I)
HEADING_MAX_WORDS = 12
GAP_PT = 8.0


def run(cmd, **kw):
    return subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                          text=True, **kw)


def parse_bbox(pdf):
    out = run(["pdftotext", "-bbox-layout", "-enc", "UTF-8", pdf, "-"])
    if out.returncode != 0:
        sys.exit("pdftotext failed: " + out.stderr.strip())
    root = ET.fromstring(out.stdout)
    pages = []
    for page in root.iter(NS + "page"):
        pblocks = []
        for block in page.iter(NS + "block"):
            lines = []
            for line in block.findall(NS + "line"):
                words = line.findall(NS + "word")
                if not words:
                    continue
                text = " ".join(html.unescape(w.text or "") for w in words)
                x0 = float(words[0].get("xMin"))
                x1 = float(words[-1].get("xMax"))
                gaps = [float(b.get("xMin")) - float(a.get("xMax"))
                        for a, b in zip(words, words[1:])]
                y0, y1 = float(line.get("yMin")), float(line.get("yMax"))
                lines.append({"text": text, "x0": x0, "x1": x1,
                              "y0": y0, "y1": y1, "h": y1 - y0, "gaps": gaps})
            if lines:
                pblocks.append(lines)
        pages.append(pblocks)
    return pages


def body_height(pages):
    hs = [ln["h"] for blocks in pages for lines in blocks
          for ln in lines if len(ln["text"]) > 40]
    return statistics.median(hs) if hs else 12.0


def is_page_number(text):
    s = text.strip()
    return bool(PAGE_NO_RE.match(s)) and len(s) < 24


def block_text(lines):
    return " ".join(l["text"] for l in lines).strip()


def only_bullet_glyphs(lines):
    t = block_text(lines).replace(" ", "")
    return bool(t) and all(c in BULLET_CHARS for c in t)


def block_bounds(lines):
    return min(l["y0"] for l in lines), max(l["y1"] for l in lines)


def overlap_ratio(a, b):
    lo, hi = max(a[0], b[0]), min(a[1], b[1])
    if hi <= lo:
        return 0.0
    return (hi - lo) / max(min(a[1] - a[0], b[1] - b[0]), 1e-6)


def merge_column_blocks(blocks):
    """Group blocks that overlap vertically (side-by-side columns of a table)."""
    groups = []
    for lines in blocks:
        b = block_bounds(lines)
        hit = None
        for g in groups:
            if overlap_ratio(b, g["bounds"]) > 0.55:
                hit = g
                break
        if hit:
            hit["blocks"].append(lines)
            hit["bounds"] = (min(hit["bounds"][0], b[0]),
                             max(hit["bounds"][1], b[1]))
        else:
            groups.append({"blocks": [lines], "bounds": b})
    return groups


def absorb_bullet_glyphs(groups):
    """A block holding only bullet glyphs belongs to the text block beside it."""
    out = []
    for g in groups:
        parts = g["blocks"]
        if len(parts) == 1 and only_bullet_glyphs(parts[0]):
            b = block_bounds(parts[0])
            target = None
            for cand in out:
                if overlap_ratio(b, cand["bounds"]) > 0.3:
                    target = cand
                    break
            if target:
                target["bullets"].extend(
                    l["y0"] for l in parts[0] if l["text"].strip())
                target["bounds"] = (min(target["bounds"][0], b[0]),
                                    max(target["bounds"][1], b[1]))
                continue
        g.setdefault("bullets", [])
        out.append(g)
    return out


def cluster_rows(all_lines):
    """Group lines that share a baseline into visual rows."""
    ordered = sorted(all_lines, key=lambda l: (round(l["y0"], 1), l["x0"]))
    rows, cur = [], []
    for ln in ordered:
        if cur and abs(ln["y0"] - cur[0]["y0"]) > max(ln["h"] * 0.6, 4):
            rows.append(cur)
            cur = [ln]
        else:
            cur.append(ln)
    if cur:
        rows.append(cur)
    return rows


def row_cells(row):
    """Split one visual row into cells at wide horizontal gaps."""
    row = sorted(row, key=lambda l: l["x0"])
    cells, cur = [], row[0]["text"].strip()
    for prev, nxt in zip(row, row[1:]):
        if nxt["x0"] - prev["x1"] > GAP_PT:
            cells.append(cur.strip())
            cur = nxt["text"].strip()
        else:
            cur += " " + nxt["text"].strip()
    cells.append(cur.strip())
    return [c for c in cells if c]


def table_from_group(all_lines):
    """Return (rows, leftover_lines). Rows need 2+ populated cells."""
    rows, leftover = [], []
    for row in cluster_rows(all_lines):
        cells = row_cells(row)
        if len(cells) >= 2:
            rows.append(cells)
        else:
            leftover.extend(row)
    return rows, leftover


def split_segments(lines):
    """Split one PDF block into logical paragraphs using sentence completion."""
    segs, cur = [], []
    for i, ln in enumerate(lines):
        cur.append(ln["text"].strip())
        nxt = lines[i + 1]["text"].strip() if i + 1 < len(lines) else None
        if nxt is None:
            break
        ends = ln["text"].rstrip().endswith((".", "!", "?", ":"))
        starts_new = nxt[:1].isupper() or bool(NUMBERED_RE.match(nxt))
        if ends and starts_new:
            segs.append(" ".join(cur))
            cur = []
    if cur:
        segs.append(" ".join(cur))
    return [s for s in segs if s.strip()]


def heading_level(text, height, body_h):
    t = text.strip()
    words = t.split()
    if not t or len(words) > HEADING_MAX_WORDS:
        return 0
    if t.endswith((".", ",", ";", ":")) and len(t) > 25:
        return 0
    bigger = height >= body_h * 1.10
    caps_ratio = sum(1 for w in words if w[:1].isupper()) / len(words)
    numbered = bool(SECTION_RE.match(t))

    if height >= body_h * 1.45:
        return 1
    if bigger and numbered and len(words) <= 9:
        return 2
    if bigger and len(words) <= 6 and not t.endswith("."):
        return 2
    if bigger and t.isupper() and len(words) <= 8:
        return 2
    if t.isupper() and len(words) <= 8 and len(t) > 3:
        return 2
    if numbered and caps_ratio >= 0.7 and len(words) <= 5 and len(t) < 60:
        return 2
    return 0


def emit_paragraph(doc, text, bullet=False):
    text = text.strip()
    if not text:
        return 0
    if bullet or BULLET_RE.match(text):
        p = doc.add_paragraph(BULLET_RE.sub("", text, count=1).strip(),
                              style="List Bullet")
        p.paragraph_format.space_after = Pt(4)
        return 1
    if NUMBERED_RE.match(text) and len(text) > 15:
        p = doc.add_paragraph(NUMBERED_RE.sub("", text, count=1).strip(),
                              style="List Number")
        p.paragraph_format.space_after = Pt(4)
        return 1
    p = doc.add_paragraph(text)
    p.paragraph_format.space_after = Pt(6)
    return 1


def split_by_bullet_positions(lines, bullet_ys):
    """Split text lines into list items, one per bullet, using y alignment."""
    if not bullet_ys:
        return None
    content = [l for l in lines
               if not only_bullet_glyphs([l]) and l["text"].strip()]
    if not content:
        return None
    ys = sorted(bullet_ys)
    starts = []
    for y in ys:
        best = min(content, key=lambda l: abs(l["y0"] - y))
        if abs(best["y0"] - y) > max(best["h"] * 0.9, 9):
            continue
        starts.append(best)
    if not starts:
        return None
    starts.sort(key=lambda l: l["y0"])
    seen, ordered = set(), []
    for s in starts:
        if id(s) not in seen:
            seen.add(id(s))
            ordered.append(s)
    items, cur = [], []
    for ln in content:
        if ordered and ln is ordered[0]:
            if cur:
                items.append(" ".join(cur))
            cur = [ln["text"].strip()]
            ordered.pop(0)
        else:
            cur.append(ln["text"].strip())
    if cur:
        items.append(" ".join(cur))
    return [i for i in items if i.strip()]


def page_bullet_positions(blocks):
    """All y positions of standalone bullet glyphs on a page."""
    ys = []
    for lines in blocks:
        if only_bullet_glyphs(lines):
            ys.extend(l["y0"] for l in lines if l["text"].strip())
    return sorted(ys)


def build_flow(pages, doc):
    body_h = body_height(pages)
    paras = tables = 0
    for idx, blocks in enumerate(pages):
        for group in merge_column_blocks(blocks):
            parts = group["blocks"]
            flat = [l for p in parts for l in p]
            bullet_ys = []
            for p in parts:
                if only_bullet_glyphs(p):
                    bullet_ys.extend(l["y0"] for l in p if l["text"].strip())
            bullet_ys.sort()

            if len(parts) > 1:
                table_lines = [l for l in flat if not only_bullet_glyphs([l])]
                rows, leftover = table_from_group(table_lines)
                widths = {len(r) for r in rows}
                populated_cols = max(
                    (sum(1 for i in range(max(len(r) for r in rows))
                         if any(i < len(r) and r[i].strip() for r in rows))), 0) if rows else 0
                if len(rows) >= 2 and populated_cols >= 2 and len(widths) <= 2:
                    cols = max(len(r) for r in rows)
                    t = doc.add_table(rows=0, cols=cols)
                    t.style = "Table Grid"
                    for r in rows:
                        cells = t.add_row().cells
                        for i in range(cols):
                            cells[i].text = r[i] if i < len(r) else ""
                    tables += 1
                    if leftover:
                        paras += emit_paragraph(
                            doc, " ".join(l["text"] for l in leftover))
                    continue

            text = " ".join(l["text"] for l in flat).strip()
            if not text or is_page_number(text):
                continue

            if bullet_ys:
                items = split_by_bullet_positions(flat, bullet_ys)
                if items and len(items) > 1:
                    for item in items:
                        paras += emit_paragraph(doc, item, bullet=True)
                    continue

            for j, seg in enumerate(split_segments(flat) or [text]):
                lvl = (heading_level(seg, max(l["h"] for l in flat), body_h)
                       if j == 0 else 0)
                if lvl:
                    doc.add_heading(seg, level=min(lvl, 3))
                    paras += 1
                else:
                    paras += emit_paragraph(doc, seg)

        if idx < len(pages) - 1 and blocks:
            doc.add_page_break()
    return paras, tables


def build_layout(pdf, out_docx):
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        sys.exit("LibreOffice is required for --engine layout")
    with tempfile.TemporaryDirectory() as td:
        r = run([soffice, "--headless", "--infilter=writer_pdf_import",
                 "--convert-to", "docx", pdf, "--outdir", td])
        produced = [f for f in os.listdir(td) if f.endswith(".docx")]
        if not produced:
            sys.exit("LibreOffice conversion failed: " + r.stderr.strip()[:400])
        shutil.move(os.path.join(td, produced[0]), out_docx)
    return out_docx


def docx_stats(path):
    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml").decode("utf8")
    runs = re.findall(r"<w:t[^>]*>([^<]*)</w:t>", xml)
    return {
        "text_runs": len(runs),
        "characters": sum(len(r) for r in runs),
        "uses_text_boxes": "txbxContent" in xml,
        "tables": xml.count("<w:tbl>"),
        "paragraphs": len(re.findall(r"<w:p[ >]", xml)),
    }


def main():
    ap = argparse.ArgumentParser(description="Convert a text PDF into an editable .docx")
    ap.add_argument("pdf")
    ap.add_argument("-o", "--out")
    ap.add_argument("--engine", choices=["flow", "layout"], default="flow")
    ap.add_argument("--report")
    ap.add_argument("--title")
    args = ap.parse_args()

    if not os.path.isfile(args.pdf):
        sys.exit("no such file: " + args.pdf)
    out = args.out or os.path.splitext(args.pdf)[0] + ".docx"

    if args.engine == "layout":
        build_layout(args.pdf, out)
        paras = tables = 0
    else:
        pages = parse_bbox(args.pdf)
        doc = Document()
        doc.styles["Normal"].font.name = "Calibri"
        doc.styles["Normal"].font.size = Pt(11)
        if args.title:
            doc.add_heading(args.title, level=0)
        paras, tables = build_flow(pages, doc)
        doc.save(out)

    report = {
        "input": os.path.abspath(args.pdf),
        "output": os.path.abspath(out),
        "engine": args.engine,
        "paragraphs_written": paras,
        "tables_written": tables,
        **docx_stats(out),
    }
    if args.report:
        with open(args.report, "w", encoding="utf8") as fh:
            json.dump(report, fh, indent=2, ensure_ascii=False)
    print(json.dumps(report, indent=2, ensure_ascii=False))


if __name__ == "__main__":
    main()
