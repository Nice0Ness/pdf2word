# pdf2word

Convert a text-based PDF into a **clean, editable Word document** — real
paragraphs, real headings, real tables, no frames or text boxes.

Most free converters either drop your formatting or dump the page into a
picture of text. This one rebuilds the document structure from the PDF's own
text layer, so the `.docx` you get is something you can actually edit: press
`Enter`, retype a sentence, restyle a heading, and the text reflows like it
should.

```
pip install python-docx
sudo apt install poppler-utils     # for pdftotext
python3 pdf2word.py report.pdf -o report.docx
```

## What it recovers

| PDF structure | Rebuilt as |
|---|---|
| Large / bold / ALL-CAPS titles | Word `Heading 1`–`Heading 3` |
| Numbered clauses (`2. Fees`) | Headings, kept with their number |
| Wrapped body paragraphs | One Word paragraph, not one per line |
| Bullet lists | Native Word `List Bullet` items |
| Numbered lists | Native Word `List Number` items |
| Multi-column data | A real Word table with a visible grid |
| Page breaks | Word page breaks |

## Two engines

`--engine flow` (default) rebuilds structure and is what you want for
contracts, reports, papers, invoices, policies and anything else that is
mostly prose. The output is fully editable and reflowable.

`--engine layout` uses LibreOffice's PDF import, which preserves the exact
position of every line by putting text inside frames. Use it when the page is
a designed artifact — a poster, a brochure, a certificate — and it must look
pixel-identical rather than be easy to edit.

```bash
python3 pdf2word.py brochure.pdf --engine layout
```

## Usage

```bash
# simple
python3 pdf2word.py input.pdf

# choose the output path and get a JSON fidelity report
python3 pdf2word.py input.pdf -o out.docx --report out.json

# add a document title above the converted content
python3 pdf2word.py input.pdf --title "Service Agreement"
```

The JSON report tells you what happened, which is useful when you are checking
a conversion before delivering it:

```json
{
  "engine": "flow",
  "paragraphs_written": 14,
  "tables_written": 1,
  "text_runs": 61,
  "characters": 4210,
  "uses_text_boxes": false,
  "tables": 1
}
```

`uses_text_boxes: false` is the signal that the output is genuinely editable
rather than a visual copy.

## Limits (read this before promising a client anything)

- The PDF must contain a **text layer**. Scans and photos have none — they
  need OCR first, which this tool deliberately does not fake.
- Flow mode normalises fonts to Calibri 11 and does not carry over colours,
  images, headers/footers or columns of body text. It is a *structure* rebuild,
  not a visual clone.
- Complex nested tables and forms with fields may need a manual pass.
- Layout mode keeps positions but produces frames, which are harder to edit.

## Tests

```bash
python3 tests/test_pdf2word.py
```

The suite builds real PDFs with LibreOffice, converts them, and asserts that
headings, long paragraphs, bullets, numbered lists and tables all survive.
Requires `soffice` (LibreOffice) to generate the fixtures.

```
15 passed, 0 failed
```

## Licence

MIT.


---

If this tool saves you time, you can support its maintenance on Afdian: https://afdian.com/a/docstoolkit
