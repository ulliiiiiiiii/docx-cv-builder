# docx-cv-builder

Write native Word files with nothing but the Python standard library, plus a ready example that
builds a one-page CV. `minidocx.py` is about 250 lines: paragraphs with runs, bullets, borders, tab
stops and alignment, borderless tables with fixed column widths, a header and document properties.

Word is picky about details that generic XML writers get wrong. minidocx follows them:

- the element order inside pPr, rPr and tblPr is the one the OOXML schema demands
- bullets come from numbering.xml, never as a typed character, so they stay real list items
- tables carry both tblGrid and a tcW per cell in DXA, adding up to the table width (checked)
- every table is followed by a paragraph
- the headerReference is the first child of sectPr

## Example

```sh
git clone https://github.com/ulliiiiiiiii/docx-cv-builder
cd docx-cv-builder
python3 example_cv.py cv.docx
```

builds the CV of a made-up person, A4 with 2 cm margins. For a PDF, let LibreOffice convert it:
`soffice --headless --convert-to pdf cv.docx`.

## API

```python
from minidocx import TEXT_W, Para, Run, Table, write_docx

write_docx("out.docx", [
    Para([Run("Title", bold=True, size_pt=20)]),
    Para([Run("A bullet point")], bullet=True),
    Table(widths=[2000, TEXT_W - 2000], rows=[[[Para([Run("2024")])], [Para([Run("What happened")])]]]),
], title="Example", author="Me", lang="en-GB")
```

- `Run(text, bold, color, size_pt, caps, spacing_pt, tab)`
- `Para(runs, before_pt, after_pt, bullet, border_bottom, border_top, keep_next, line, align, ind_right, right_tab)`
- `Table(widths, rows, boxed, row_height, box_color)`, with widths in DXA that add up to `TEXT_W`
- `write_docx(path, blocks, title, author, header, font, text_color, size_pt, accent, lang)`

`docProps/app.xml` names Microsoft Office Word as the application.

## Tests

`pytest` checks that every part is well-formed XML and that the rules above hold.

## License

MIT
