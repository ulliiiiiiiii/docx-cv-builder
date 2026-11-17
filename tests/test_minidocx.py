import zipfile
from xml.dom import minidom

import pytest

import example_cv
from minidocx import TEXT_W, Para, Run, Table, write_docx


def test_every_part_is_well_formed_xml(tmp_path):
    path = tmp_path / "cv.docx"
    example_cv.build(str(path))
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        for name in names:
            minidom.parseString(z.read(name))
    assert {"word/document.xml", "word/styles.xml", "word/numbering.xml", "word/header1.xml"} <= set(names)


def test_schema_order_and_word_rules(tmp_path):
    path = tmp_path / "doc.docx"
    blocks = [Para([Run("Point & more", bold=True)], bullet=True, border_bottom=("000000", 6), keep_next=True,
                   right_tab=9000, align="right"),
              Table(widths=[TEXT_W // 2, TEXT_W - TEXT_W // 2], rows=[[[Para([Run("a")])], []]])]
    write_docx(path, blocks, title="T", author="A")
    doc = zipfile.ZipFile(path).read("word/document.xml").decode()
    ppr = doc[doc.index("<w:pPr>"):doc.index("</w:pPr>")]
    order = [ppr.index(tag) for tag in ("<w:keepNext/>", "<w:numPr>", "<w:pBdr>", "<w:tabs>", "<w:spacing", "<w:ind",
                                         "<w:jc")]
    assert order == sorted(order)
    assert "Point &amp; more" in doc
    assert doc.index("</w:tbl>") < doc.index("<w:p>", doc.index("</w:tbl>"))  # a paragraph follows the table
    sect = doc[doc.index("<w:sectPr>"):]
    assert sect.startswith('<w:sectPr><w:headerReference')
    assert '<w:tcW w:w="4819" w:type="dxa"/>' in doc and '<w:gridCol w:w="4819"/>' in doc


def test_table_widths_must_add_up(tmp_path):
    with pytest.raises(ValueError, match="text width"):
        write_docx(tmp_path / "bad.docx", [Table(widths=[1000, 1000], rows=[])], title="T", author="A")
