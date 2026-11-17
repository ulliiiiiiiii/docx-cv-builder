"""Minimal DOCX writer, standard library only, in native Word format.

Rules Word is picky about:
- The element order in pPr/rPr/tblPr follows the OOXML schema.
- Bullets come from numbering.xml, never as a typed character.
- Tables: tblGrid AND tcW per cell in DXA, adding up to the table width.
- Every table is followed by a paragraph.
"""

import zipfile
from dataclasses import dataclass, field
from datetime import UTC, datetime
from xml.sax.saxutils import escape

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

# A4 with 2 cm margins left and right -> usable width 11906 - 2*1134 = 9638 DXA
PAGE_W, PAGE_H = 11906, 16838
MARGIN_X, MARGIN_Y = 1134, 1000
MARGIN_TOP = 1250  # room for the header
TEXT_W = PAGE_W - 2 * MARGIN_X


@dataclass
class Run:
    text: str
    bold: bool = False
    color: str | None = None
    size_pt: float | None = None
    caps: bool = False
    spacing_pt: float | None = None  # letter spacing
    tab: bool = False  # a tab instead of text (for example right-aligned in the header)

    def xml(self) -> str:
        props = []
        if self.bold:
            props.append("<w:b/>")
        if self.caps:
            props.append("<w:caps/>")
        if self.color:
            props.append(f'<w:color w:val="{self.color}"/>')
        if self.spacing_pt:
            props.append(f'<w:spacing w:val="{round(self.spacing_pt * 20)}"/>')
        if self.size_pt:
            half = round(self.size_pt * 2)
            props.append(f'<w:sz w:val="{half}"/><w:szCs w:val="{half}"/>')
        rpr = f"<w:rPr>{''.join(props)}</w:rPr>" if props else ""
        if self.tab:
            return f"<w:r>{rpr}<w:tab/></w:r>"
        return f'<w:r>{rpr}<w:t xml:space="preserve">{escape(self.text)}</w:t></w:r>'


@dataclass
class Para:
    runs: list[Run] = field(default_factory=list)
    before_pt: float = 0
    after_pt: float = 0
    bullet: bool = False
    border_bottom: tuple[str, int] | None = None  # (colour, width in 1/8 pt)
    border_top: tuple[str, int] | None = None
    keep_next: bool = False
    line: float = 1.1
    align: str | None = None  # "right" | "center"
    ind_right: int = 0  # DXA, for example for a short signature line
    right_tab: int | None = None  # right-aligned tab stop (DXA)

    def xml(self) -> str:
        # order required by the schema: keepNext, numPr, pBdr, tabs, spacing, ind, jc
        ppr = []
        if self.keep_next:
            ppr.append("<w:keepNext/>")
        if self.bullet:
            ppr.append('<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>')
        borders = []
        if self.border_top:
            color, size = self.border_top
            borders.append(f'<w:top w:val="single" w:sz="{size}" w:space="3" w:color="{color}"/>')
        if self.border_bottom:
            color, size = self.border_bottom
            borders.append(f'<w:bottom w:val="single" w:sz="{size}" w:space="3" w:color="{color}"/>')
        if borders:
            ppr.append(f"<w:pBdr>{''.join(borders)}</w:pBdr>")
        if self.right_tab is not None:
            ppr.append(f'<w:tabs><w:tab w:val="right" w:pos="{self.right_tab}"/></w:tabs>')
        ppr.append(f'<w:spacing w:before="{round(self.before_pt * 20)}" '
                   f'w:after="{round(self.after_pt * 20)}" w:line="{round(self.line * 240)}" '
                   f'w:lineRule="auto"/>')
        if self.bullet or self.ind_right:
            left = ' w:left="227" w:hanging="227"' if self.bullet else ""
            right = f' w:right="{self.ind_right}"' if self.ind_right else ""
            ppr.append(f"<w:ind{left}{right}/>")
        if self.align:
            ppr.append(f'<w:jc w:val="{self.align}"/>')
        return f"<w:p><w:pPr>{''.join(ppr)}</w:pPr>{''.join(r.xml() for r in self.runs)}</w:p>"


@dataclass
class Table:
    """Borderless table, as in a classic tabular CV."""

    widths: list[int]
    rows: list[list[list[Para]]]  # row -> cell -> paragraphs
    boxed: list[bool] | None = None  # per column: cell with a border (for example a photo box)
    row_height: int | None = None  # minimum height per row (DXA)
    box_color: str = "B8C2CC"

    def xml(self) -> str:
        if sum(self.widths) != TEXT_W:
            raise ValueError("column widths must add up to the text width")
        nil = "".join(f'<w:{side} w:val="nil"/>'
                      for side in ("top", "left", "bottom", "right", "insideH", "insideV"))
        grid = "".join(f'<w:gridCol w:w="{w}"/>' for w in self.widths)
        rows = []
        for row in self.rows:
            cells = []
            for col, (width, paras) in enumerate(zip(self.widths, row)):
                body = "".join(p.xml() for p in paras) or Para().xml()
                tcpr = f'<w:tcW w:w="{width}" w:type="dxa"/>'  # order: tcW, tcBorders, vAlign
                if self.boxed and self.boxed[col]:
                    box = "".join(f'<w:{s} w:val="single" w:sz="6" w:space="0" w:color="{self.box_color}"/>'
                                  for s in ("top", "left", "bottom", "right"))
                    tcpr += f'<w:tcBorders>{box}</w:tcBorders><w:vAlign w:val="center"/>'
                cells.append(f"<w:tc><w:tcPr>{tcpr}</w:tcPr>{body}</w:tc>")
            height = (f'<w:trHeight w:val="{self.row_height}" w:hRule="atLeast"/>'
                      if self.row_height else "")
            rows.append(f"<w:tr><w:trPr><w:cantSplit/>{height}</w:trPr>{''.join(cells)}</w:tr>")
        return (
            f'<w:tbl><w:tblPr><w:tblW w:w="{TEXT_W}" w:type="dxa"/><w:tblBorders>{nil}</w:tblBorders>'
            '<w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/>'
            '<w:right w:w="113" w:type="dxa"/></w:tblCellMar><w:tblLook w:val="0000"/></w:tblPr>'
            f"<w:tblGrid>{grid}</w:tblGrid>{''.join(rows)}</w:tbl>"
            + Para(after_pt=0, line=0.5).xml()  # Word wants a paragraph after a table
        )


def _styles(font: str, text_color: str, size_pt: float, lang: str = "de-DE") -> str:
    half = round(size_pt * 2)
    return (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="{W_NS}">'
        "<w:docDefaults><w:rPrDefault><w:rPr>"
        f'<w:rFonts w:ascii="{font}" w:hAnsi="{font}" w:eastAsia="{font}" w:cs="{font}"/>'
        f'<w:color w:val="{text_color}"/><w:sz w:val="{half}"/><w:szCs w:val="{half}"/>'
        f'<w:lang w:val="{lang}"/></w:rPr></w:rPrDefault>'
        '<w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="264" w:lineRule="auto"/></w:pPr>'
        "</w:pPrDefault></w:docDefaults>"
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>'
        "<w:qFormat/></w:style>"
        '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/>'
        '<w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/><w:tblPr>'
        '<w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/>'
        '<w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/>'
        '<w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>'
        "</w:styles>"
    )


def _numbering(bullet_color: str) -> str:
    return (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="{W_NS}">'
        '<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="singleLevel"/>'
        '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/>'
        '<w:lvlText w:val="•"/><w:lvlJc w:val="left"/>'
        '<w:pPr><w:ind w:left="227" w:hanging="227"/></w:pPr>'
        f'<w:rPr><w:color w:val="{bullet_color}"/></w:rPr></w:lvl></w:abstractNum>'
        '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>'
    )


CONTENT_TYPES = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
    '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>'
    '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>'
    '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>'
    '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
    '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
    "</Types>"
)
ROOT_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
    '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>'
    "</Relationships>"
)
DOC_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>'
    '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>'
    '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>'
    "</Relationships>"
)
SETTINGS = (
    f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="{W_NS}">'
    '<w:defaultTabStop w:val="708"/><w:compat><w:compatSetting w:name="compatibilityMode" '
    'w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>'
)


def write_docx(path, blocks: list[Para | Table], *, title: str, author: str,
               header: list[Para] | None = None,
               font: str = "Calibri", text_color: str = "1F2933", size_pt: float = 10.5,
               accent: str = "1F6F8B", lang: str = "de-DE") -> None:
    body = "".join(b.xml() for b in blocks)
    header_xml = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                  f'<w:hdr xmlns:w="{W_NS}" xmlns:r="{R_NS}">'
                  f"{''.join(p.xml() for p in header or [Para()])}</w:hdr>")
    # headerReference has to be the first child of sectPr
    sect = (f'<w:sectPr><w:headerReference w:type="default" r:id="rId4"/>'
            f'<w:pgSz w:w="{PAGE_W}" w:h="{PAGE_H}"/>'
            f'<w:pgMar w:top="{MARGIN_TOP}" w:right="{MARGIN_X}" w:bottom="{MARGIN_Y}" '
            f'w:left="{MARGIN_X}" w:header="567" w:footer="567" w:gutter="0"/></w:sectPr>')
    document = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<w:document xmlns:w="{W_NS}" xmlns:r="{R_NS}"><w:body>{body}{sect}</w:body></w:document>')
    now = datetime.now(UTC).strftime("%Y-%m-%dT%H:%M:%SZ")
    core = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
        'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        f"<dc:title>{escape(title)}</dc:title><dc:creator>{escape(author)}</dc:creator>"
        f'<dcterms:created xsi:type="dcterms:W3CDTF">{now}</dcterms:created></cp:coreProperties>'
    )
    app = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
           '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
           "<Application>Microsoft Office Word</Application></Properties>")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", CONTENT_TYPES)
        z.writestr("_rels/.rels", ROOT_RELS)
        z.writestr("word/document.xml", document)
        z.writestr("word/_rels/document.xml.rels", DOC_RELS)
        z.writestr("word/styles.xml", _styles(font, text_color, size_pt, lang))
        z.writestr("word/numbering.xml", _numbering(accent))
        z.writestr("word/settings.xml", SETTINGS)
        z.writestr("word/header1.xml", header_xml)
        z.writestr("docProps/core.xml", core)
        z.writestr("docProps/app.xml", app)
