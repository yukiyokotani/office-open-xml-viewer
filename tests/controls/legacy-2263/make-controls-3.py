"""Builds the controls of cases-3.json: positioned tables that stand directly
in a header or footer (DOCX) and frames at the left of the page (DOC, DOCX).

    python3 make-controls-3.py    (needs LibreOffice's soffice and olefile)
"""
import importlib
import os
import shutil
import struct
import tempfile
import zipfile

first = importlib.import_module("make-controls")
HERE = os.path.dirname(os.path.abspath(__file__))
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS = f'xmlns:w="{W}" xmlns:r="{R}"'
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml."
BODY = ("The body text of page {0} fills several lines so that a table which "
        "reaches into the body shows whether these lines keep clear of it. ") * 5


def p(text, props=""):
    return (f'<w:p><w:pPr>{props}</w:pPr><w:r><w:t xml:space="preserve">'
            f"{text}</w:t></w:r></w:p>")


def table(name, place=None, width=2400, rows=1, height=400, overlap="", shift=""):
    """A one-column table; `place` holds the attributes of w:tblpPr, `overlap`
    and `shift` the w:tblOverlap element and the w:jc or w:tblInd element."""
    position = f"<w:tblpPr {place}/>" if place else ""
    edges = "".join(f'<w:{side} w:val="single" w:sz="8" w:space="0" w:color="C00000"/>'
                    for side in ("top", "left", "bottom", "right", "insideH", "insideV"))
    cells = "".join(
        f'<w:tr><w:trPr><w:trHeight w:val="{height}" w:hRule="exact"/></w:trPr><w:tc><w:tcPr>'
        f'<w:tcW w:w="{width}" w:type="dxa"/></w:tcPr>{p(f"{name} r{row + 1}")}</w:tc></w:tr>'
        for row in range(rows))
    return (f'<w:tbl><w:tblPr>{position}{overlap}<w:tblW w:w="{width}" w:type="dxa"/>{shift}'
            f'<w:tblBorders>{edges}</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr>'
            f'<w:tblGrid><w:gridCol w:w="{width}"/></w:tblGrid>{cells}</w:tbl>')


def place(h, v, x=None, y=None, xs=None, ys=None, dist=(180, 0, 180, 0)):
    out = [f'w:{side}FromText="{value}"' for side, value in
           zip(("left", "top", "right", "bottom"), dist) if value]
    out += [f'w:vertAnchor="{v}"', f'w:horzAnchor="{h}"']
    for name, value in (("tblpXSpec", xs), ("tblpX", x), ("tblpYSpec", ys), ("tblpY", y)):
        if value is not None:
            out.append(f'w:{name}="{value}"')
    return " ".join(out)


def package(name, pages, kind, mode, notes=()):
    """One section per page. A page is (blocks, margins); `kind` is header or
    footer, `notes` the texts of footnotes 1, 2, ..."""
    part = {"header": "hdr", "footer": "ftr"}[kind]
    body, files, rels, types = [], {}, [], []
    for index, (blocks, margins) in enumerate(pages, 1):
        if blocks is not None:
            files[f"word/{kind}{index}.xml"] = f"{HEAD}<w:{part} {NS}>{blocks}</w:{part}>"
            rels.append(f'<Relationship Id="rId{index + 10}" Type="{R}/{kind}" Target="{kind}{index}.xml"/>')
            types.append(f'<Override PartName="/word/{kind}{index}.xml" ContentType="{TYPE}{kind}+xml"/>')
        margins = {"top": 2160, "bottom": 2160, "left": 1800, "right": 1440, "body": None, "columns": "", **(margins or {})}
        reference = (f'<w:{kind}Reference w:type="default" r:id="rId{index + 10}"/>'
                     if blocks is not None else "")
        section = (f'<w:sectPr>{reference}<w:pgSz w:w="11906" w:h="16838"/>'
                   f'<w:pgMar w:top="{margins["top"]}" w:right="{margins["right"]}" '
                   f'w:bottom="{margins["bottom"]}" w:left="{margins["left"]}" '
                   f'w:header="720" w:footer="720" w:gutter="0"/>{margins["columns"]}</w:sectPr>')
        content = margins["body"]
        if content is None:
            count = 1 if kind == "header" else 7
            content = "".join(p(BODY.format(index)) for _ in range(count))
        last = index == len(pages)
        body.append(content + (section if last else f"<w:p><w:pPr>{section}</w:pPr></w:p>"))
    files["word/document.xml"] = f'{HEAD}<w:document {NS}><w:body>{"".join(body)}</w:body></w:document>'
    files["word/settings.xml"] = (
        f'{HEAD}<w:settings {NS}><w:compat><w:compatSetting w:name="compatibilityMode" '
        f'w:uri="http://schemas.microsoft.com/office/word" w:val="{mode}"/></w:compat></w:settings>')
    files["word/styles.xml"] = (
        f'{HEAD}<w:styles {NS}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" '
        'w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="20"/><w:lang w:val="en-US"/></w:rPr></w:rPrDefault>'
        '<w:pPrDefault/></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
        '<w:name w:val="Normal"/></w:style></w:styles>')
    rels += [f'<Relationship Id="rId1" Type="{R}/settings" Target="settings.xml"/>',
             f'<Relationship Id="rId2" Type="{R}/styles" Target="styles.xml"/>']
    if notes:
        marks = "".join(f'<w:footnote w:type="{kind_}" w:id="{id_}"><w:p><w:r><w:{kind_}/></w:r></w:p></w:footnote>'
                        for id_, kind_ in ((-1, "separator"), (0, "continuationSeparator")))
        texts = "".join(f'<w:footnote w:id="{id_}"><w:p><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr>'
                        f'<w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> {text}</w:t></w:r></w:p></w:footnote>'
                        for id_, text in enumerate(notes, 1))
        files["word/footnotes.xml"] = f"{HEAD}<w:footnotes {NS}>{marks}{texts}</w:footnotes>"
        rels.append(f'<Relationship Id="rId3" Type="{R}/footnotes" Target="footnotes.xml"/>')
        types.append(f'<Override PartName="/word/footnotes.xml" ContentType="{TYPE}footnotes+xml"/>')
    package_ns = "http://schemas.openxmlformats.org/package/2006/"
    files["word/_rels/document.xml.rels"] = (
        f'{HEAD}<Relationships xmlns="{package_ns}relationships">{"".join(rels)}</Relationships>')
    files["_rels/.rels"] = (
        f'{HEAD}<Relationships xmlns="{package_ns}relationships"><Relationship Id="rId1" '
        f'Type="{R}/officeDocument" Target="word/document.xml"/></Relationships>')
    types += [f'<Override PartName="/word/{part}.xml" ContentType="{TYPE}{kind_}+xml"/>'
              for part, kind_ in (("document", "document.main"), ("settings", "settings"), ("styles", "styles"))]
    files["[Content_Types].xml"] = (
        f'{HEAD}<Types xmlns="{package_ns}content-types"><Default Extension="rels" '
        'ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        f'{"".join(types)}</Types>')
    path = os.path.join(HERE, name)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as out:
        for entry in sorted(files, key=lambda key: (key != "[Content_Types].xml", key)):
            out.writestr(zipfile.ZipInfo(entry, (2026, 1, 1, 0, 0, 0)), files[entry])
    return path


ANCHORS = ("page", "margin", "text")


def anchors(kind):
    # x 150 pt and y 20 pt from each anchor.
    return [(p(f"before {h}/{v}") + table(f"{h}/{v}", place(h, v, 3000, 400)) + p(f"after {h}/{v}"), None)
            for h in ANCHORS for v in ANCHORS]


LONG = "This long paragraph of the story shows whether its lines keep clear of the table. " * 4


def flow(kind):
    deep = 10000 if kind == "footer" else 5000
    edge = 13000 if kind == "footer" else 900
    return [
        # 1 a tall table at the text, a short paragraph after it
        (p("before") + table("tall", place("text", "text", 3000, 1), rows=6) + p("after"), None),
        # 2 the same with a paragraph that needs several lines
        (p("before") + table("tall", place("text", "text", 3000, 1), rows=6) + p(LONG), None),
        # 3 the same table in the flow
        (p("before") + table("inline", rows=6) + p("after"), None),
        # 4 a page anchor inside the story: the lines before and after the table
        (p(LONG) + table("page", place("page", "page", 4000, edge), rows=3) + p(LONG), None),
        # 5 a page anchor that crosses from the story into the body
        (p("before") + table("cross", place("page", "page", 4000, edge), rows=9) + p("after"), None),
        # 6 a page anchor in the middle of the body
        (p("before") + table("body", place("page", "page", 4000, deep), rows=3) + p("after"),
         {"body": "".join(p(BODY.format(6)) for _ in range(8))}),
        # 7 aligned to the margins
        (p("before") + table("aligned", place("margin", "margin", xs="right", ys="bottom"), rows=2) + p("after"), None),
        # 8 aligned to the page
        (p("before") + table("aligned", place("page", "page", xs="center", ys="center"), rows=2) + p("after"), None),
        # 9 as wide as the text area
        (p("before") + table("wide", place("margin", "text", 1, 1), width=8600, rows=3) + p("after"), None),
        # 10 two tables at one place
        (p("before") + table("one", place("page", "page", 4000, edge), rows=2) + p("between")
         + table("two", place("page", "page", 4000, edge), rows=2) + p("after"), None),
        # 11 the first block of the story, distances on all sides
        (table("first", place("text", "text", 1, 1, dist=(400, 200, 400, 200)), rows=4) + p(LONG), None),
        # 12 zero offsets that Word ignores in the body (MS-OI29500 2.1.162)
        (p("before") + table("zero", place("text", "page"), rows=2) + p("after"), None),
        # 13 a table that ends the story but for its empty paragraph
        (p("before") + table("last", place("text", "text", 1, 1), rows=6) + p(""), None),
        # 14 below the text of the story by a large offset
        (p("before") + table("low", place("text", "text", 3000, 2400), rows=2) + p("after"), None),
    ]


FRAMES = [(width, distance, margin) for margin in (2880, 5760)
          for width, distance in ((1200, 0), (1200, 240), (2000, 240), (2000, 600), (3600, 240))]


BORDERS = "".join(f'<w:{side} w:val="single" w:sz="4" w:space="0" w:color="0000C0"/>'
                  for side in ("top", "left", "bottom", "right"))


def frames(direct):
    """Two pages. Without `direct`, a right indent marks each frame paragraph instead."""
    pages = []
    for margin in (2880, 5760):
        content = ""
        for index, (width, distance, left) in enumerate(FRAMES):
            if left != margin:
                continue
            frame = (f'<w:framePr w:w="{width}" w:hSpace="{distance}" w:wrap="around" '
                     'w:hAnchor="page" w:xAlign="left" w:yAlign="inline"/>') if direct else ""
            mark = "" if direct else f'<w:ind w:right="{1001 + index}"/>'
            content += p(f"w{width} d{distance}", f"{frame}<w:pBdr>{BORDERS}</w:pBdr>{mark}")
            content += p(f"Text beside the frame of {width} twips with a distance of {distance} twips. " * 3)
        pages.append((None, {"left": margin, "body": content}))
    return pages


def left_of_page(data):
    """Replaces the properties of each marked paragraph by those of its frame."""
    for index, (width, distance, _) in enumerate(FRAMES):
        mark = struct.pack("<H", 1001 + index)
        found = [at for at in range(0, len(data) - 1) if data[at:at + 2] == mark
                 and data[at - 2:at] in (b"\x0e\x84", b"\x5d\x84")]
        assert found, index
        # The PAPX: its size in words, then istd and the properties.
        page = found[0] // 512 * 512
        count = data[page + 511]
        starts = {data[page + 4 * (count + 1) + 13 * run] * 2 for run in range(count)}
        start = page + max(at for at in starts if page + at < found[0])
        if data[start]:
            first_byte, end = start + 3, start + 2 * data[start]
        else:
            first_byte, end = start + 4, start + 2 + 2 * data[start + 1]
        # sprmPPc page/margin, X left, Y inline, width, distance, wrap around.
        new = struct.pack("<HBHhHhHHHHHB", 0x261B, 0x80, 0x8418, 0, 0x8419, 0,
                          0x841A, width, 0x842F, distance, 0x2423, 2)
        new += b"".join(struct.pack("<HBBBB", 0x6424 + side, 4, 1, 2, 0) for side in range(4))
        rest = end - first_byte - len(new)
        assert rest >= 6, rest
        # No space before (4 bytes) and no page break before (3 bytes) fill it.
        threes = next(n for n in range(4) if (rest - 3 * n) % 4 == 0)
        new += b"\x07\x24\x00" * threes + b"\x13\xa4\x00\x00" * ((rest - 3 * threes) // 4)
        data[first_byte:end] = new


def main():
    for mode in (15, 14):
        for kind in ("header", "footer"):
            package(f"pos-{kind}-anchors-{mode}.docx", anchors(kind), kind, mode)
            package(f"pos-{kind}-flow-{mode}.docx", flow(kind), kind, mode)
    package("frame-left-of-page-15.docx", frames(True), "header", 15)
    with tempfile.TemporaryDirectory() as work:
        source = package("frame-source.docx", frames(False), "header", 15)
        os.makedirs(os.path.join(HERE, "src"), exist_ok=True)
        shutil.move(source, os.path.join(HERE, "src", "frame-source.docx"))
        doc = first.convert(work, "frame-source.docx", "doc")
        os.remove(os.path.join(HERE, "src", "frame-source.docx"))
        first.control(doc, "doc-13-frame-left-of-page.doc", "WordDocument", left_of_page)


if __name__ == "__main__":
    main()
