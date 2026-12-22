"""Builds the controls of cases-4.json: the body of a page beside a positioned
table that stands directly in its header or footer.

    python3 make-controls-4.py
"""
import importlib

third = importlib.import_module("make-controls-3")
p, table, place, package = third.p, third.table, third.place, third.package

# The page is 11906 x 16838 twips, its text area 1800..10466 x 2160..14678.
PAGE_HEIGHT = 16838
NEVER = '<w:tblOverlap w:val="never"/>'
TEXT = "Body text of case {0} shows whether its lines keep clear of the table of the story. "
NOTES = tuple(f"Footnote {n} of the case with notes. " + "It takes a second line on the page. " * 3
              for n in (1, 2))


def reference(note):
    return f'<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="{note}"/></w:r>'


def noted(text, note):
    return p(text).replace("</w:p>", f"{reference(note)}</w:p>")


def story(kind, case, x, y, width, rows, height=400, **more):
    """The story of a case. In a footer the table is mirrored on the page, so
    that it reaches into the body from below."""
    top = y if kind == "header" else PAGE_HEIGHT - y - rows * height
    return (p(f"{case} story") + table(f"{case} {kind}", place("page", "page", x, top), width=width, rows=rows,
                                       height=height, **more) + p(""))


def beside(kind):
    cases = []

    def case(x, y, width, rows, body, columns="", **more):
        name = f"c{len(cases) + 1}"
        cases.append((story(kind, name, x, y, width, rows, **more), {"body": body(name), "columns": columns}))

    def flow(before=1, after=2, **more):
        """Text, a table of the body in the flow, text."""
        return lambda name: (p(TEXT.format(name) * before)
                             + table(f"{name} body", **{"width": 5000, "rows": 6, **more})
                             + p(TEXT.format(name) * after))

    # A header table from 900 to 5700, a footer table from 11138 to 15938.
    # In a footer case the body table starts lower, to meet the table.
    low = 1 if kind == "header" else 42
    # 1 room at the left of the story table
    case(8000, 900, 2200, 12, flow(low))
    # 2 room only at the right of the story table
    case(1800, 900, 2400, 12, flow(low, width=4000))
    # 3 too little room beside it, room above or below it
    case(1800, 900, 2400, 12, flow(low, width=7600))
    # 4 the story table is as wide as the text
    case(1800, 900, 8666, 12, flow(low))
    # 5 a story table in the middle of the page, across the rows of the body table
    case(1800, 6000, 2400, 8, flow(1, width=7600, rows=24))
    # 6 the same with a story table as wide as the text
    case(1800, 6000, 8666, 8, flow(1, width=7600, rows=24))
    # 7 the body table is wider than the text and longer than the page
    case(8000, 900, 2200, 12, flow(low, width=10000, rows=40))
    # 8 it is as wide as the text and longer than the page
    case(1800, 900, 2400, 12, flow(low, width=8666, rows=40))
    # 9 the body table touches the distance to the text only: 180 twips, 100 are free
    case(6900, 900, 2400, 12, flow(low))
    # 10-13 a positioned table of the body over the story table; tblOverlap:
    # absent, "never" in the body, in the story, in both
    spot = 3000 if kind == "header" else PAGE_HEIGHT - 3000 - 6 * 400
    for body_overlap, story_overlap in (("", ""), (NEVER, ""), ("", NEVER), (NEVER, NEVER)):
        case(3000, 900, 2400, 12, lambda name, o=body_overlap: (
            table(f"{name} body", place("page", "page", 4000, spot), rows=6, overlap=o)
            + p(TEXT.format(name) * 6)), overlap=story_overlap)
    # 14-16 an indent, a centred and a right-aligned table in the story, and
    # the same in the body at the other side of the page
    for shift in ('<w:tblInd w:w="800" w:type="dxa"/>', '<w:jc w:val="center"/>', '<w:jc w:val="right"/>'):
        case(3000, 900, 2400, 12, lambda name, s=shift: (
            table(f"{name} body", place("page", "page", 3000, 8000), rows=2, shift=s)
            + p(TEXT.format(name) * 40)), shift=shift)
    # 17 paragraphs only, the story table in the middle of the text
    case(4500, 5000, 2400, 12, lambda name: "".join(p(TEXT.format(name) * 8) for _ in range(6)))
    # 18 footnotes of the text, and a story table that reaches the end of the text area
    case(1800, 9000 if kind == "header" else 2238, 2400, 14, lambda name: (
        noted(TEXT.format(name) * 3, 1) + p(TEXT.format(name) * 6)))
    # 19 a footnote in a body table that has too little room beside the story table
    case(1800, 900, 2400, 12, lambda name: (
        p(TEXT.format(name) * low) + table(f"{name} body", width=7600, rows=6).replace(
            f"{name} body r2</w:t></w:r>", f"{name} body r2</w:t></w:r>{reference(2)}")
        + p(TEXT.format(name) * 2)))
    two = '<w:cols w:num="2" w:space="666"/>'
    # 20 two columns, the story table over the first
    case(1800, 900, 2400, 12, lambda name: p(TEXT.format(name) * 40), columns=two)
    # 21 two columns, the story table over both
    case(4500, 900, 2400, 12, lambda name: p(TEXT.format(name) * 40), columns=two)
    # 22 two columns with a body table in the first, which the story table reaches
    case(1800, 900, 2400, 12, flow(low // 2 or 1, after=30, width=3800), columns=two)
    return cases


def covered(kind):
    """Pages on which the body table or the text has no room at all."""
    cases = []

    def case(x, y, width, rows, height, body):
        name = f"n{len(cases) + 1}"
        cases.append((story(kind, name, x, y, width, rows, height), {"body": body(name)}))

    def flow(**more):
        return lambda name: (p(f"{name} before") + table(f"{name} body", **{"rows": 3, **more}) + p(f"{name} after"))

    # 1 a narrow story table along the whole text area, no room beside it
    case(1800, 900, 2400, 15, 1000, flow(width=7600))
    # 2 the same beside a body table it does not meet
    case(8000, 900, 2200, 15, 1000, flow(width=5000))
    # 3 a strip in the page margin that reaches 200 twips into the text
    case(400, 900, 1600, 15, 1000, flow(width=7600))
    # 4 some room above or below the story table, too little for one row
    case(1800, 900, 8666, 11, 1000, flow(width=7600, rows=2, height=3600))
    # 5 a story table over the whole text area, with a body table
    case(1800, 900, 8666, 15, 1000, flow(width=7600))
    # 6 the same with text only
    case(1800, 900, 8666, 15, 1000, lambda name: p(f"{name} first") + p(f"{name} second"))
    return cases


def main():
    for mode in (15, 14):
        for kind in ("header", "footer"):
            package(f"beside-{kind}-{mode}.docx", beside(kind), kind, mode, NOTES)
            package(f"beside-{kind}-covered-{mode}.docx", covered(kind), kind, mode)


if __name__ == "__main__":
    main()
