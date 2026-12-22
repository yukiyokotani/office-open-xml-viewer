"""Builds the control of cases-5.json: borders with w:shadow (ECMA-376
17.3.4) on runs, paragraphs and pages, each beside the same border without it.

    python3 make-controls-5.py
"""
import importlib

third = importlib.import_module("make-controls-3")
p, package = third.p, third.package


def edge(name, shadow, size=8, space=0, style="single", color="C00000"):
    return (f'<w:{name} w:val="{style}" w:sz="{size}" w:space="{space}" w:color="{color}"'
            + (' w:shadow="1"' if shadow else "") + "/>")


def run(text, border="", size=20):
    return (f'<w:r><w:rPr><w:sz w:val="{size}"/>{border}</w:rPr>'
            f'<w:t xml:space="preserve">{text}</w:t></w:r>')


def line(*runs, props='<w:spacing w:after="240"/>'):
    return f'<w:p><w:pPr>{props}</w:pPr>{"".join(runs)}</w:p>'


def pair(label, **facts):
    """The label, the border without and the border with the shadow."""
    size = facts.pop("font", 20)
    return line(run(f"{label}: "), run("plain", edge("bdr", False, **facts), size), run("    "),
                run("shadow", edge("bdr", True, **facts), size), run(" end"))


def runs():
    first = [pair(f"sz {size}", size=size) for size in (2, 4, 6, 8, 12, 18, 24, 36, 48)]
    first += [pair(f"sz 8 space {space}", space=space) for space in (1, 4)]
    first += [pair(f"{style} sz {size}", style=style, size=size)
              for style in ("double", "triple", "dashed", "dotted", "thick", "thinThickSmallGap", "wave")
              for size in (8, 24)]
    first += [pair("font 36", size=8, font=72)]
    with_shadow, without = edge("bdr", True, 12), edge("bdr", False, 12)
    long = "The bordered text of this run is so long that it takes more than one line of the page. " * 2
    second = [
        line(run("wrapped: "), run(long, with_shadow), run(" end")),
        line(run("two runs, one border: "), run("first ", with_shadow), run("second", with_shadow, 32), run(" end")),
        line(run("shadow, then none: "), run("first ", with_shadow), run("second", without), run(" end")),
        line(run("none, then shadow: "), run("first ", without), run("second", with_shadow), run(" end")),
        line(run("shaded: "), run("text", with_shadow + '<w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/>'),
             run(" end")),
        line(run("right to left: "), run("text", with_shadow), run(" end"),
             props='<w:bidi/><w:spacing w:after="240"/>'),
        line(run("alone at the right edge ", with_shadow), props='<w:spacing w:after="240"/><w:jc w:val="right"/>'),
        line(run("automatic colour: "), run("text", edge("bdr", True, 12, color="auto")), run(" end")),
    ]
    return "".join(first), "".join(second)


SIDES = ("top", "left", "bottom", "right")


def paragraphs():
    def block(label, shadows, sides=SIDES, **facts):
        borders = "".join(edge(side, side in shadows, **facts) for side in SIDES if side in sides)
        # The empty paragraph keeps equal borders from being drawn as one box.
        return line(run(label), props=f'<w:pBdr>{borders}</w:pBdr><w:spacing w:after="120"/>') + line(props="")
    out = []
    for size in (4, 12, 24, 48):
        for shadows in ((), SIDES):
            out.append(block(f"paragraph sz {size} {'shadow' if shadows else 'plain'}", shadows, size=size, space=4))
    out += [block(f"shadow at {side} only", (side,), size=12, space=4) for side in SIDES]
    out += [block("bottom and right", ("bottom", "right"), size=12, space=4),
            block("no left and top border", SIDES, sides=("bottom", "right"), size=12, space=4),
            block("double sz 12", SIDES, size=12, space=4, style="double")]
    return "".join(out)


def page_borders(shadow, size, origin):
    borders = "".join(edge(side, shadow, size, 24 if origin == "page" else 4) for side in SIDES)
    return f'<w:pgBorders w:offsetFrom="{origin}">{borders}</w:pgBorders>'


def main():
    pages = [(None, {"body": body}) for body in (*runs(), paragraphs())]
    # package() writes "columns" at the end of w:sectPr, where w:pgBorders may stand too.
    for shadow, size, origin in ((False, 24, "page"), (True, 24, "page"), (True, 8, "page"), (True, 24, "text")):
        name = f"page border sz {size} from {origin} {'shadow' if shadow else 'plain'}"
        pages.append((None, {"body": p(name), "columns": page_borders(shadow, size, origin)}))
    package("border-shadow-15.docx", pages, "header", 15)


if __name__ == "__main__":
    main()
