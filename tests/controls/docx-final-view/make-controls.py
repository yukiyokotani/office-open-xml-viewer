"""Word controls for the final view of tracked deletions (ECMA-376 17.13.5).

Every case starts a page with a caption; "x" text is deleted and must not
show. Export each file twice: without markup and with all markup.
"""
import pathlib
import zipfile

NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
OUT = pathlib.Path(__file__).parent
_id = [100]


def at(extra=''):
    _id[0] += 1
    return f'w:id="{_id[0]}" w:author="Reviewer" w:date="2024-01-01T00:00:00Z"{extra}'


def r(text, tag='t'):
    return f'<w:r><w:{tag} xml:space="preserve">{text}</w:{tag}></w:r>'


def dele(text):
    return f'<w:del {at()}>{r(text, "delText")}</w:del>'


def ins(text):
    return f'<w:ins {at()}>{r(text)}</w:ins>'


def mark(kind):
    return f'<w:rPr><w:{kind} {at()}/></w:rPr>' if kind else ''


def p(content='', ppr='', m='', tail=''):
    """tail: w:sectPr, which follows the mark properties."""
    inner = ppr + mark(m) + tail
    return f'<w:p>{f"<w:pPr>{inner}</w:pPr>" if inner else ""}{content}</w:p>'


def gone(text='x', ppr='', tail=''):
    return p(dele(text), ppr, 'del', tail)


# Three property sets that tell the paragraphs apart.
A = '<w:shd w:val="clear" w:color="auto" w:fill="BDD7EE"/><w:spacing w:before="240" w:after="240"/><w:ind w:left="1440"/>'
B = '<w:shd w:val="clear" w:color="auto" w:fill="F8CBAD"/><w:spacing w:before="480" w:after="480"/><w:jc w:val="right"/>'
C = '<w:shd w:val="clear" w:color="auto" w:fill="C6E0B4"/><w:spacing w:before="720" w:after="0"/><w:jc w:val="center"/>'
END = p(r('Next plain paragraph.'))
_first = [True]


def case(title, *blocks):
    ppr = '' if _first[0] else '<w:pageBreakBefore/>'
    _first[0] = False
    cap = f'<w:p><w:pPr>{ppr}</w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">{title}</w:t></w:r></w:p>'
    return cap + ''.join(blocks) + END


def num(i, lvl=0):
    return f'<w:numPr><w:ilvl w:val="{lvl}"/><w:numId w:val="{i}"/></w:numPr>'


def cell(content, tcpr=''):
    return f'<w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/>{tcpr}</w:tcPr>{content}</w:tc>'


def row(cells, trpr='', kind=''):
    t = trpr + (f'<w:{kind} {at()}/>' if kind else '')
    return f'<w:tr>{f"<w:trPr>{t}</w:trPr>" if t else ""}{"".join(cells)}</w:tr>'


def table(*rows, cols=2):
    edges = ''.join(f'<w:{e} w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
                    for e in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'))
    return (f'<w:tbl><w:tblPr><w:tblW w:w="{2400 * cols}" w:type="dxa"/><w:tblBorders>{edges}</w:tblBorders>'
            f'<w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>'
            + '<w:gridCol w:w="2400"/>' * cols + f'</w:tblGrid>{"".join(rows)}</w:tbl>')


def plain(name, trpr=''):
    return row([cell(p(r(f'{name} a'))), cell(p(r(f'{name} b')))], trpr)


def gone_row(trpr=''):
    return row([cell(gone()), cell(gone())], trpr, 'del')


def sect(kind='nextPage', extra=''):
    return (f'<w:sectPr>{extra}<w:type w:val="{kind}"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440"'
            ' w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>')


def fn(i, kind='footnote'):
    return f'<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:{kind}Reference w:id="{i}"/></w:r>'


def notes(kind, items):
    seps = ''.join(f'<w:{kind} w:type="{t}" w:id="{i}"><w:p><w:r><w:{t}/></w:r></w:p></w:{kind}>'
                   for i, t in ((-1, 'separator'), (0, 'continuationSeparator')))
    body = ''.join(f'<w:{kind} w:id="{i}">{x}</w:{kind}>' for i, x in items)
    return f'{HEAD}<w:{kind}s {NS}>{seps}{body}</w:{kind}s>'


def note_p(kind, text):
    return p(f'<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:{kind}Ref/></w:r>' + r(' ' + text))


STYLES = (f'{HEAD}<w:styles {NS}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Noto Sans" w:hAnsi="Noto Sans"'
          ' w:eastAsia="Noto Sans" w:cs="Noto Sans"/><w:sz w:val="20"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr>'
          '<w:spacing w:before="0" w:after="120" w:line="300" w:lineRule="exact"/></w:pPr></w:pPrDefault></w:docDefaults>'
          '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
          '<w:style w:type="paragraph" w:styleId="S1"><w:name w:val="S1"/><w:basedOn w:val="Normal"/><w:pPr><w:ind w:left="720"/></w:pPr>'
          '<w:rPr><w:b/><w:color w:val="C00000"/></w:rPr></w:style>'
          '<w:style w:type="paragraph" w:styleId="S2"><w:name w:val="S2"/><w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="right"/></w:pPr>'
          '<w:rPr><w:i/><w:color w:val="0070C0"/></w:rPr></w:style></w:styles>')
LEVELS = ''.join(f'<w:lvl w:ilvl="{i}"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="{t}"/><w:lvlJc w:val="left"/>'
                 f'<w:pPr><w:ind w:left="{720 * (i + 1)}" w:hanging="720"/></w:pPr></w:lvl>' for i, t in enumerate(('%1.', '%1.%2.')))
NUMS = range(1, 13)
NUMBERING = (f'{HEAD}<w:numbering {NS}>' + ''.join(f'<w:abstractNum w:abstractNumId="{i}"><w:multiLevelType w:val="multilevel"/>{LEVELS}</w:abstractNum>' for i in NUMS)
             + ''.join(f'<w:num w:numId="{i}"><w:abstractNumId w:val="{i}"/></w:num>' for i in NUMS) + '</w:numbering>')


def save(name, body, mode=15, parts=None, final='', styles=STYLES):
    parts = dict(parts or {})
    kinds = {'numbering': NUMBERING, **parts}
    settings = f'{HEAD}<w:settings {NS}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="{mode}"/></w:compat></w:settings>'
    files = {'document': f'{HEAD}<w:document {NS} xmlns:r="{REL}"><w:body>{body}{sect(extra=final)}</w:body></w:document>',
             'styles': styles, 'settings': settings, **kinds}
    ct = {'document': 'document.main', 'header1': 'header', 'footer1': 'footer'}
    types = (f'{HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels"'
             ' ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
             + ''.join(f'<Override PartName="/word/{f}.xml" ContentType="{WML}.{ct.get(f, f)}+xml"/>' for f in files) + '</Types>')
    pkg = 'http://schemas.openxmlformats.org/package/2006/relationships'
    rels = f'{HEAD}<Relationships xmlns="{pkg}"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>'
    doc_rels = f'{HEAD}<Relationships xmlns="{pkg}">' + ''.join(
        f'<Relationship Id="rId_{f}" Type="{REL}/{f.rstrip("1")}" Target="{f}.xml"/>' for f in files if f != 'document') + '</Relationships>'
    with zipfile.ZipFile(OUT / name, 'w', zipfile.ZIP_DEFLATED) as z:
        def put(path, data):
            z.writestr(zipfile.ZipInfo(path, (1980, 1, 1, 0, 0, 0)), data, zipfile.ZIP_DEFLATED)
        put('[Content_Types].xml', types)
        put('_rels/.rels', rels)
        put('word/_rels/document.xml.rels', doc_rels)
        for f, data in files.items():
            put(f'word/{f}.xml', data)
    _first[0] = True


def joins():
    return ''.join((
        case('01 mark of P1 (blue) deleted; P2 (orange) kept', p(r('P1 text. '), A, 'del'), p(r('P2 text.'), B)),
        case('02 P1 (blue) wholly deleted; P2 (orange) kept', gone('x P1', A), p(r('P2 text.'), B)),
        case('03 text of P1 (blue) deleted, its mark kept', p(dele('x P1'), A), p(r('P2 text.'), B)),
        case('04 mark of P1 (blue) and text of P2 (orange) deleted', p(r('P1 text. '), A, 'del'), p(dele('x P2'), B)),
        case('05 marks of P1 (blue) and P2 (orange) deleted; P3 (green)', p(r('P1 text. '), A, 'del'), p(r('P2 text. '), B, 'del'), p(r('P3 text.'), C)),
        case('06 P1 mark deleted; P2 (orange) wholly deleted; P3 (green)', p(r('P1 text. '), A, 'del'), gone('x P2', B), p(r('P3 text.'), C)),
        case('07 P1 (blue) mark deleted; P2 (orange) is empty', p(r('P1 text.'), A, 'del'), p('', B)),
        case('08 P1 (blue) is empty, mark deleted; P2 (orange)', p('', A, 'del'), p(r('P2 text.'), B)),
        case('09 style S1 (red, bold) joins style S2 (blue, italic)', p(r('S1 text. '), '<w:pStyle w:val="S1"/>', 'del'), p(r('S2 text.'), '<w:pStyle w:val="S2"/>')),
        case('10 P2 has pageBreakBefore', p(r('P1 text. '), A, 'del'), p(r('P2 text.'), '<w:pageBreakBefore/>' + B)),
        case('11 deleted P1 has pageBreakBefore', gone('x', '<w:pageBreakBefore/>' + A), p(r('P2 text.'), B)),
        case('12 P1 (blue): kept and deleted text, mark deleted', p(r('P1 kept ') + dele('x x x '), A, 'del'), p(dele('x x x ') + r('P2 kept.'), B)),
        case('13 last deleted text before the next caption', p(r('P1 text. '), A), gone('x', B), gone('x', C)),
    ))


def boundaries():
    t = table(plain('Row 1'))
    return ''.join((
        case('01 cell: last mark deleted, text kept', table(row([cell(p(r('Cell P1.'), A) + p(r('Cell P2.'), B, 'del')), cell(p(r('b')))]))),
        case('02 cell: last paragraph wholly deleted', table(row([cell(p(r('Cell P1.'), A) + gone('x', B)), cell(p(r('b')))]))),
        case('03 cell: only paragraph wholly deleted', table(row([cell(gone('x', B)), cell(p(r('b')))]))),
        case('04 cell: first and last deleted, middle kept', table(row([cell(gone('x', A) + p(r('Middle.'), C) + gone('x', B)), cell(p(r('b')))]))),
        case('05 cell: P1 mark deleted, P2 wholly deleted (last)', table(row([cell(p(r('Cell P1.'), A, 'del') + gone('x', B)), cell(p(r('b')))]))),
        case('06 mark deleted before a table, text kept', p(r('Before the table.'), A, 'del'), t),
        case('07 wholly deleted before a table', p(r('Kept.')), gone('x', A), t),
        case('08 two tables, the paragraph between wholly deleted', t, gone('x', A), table(plain('Row 2'))),
        case('09 two tables, the mark between deleted, text kept', t, p(r('Between.'), A, 'del'), table(plain('Row 2'))),
        case('10 section end: wholly deleted paragraph (nextPage)', p(r('Kept in section 1.')), gone('x', A, sect()), p(r('Section 2.'), B)),
        case('11 section end: mark deleted, text kept (nextPage)', p(r('Ends section 1. '), A, 'del', sect()), p(r('Section 2.'), B)),
        case('12 mark deleted before the section-ending paragraph', p(r('P1 text. '), A, 'del'), p(r('Ends the section.'), B, '', sect()), p(r('Next section.'))),
        case('13 after a table, wholly deleted, then text', t, gone('x', A), p(r('P2 text.'), B)),
        case('14 the last paragraph of the body is deleted'), p(r('Last kept paragraph.'), A), gone('x', B),
    ))


def nested_cell_ends():
    """A cell that ends with a nested table and a deleted paragraph. Each
    neighbour has its own shading, size and spacing, so the paragraph Word
    leaves there tells whose properties it has (10-open-cases, case 06)."""
    def look(fill, size, before, after, indent):
        return (f'<w:shd w:val="clear" w:color="auto" w:fill="{fill}"/><w:spacing w:before="{before}" w:after="{after}"'
                f' w:line="240" w:lineRule="auto"/><w:ind w:left="{indent}"/>', f'<w:sz w:val="{size}"/>')

    blue, green, teal = look('BDD7EE', 16, 100, 60, 0), look('C6E0B4', 28, 240, 120, 100), look('70C8B8', 24, 300, 20, 200)
    orange, purple = look('F8CBAD', 36, 360, 180, 300), look('D9C3EC', 44, 480, 240, 400)
    grey, pink = look('D0CECE', 12, 140, 40, 500), look('FFC0D8', 20, 200, 80, 600)

    def q(text, props, mark_deleted=False, text_deleted=False):
        ppr, rpr = props
        deleted = f'<w:del {at()}/>' if mark_deleted else ''
        run = f'<w:r><w:rPr>{rpr}</w:rPr><w:{"delText" if text_deleted else "t"} xml:space="preserve">{text}</w:{"delText" if text_deleted else "t"}></w:r>' if text else ''
        run = f'<w:del {at()}>{run}</w:del>' if text_deleted else run
        return f'<w:p><w:pPr>{ppr}<w:rPr>{deleted}{rpr}</w:rPr></w:pPr>{run}</w:p>'

    def x(props, text='x'):
        return q(text, props, True, True)

    inner = lambda: table(row([cell(q('Inner', green))]), cols=1)
    before = lambda: q('Before', blue)
    nxt = lambda: cell(q('Next', grey))
    other = lambda: cell(q('Other', pink))
    tested = lambda *end: cell(before() + inner() + ''.join(end))
    two_by_two = lambda: table(row([cell(q('In 1a', green)), cell(q('In 1b', teal))]), row([cell(q('In 2a', teal)), cell(q('In 2b', pink))])).replace('2400', '1100')
    return ''.join((
        case('01 first cell, first row: orange deleted', table(row([tested(x(orange)), nxt()]), row([other(), other()]))),
        case('02 last cell of a row: orange deleted', table(row([other(), tested(x(orange))]), row([nxt(), other()]))),
        case('03 first cell of the last row: orange deleted', table(row([other(), other()]), row([tested(x(orange)), nxt()]))),
        case('04 last cell of the last row: orange deleted', table(row([other(), other()]), row([other(), tested(x(orange))]))),
        case('05 two deleted paragraphs: orange, purple', table(row([tested(x(orange), x(purple)), nxt()]))),
        case('06 nested table of four different cells', table(row([cell(before() + two_by_two() + x(orange)), nxt()]))),
        case('07 text kept, mark deleted (orange)', table(row([tested(q('Kept', orange, True)), nxt()]))),
        case('08 text deleted, mark kept (orange)', table(row([tested(q('x', orange, False, True)), nxt()]))),
        case('09 no paragraph before the nested table', table(row([cell(inner() + x(orange)), nxt()]))),
        case('10 nothing deleted: empty orange paragraph', table(row([tested(q('', orange)), nxt()]))),
        case('11 no nested table: blue kept, orange deleted', table(row([cell(before() + x(orange)), nxt()]))),
    ))


def main():
    save('01-joins.docx', joins())
    save('02-joins-mode-14.docx', joins(), 14)
    save('03-boundaries.docx', boundaries())
    save('04-boundaries-mode-14.docx', boundaries(), 14)
    save('05-numbering.docx', ''.join((
        case('01 sixty deleted items, then a kept one', *(gone(f'x {i}', num(1)) for i in range(60)), p(r('Kept item.'), num(1))),
        case('02 second of three items deleted', p(r('One.'), num(2)), gone('x', num(2)), p(r('Two.'), num(2))),
        case('03 mark of item 1 deleted', p(r('Item one. '), num(3), 'del'), p(r('Item two.'), num(3)), p(r('Item three.'), num(3))),
        case('04 item joins a plain paragraph', p(r('Item. '), num(4), 'del'), p(r('Plain.')), p(r('Later item.'), num(4))),
        case('05 plain paragraph joins an item', p(r('Plain. '), '', 'del'), p(r('Item.'), num(5)), p(r('Later item.'), num(5))),
        case('06 text of item 2 deleted, mark kept', p(r('One.'), num(6)), p(dele('x'), num(6)), p(r('After.'), num(6))),
        case('07 deleted level 1 item, level 2 items kept', p(r('Level 1.'), num(7)), p(r('Level 2.'), num(7, 1)), gone('x', num(7)), p(r('Level 2 again.'), num(7, 1)), p(r('Level 1 again.'), num(7))),
        case('08 item 1 joins an item of another list', p(r('List A. '), num(8), 'del'), p(r('List B.'), num(9)), p(r('List A later.'), num(8)), p(r('List B later.'), num(9))),
    )))
    foot = [(1, note_p('footnote', 'x note of a deleted reference.')), (2, note_p('footnote', 'Kept note A.')),
            (3, note_p('footnote', 'x note of a deleted paragraph.')), (4, note_p('footnote', 'Kept note B.')),
            (5, p('<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>' + r(' Note P1. '), '', 'del') + p(r('Note P2.')) + gone('x note P3')),
            (6, note_p('footnote', 'Kept note of a joined paragraph.'))]
    end = [(1, note_p('endnote', 'x endnote of a deleted reference.')), (2, note_p('endnote', 'Kept endnote.'))]
    delref = lambda i, k='footnote': f'<w:del {at()}>{fn(i, k)}</w:del>'
    save('06-notes-and-references.docx', ''.join((
        case('01 deleted reference, then a kept one', p(r('Text') + delref(1) + r(' and text') + fn(2) + r('.'))),
        case('02 reference in a wholly deleted paragraph', p(dele('x') + delref(3), '', 'del'), p(r('Kept text') + fn(4) + r('.'))),
        case('03 deletions inside the note', p(r('Text') + fn(5) + r('.'))),
        case('04 kept reference, mark deleted', p(r('P1') + fn(6) + r(' '), A, 'del'), p(r('P2.'), B)),
        case('05 endnotes: deleted reference, then a kept one', p(r('Text') + delref(1, 'endnote') + r(' and text') + fn(2, 'endnote') + r('.'))),
        case('06 bookmark in a wholly deleted paragraph', p('<w:bookmarkStart w:id="1" w:name="target"/>' + dele('x') + '<w:bookmarkEnd w:id="1"/>', '', 'del'),
             p(r('Page of the bookmark: ') + '<w:fldSimple w:instr=" PAGEREF target "><w:r><w:t>6</w:t></w:r></w:fldSimple>')),
    )), parts={'footnotes': notes('footnote', foot), 'endnotes': notes('endnote', end)})
    vm = lambda v: f'<w:vMerge{v}/>'
    start, cont = vm(' w:val="restart"'), vm('')
    cd = lambda k: f'<w:{k} {at()}/>'
    save('07-tables.docx', ''.join((
        case('01 middle row deleted', table(plain('Row 1'), gone_row(), plain('Row 3'))),
        case('02 every row deleted', p(r('Before.'), A), table(gone_row(), gone_row()), p(r('After.'), B)),
        case('03 row marked deleted, its text not', table(plain('Row 1'), row([cell(p(r('Text a'))), cell(p(r('Text b')))], '', 'del'), plain('Row 3'))),
        case('04 text and marks deleted, row not marked', table(plain('Row 1'), row([cell(gone()), cell(gone())]), plain('Row 3'))),
        case('05 vertical merge: first row deleted', table(row([cell(gone(), start), cell(gone())], '', 'del'), row([cell(p(), cont), cell(p(r('Row 2 b')))]), row([cell(p(), cont), cell(p(r('Row 3 b')))]))),
        case('06 vertical merge: middle row deleted', table(row([cell(p(r('Merged a')), start), cell(p(r('Row 1 b')))]), row([cell(p(), cont), cell(gone())], '', 'del'), row([cell(p(), cont), cell(p(r('Row 3 b')))]))),
        case('07 cellDel on the second cell', table(plain('Row 1'), row([cell(p(r('Row 2 a'))), cell(gone('x'), cd('cellDel'))]), plain('Row 3'))),
        case('08 cellDel on the first cell of every row', table(*(row([cell(gone('x'), cd('cellDel')), cell(p(r(f'Row {i} b')))]) for i in (1, 2)))),
        case('09 cellIns on the second cell', table(plain('Row 1'), row([cell(p(r('Row 2 a'))), cell(p(ins('Row 2 b'), '', 'ins'), cd('cellIns'))]))),
        case('10 inserted row', table(plain('Row 1'), row([cell(p(ins('Row 2 a'), '', 'ins')), cell(p(ins('Row 2 b'), '', 'ins'))], '', 'ins'))),
        case('11 nested table wholly deleted', table(row([cell(p(r('Outer.')) + table(row([cell(gone())], '', 'del'), cols=1) + p(r('Outer end.'))), cell(p(r('b')))]))),
        case('12 deleted table between two tables', table(plain('Row 1')), table(gone_row()), table(plain('Row 2'))),
        case('13 repeated header row deleted', table(gone_row('<w:tblHeader/>'), *(plain(f'Row {i}') for i in range(1, 50)))),
    )))
    def rng(side, name, inner):
        a = at(f' w:name="{name}"')
        i = _id[0]
        return f'<w:move{side}RangeStart {a}/>{inner}<w:move{side}RangeEnd w:id="{i}"/>'
    mv = lambda side, text: f'<w:move{side} {at()}>{r(text)}</w:move{side}>'
    both = f'<w:rPr><w:ins {at()}/><w:del {at()}/></w:rPr>'
    save('08-moves-and-insertions.docx', ''.join((
        case('01 moved paragraph: source (blue) and destination', rng('From', 'm1', p(mv('From', 'x moved'), A, 'moveFrom')), p(r('Middle.'), B), rng('To', 'm1', p(mv('To', 'Moved here.'), A, 'moveTo'))),
        case('02 moveFrom mark without a range', p(mv('From', 'x moved'), A, 'moveFrom'), p(r('P2 text.'), B)),
        case('03 moveFrom mark, text not moved', p(r('P1 text. '), A, 'moveFrom'), p(r('P2 text.'), B)),
        case('04 inserted mark (blue)', p(r('P1 text. '), A, 'ins'), p(r('P2 text.'), B)),
        case('05 inserted and then deleted mark (blue)', f'<w:p><w:pPr>{A}{both}</w:pPr>{r("P1 text. ")}</w:p>', p(r('P2 text.'), B)),
        case('06 three moved list items', p(r('One.'), num(1)), *(p(mv('From', 'x'), num(1), 'moveFrom') for _ in range(3)), p(r('Two.'), num(1))),
    )))
    br = '<w:r><w:br w:type="page"/></w:r>'
    fld = lambda t: f'<w:r><w:fldChar w:fldCharType="{t}"/></w:r>'
    hdr = lambda tag, k: f'{HEAD}<w:{tag} {NS}>' + ''.join(gone() for _ in range(8)) + p(r(f'{k} text.')) + f'</w:{tag}>'
    save('09-stories-and-content.docx', ''.join((
        case('01 header and footer: eight deleted lines each'),
        case('02 page break in a deleted run, mark kept', p(f'<w:del {at()}>{br}</w:del>' + r('Text after the break.'), A)),
        case('03 page break kept, mark deleted', p(r('P1 text. ') + br, A, 'del'), p(r('P2 text.'), B)),
        case('04 deleted field over the whole paragraph', p(f'<w:del {at()}>{fld("begin")}<w:r><w:delInstrText xml:space="preserve"> PAGE </w:delInstrText></w:r>{fld("separate")}{r("x", "delText")}{fld("end")}</w:del>', A, 'del'), p(r('P2 text.'), B)),
        case('05 content control around a deleted paragraph', '<w:sdt><w:sdtPr/><w:sdtContent>' + gone('x', A) + '</w:sdtContent></w:sdt>', p(r('P2 text.'), B)),
        case('06 last paragraph of a content control: mark deleted', '<w:sdt><w:sdtPr/><w:sdtContent>' + p(r('P1 text. '), A, 'del') + '</w:sdtContent></w:sdt>', p(r('P2 text.'), B)),
        case('07 borders: deleted paragraph inside a border group', *(
            (gone if x else (lambda t, q: p(r(t), q)))(t, '<w:pBdr>' + ''.join(f'<w:{e} w:val="single" w:sz="8" w:space="4" w:color="000000"/>' for e in ('top', 'left', 'bottom', 'right')) + '</w:pBdr>')
            for x, t in ((0, 'Group 1.'), (1, 'x'), (0, 'Group 2.')))),
        case('08 fifty deleted paragraphs', *(gone(f'x {i}') for i in range(50))),
    )), parts={'header1': hdr('hdr', 'Header'), 'footer1': hdr('ftr', 'Footer')},
        final='<w:headerReference w:type="default" r:id="rId_header1"/><w:footerReference w:type="default" r:id="rId_footer1"/>')

    # Which properties a paragraph takes when no following paragraph can own
    # it: Normal is yellow with an indent, the first cell paragraph is green.
    yellow = STYLES.replace('<w:name w:val="Normal"/></w:style>', '<w:name w:val="Normal"/><w:pPr><w:shd w:val="clear" w:color="auto" w:fill="FFFF66"/>'
        '<w:spacing w:before="160" w:after="200"/><w:ind w:left="360"/></w:pPr><w:rPr><w:u w:val="single"/></w:rPr></w:style>'
        '<w:style w:type="character" w:styleId="C1"><w:name w:val="C1"/><w:rPr><w:color w:val="00A000"/></w:rPr></w:style>').replace(
        '</w:styles>', ''.join(f'<w:style w:type="table" w:styleId="T{i}"><w:name w:val="T{i}"/><w:tblPr/></w:style>' for i in (1, 2)) + '</w:styles>')
    green = table(row([cell(p(r('Row 1 a'), C)), cell(p(r('Row 1 b'), C))]))
    s1, s2 = ('<w:pStyle w:val="S1"/>', '<w:pStyle w:val="S2"/>')
    fmt = lambda props, text: f'<w:r><w:rPr>{props}</w:rPr><w:t xml:space="preserve">{text}</w:t></w:r>'
    styled = lambda t, i: t.replace('<w:tblPr>', f'<w:tblPr><w:tblStyle w:val="T{i}"/>', 1)
    wide = table(plain('Three'), cols=3).replace('</w:tc></w:tr>', '</w:tc>' + cell(p(r('Three c'))) + '</w:tr>')
    vm = lambda v: f'<w:vMerge{v}/>'
    frame = '<w:framePr w:w="2400" w:hSpace="120" w:wrap="around" w:vAnchor="text" w:hAnchor="margin" w:xAlign="right" w:y="1"/>'
    tail = [(1, p('<w:r><w:footnoteRef/></w:r>' + r(' Note text, mark deleted.'), A, 'del')), (2, p('<w:r><w:footnoteRef/></w:r>' + r(' Note text.'), A) + gone('x', B))]
    side = lambda tag: f'{HEAD}<w:{tag} {NS}>{p(r("Kept."), A)}{p(r("Mark deleted."), B, "del")}</w:{tag}>'
    save('10-open-cases.docx', ''.join((
        case('01 before a table: mark deleted, text kept', p(r('Blue. '), A, 'del'), green),
        case('02 before a table: two marks deleted', p(r('Blue. '), A, 'del'), p(r('Orange.'), B, 'del'), green),
        case('03 before a table: style S1, mark deleted', p(r('S1 text.'), s1, 'del'), green),
        case('04 before a table: list item, mark deleted', p(r('Item.'), num(1), 'del'), green, p(r('Later item.'), num(1))),
        case('05 cell end: S1 and list item, marks deleted', table(row([cell(p(r('Kept.'), C) + p(r('S1 text.'), s1, 'del')), cell(p(r('Item.'), num(2), 'del'))]))),
        case('06 cell end: nested table, then a deleted paragraph', table(row([cell(p(r('Kept.'), C) + table(row([cell(p(r('Inner'), C))]), cols=1) + gone('x', B)), cell(p(r('b'), C))]))),
        case('07 S1 joins S2: direct color, character style, bold off', p(r('plain ') + fmt('<w:color w:val="7030A0"/>', 'direct ') + fmt('<w:rStyle w:val="C1"/>', 'charstyle ') + fmt('<w:b w:val="0"/>', 'notbold '), s1, 'del'), p(r('S2 text.'), s2)),
        case('08 tables of different styles, deleted between', styled(green, 1), gone('x', A), styled(green, 2)),
        case('09 tables of different grids, deleted between', green, gone('x', A), wide),
        case('10 tables of different alignment, deleted between', green, gone('x', A), green.replace('<w:tblBorders>', '<w:jc w:val="center"/><w:tblBorders>', 1)),
        case('11 vertical merge: first row deleted, text in the next', table(row([cell(gone(), vm(' w:val="restart"')), cell(gone())], '', 'del'), row([cell(p(r('Continued a'), C), vm('')), cell(p(r('Row 2 b'), C))]), row([cell(p('', C), vm('')), cell(p(r('Row 3 b'), C))]))),
        case('12 framed paragraph (blue) joins an unframed one', p(r('Framed. '), frame + A, 'del'), p(r('P2 text.'), B)),
        case('13 unframed paragraph joins a framed one (orange)', p(r('Unframed. '), A, 'del'), p(r('P2 framed.'), frame + B), p(r('P3 text.'), C)),
        case('14 notes: last mark deleted; last paragraph deleted', p(r('Text') + fn(1) + r(' and') + fn(2) + r('.'), C)),
        case('15 section of deleted paragraphs only', p(r('Section 1.'), A, '', sect()), gone('x', B), gone('x', B, sect()), p(r('Section 3.'), C)),
        case('16 body end: mark deleted, text kept'), p(r('Last text.'), A, 'del'),
    )), parts={'footnotes': notes('footnote', tail), 'header1': side('hdr'), 'footer1': side('ftr')}, styles=yellow,
        final='<w:headerReference w:type="default" r:id="rId_header1"/><w:footerReference w:type="default" r:id="rId_footer1"/>')
    save('11-body-end.docx', case('01 body end: last paragraph wholly deleted') + p(r('Kept.'), A) + gone('x', B), styles=yellow)
    save('12-body-end-table.docx', case('01 body end: deleted paragraph after a table') + green + gone('x', B), styles=yellow)

    for name, mode in (('13-nested-cell-ends.docx', 15), ('14-nested-cell-ends-mode-14.docx', 14)):
        save(name, nested_cell_ends(), mode, styles=yellow)


main()
