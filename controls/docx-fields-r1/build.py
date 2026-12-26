"""Self-made controls for STYLEREF and PAGEREF. Every stored result reads
STORED, so an export shows at once which fields Word computed itself.
Run: python3 build.py"""
import zipfile
from xml.sax.saxutils import escape

W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:v="urn:schemas-microsoft-com:vml"'
D = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'

def r(t, p=''):
    return f'<w:r>{f"<w:rPr>{p}</w:rPr>" if p else ""}<w:t xml:space="preserve">{escape(t)}</w:t></w:r>'

def fld(code, res='STORED', p=''):
    rp = f'<w:rPr>{p}</w:rPr>' if p else ''
    c = lambda k: f'<w:r>{rp}<w:fldChar w:fldCharType="{k}"/></w:r>'
    result = c('separate') + r(res, p) if res is not None else ''
    return c('begin') + f'<w:r>{rp}<w:instrText xml:space="preserve"> {escape(code)} </w:instrText></w:r>' + result + c('end')

def simple(code, res='STORED'):
    return f'<w:fldSimple w:instr=" {escape(code, {chr(34): "&quot;"})} ">{r(res)}</w:fldSimple>'

def p(body='', style=None, brk=False, extra=''):
    ppr = (f'<w:pStyle w:val="{style}"/>' if style else '') + ('<w:pageBreakBefore/>' if brk else '') + extra
    return f'<w:p>{f"<w:pPr>{ppr}</w:pPr>" if ppr else ""}{body if body.startswith("<") or not body else r(body)}</w:p>'

def bm(i, name, body):
    return f'<w:bookmarkStart w:id="{i}" w:name="{name}"/>{body}<w:bookmarkEnd w:id="{i}"/>'

def pst(i, name, more='', ppr=''):
    return f'<w:style w:type="paragraph" w:customStyle="1" w:styleId="{i}"><w:name w:val="{name}"/>{more}<w:basedOn w:val="Normal"/>{f"<w:pPr>{ppr}</w:pPr>" if ppr else ""}</w:style>'

def cst(i, name, rpr='<w:b/>', more=''):
    return f'<w:style w:type="character" w:customStyle="1" w:styleId="{i}"><w:name w:val="{name}"/>{more}<w:rPr>{rpr}</w:rPr></w:style>'

HEADS = ''.join(f'<w:style w:type="paragraph" w:styleId="Heading{n}"><w:name w:val="heading {n}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:outlineLvl w:val="{n-1}"/></w:pPr><w:rPr><w:b/><w:sz w:val="24"/></w:rPr></w:style>' for n in (1, 2, 3))

def styles(extra):
    return D + f'<w:styles {W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="MS Mincho" w:cs="Arial"/><w:sz w:val="20"/><w:lang w:val="en-US" w:eastAsia="ja-JP"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>{HEADS}{extra}</w:styles>'

def sect(hdr=True, more='', top=5600, first=''):
    return f'<w:sectPr>{"<w:headerReference w:type=%sdefault%s r:id=%srH%s/>" % ((chr(34),)*4) if hdr else ""}{first}<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="{top}" w:right="1134" w:bottom="1134" w:left="1134" w:header="567" w:footer="567" w:gutter="0"/>{more}</w:sectPr>'

def save(name, body, header=None, style='', numbering=None, footnotes=None):
    over, rels, parts = '', '', {}
    def part(path, kind, xml, rid):
        nonlocal over, rels
        over += f'<Override PartName="/word/{path}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}+xml"/>'
        rels += f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{kind}" Target="{path}"/>'
        parts['word/' + path] = xml
    part('styles.xml', 'styles', styles(style), 'rS')
    part('settings.xml', 'settings', D + f'<w:settings {W}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>', 'rE')
    if header: part('header1.xml', 'header', D + f'<w:hdr {W}>{header}</w:hdr>', 'rH')
    if numbering: part('numbering.xml', 'numbering', D + f'<w:numbering {W}>{numbering}</w:numbering>', 'rN')
    if footnotes: part('footnotes.xml', 'footnotes', D + f'<w:footnotes {W}><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>{footnotes}</w:footnotes>', 'rF')
    ct = D + f'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>{over}</Types>'
    R = 'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"'
    files = {'[Content_Types].xml': ct,
             '_rels/.rels': D + f'<Relationships {R}><Relationship Id="r1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
             'word/document.xml': D + f'<w:document {W}><w:body>{body}</w:body></w:document>',
             'word/_rels/document.xml.rels': D + f'<Relationships {R}>{rels}</Relationships>', **parts}
    with zipfile.ZipFile(name, 'w', zipfile.ZIP_DEFLATED) as z:
        for path, xml in files.items():
            z.writestr(zipfile.ZipInfo(path, (1980, 1, 1, 0, 0, 0)), xml)

def lines(rows):
    """One header line per field: 'label [' result ']'."""
    return ''.join(p(r(f'{label} [') + f + r(']')) for label, f in rows)

filler = ' '.join(['The quick brown fox jumps over the lazy dog.'] * 20)

# A: which paragraph
S = ''.join(pst(i, n) for i, n in [('Later', 'Later'), ('Long', 'Long'), ('Cell', 'Cell'), ('Boxed', 'Boxed'), ('Note', 'Note'), ('Blank', 'Blank'), ('Nowhere', 'Nowhere')])
hdr = lines([
    ('a H1', fld('STYLEREF "Heading 1"')), ('b H1 l', fld('STYLEREF "Heading 1" \\l')),
    ('c Later', fld('STYLEREF Later')), ('d Long', fld('STYLEREF Long')), ('e Long l', fld('STYLEREF Long \\l')),
    ('f Cell', fld('STYLEREF Cell')), ('g Boxed', fld('STYLEREF Boxed')), ('h Note', fld('STYLEREF Note')),
    ('i Blank', fld('STYLEREF Blank')), ('j Blank l', fld('STYLEREF Blank \\l')),
    ('k Nowhere', fld('STYLEREF Nowhere')), ('m NoSuchStyle', fld('STYLEREF NoSuchStyle')),
    ('n no result', fld('STYLEREF "Heading 1"', None)), ('o simple', simple('STYLEREF "Heading 1"')),
    ('q H1 p', fld('STYLEREF "Heading 1" \\p'))])
box = '<w:r><w:pict><v:shape style="width:200pt;height:40pt" type="#_x0000_t202" filled="f"><v:textbox><w:txbxContent>' + p('Text in a box', 'Boxed') + '</w:txbxContent></v:textbox></v:shape></w:pict></w:r>'
cell = '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr>' + p('Text in a cell', 'Cell') + '</w:tc></w:tr></w:tbl>'
save('a-search.docx',
     p('Page 1: no styled text yet.') +
     p('Alpha', 'Heading1', True) + p('Beta', 'Heading1') +
     p('Page 3: no heading here.', None, True) +
     p('Page 4: a long paragraph follows.', None, True) + p(' '.join([filler] * 6), 'Long') +
     p('Page after the long paragraph.', None, True) + p('Second long', 'Long') + p('Gamma', 'Heading1') +
     p('Table, box and note page.', None, True) + cell + p(box) + p(r('Note') + '<w:r><w:footnoteReference w:id="1"/></w:r>') + p('', 'Blank') + p('Filled', 'Blank') + p('', 'Blank') +
     p('Later text', 'Later', True) + p('', 'Heading1') + p('Delta', 'Heading1') + p('', 'Heading1') + sect(),
     hdr, S, footnotes='<w:footnote w:id="1">' + p('Text in a note', 'Note') + '</w:footnote>')

# B: style names and character styles
S = (pst('X9', 'Kapitel Titel') + pst('Al', 'Alpha Name', '<w:aliases w:val="AliasOne,AliasTwo"/>') +
     '<w:style w:type="paragraph" w:customStyle="1" w:styleId="LP"><w:name w:val="Linked Para"/><w:basedOn w:val="Normal"/><w:link w:val="LC"/></w:style>' +
     cst('LC', 'Linked Para Char', more='<w:link w:val="LP"/>') + cst('TermId', 'Term') + pst('P7', '7'))
q = [('a', '"Heading 1"'), ('b', '"heading 1"'), ('c', '"HEADING 1"'), ('d', '1'), ('e', '"1"'), ('f', 'Heading1'), ('g', '"Heading  1"'),
     ('h', '"見出し 1"'), ('i', '"Überschrift 1"'), ('j', '"Kapitel Titel"'), ('k', '"kapitel titel"'), ('l', 'X9'), ('m', 'Kapitel Titel'), ('n', '"AliasTwo"'), ('o', '"Alpha Name,AliasOne,AliasTwo"'),
     ('p', '"Linked Para"'), ('q', '"Linked Para Char"'), ('r', 'Term'), ('s', 'Term \\l'), ('t', '7'), ('u', '\u201cHeading 1\u201d')]
save('b-names.docx',
     p('Heading one', 'Heading1') + p('Kapitel text', 'X9') + p('Alias text', 'Al') +
     p(r('Before ') + r('linked character text', '<w:rStyle w:val="LC"/>') + r(' after')) + p('Linked paragraph text', 'LP') +
     p(r('One ') + r('ter', '<w:rStyle w:val="TermId"/>') + r('m A', '<w:rStyle w:val="TermId"/><w:i/>') + r(' two ') + r('term B', '<w:rStyle w:val="TermId"/>')) +
     p('Style named seven', 'P7') + p('No term on this page.', None, True) + sect(),
     lines([(f'{k} {v}', fld('STYLEREF ' + v)) for k, v in q]), S)

# C: numbers
def lvl(n, fmt, text, style=None):
    return f'<w:lvl w:ilvl="{n}"><w:start w:val="1"/><w:numFmt w:val="{fmt}"/>{f"<w:pStyle w:val={chr(34)}{style}{chr(34)}/>" if style else ""}<w:lvlText w:val="{text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="{(n+1)*500}" w:hanging="500"/></w:pPr></w:lvl>'
num = ('<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="multilevel"/>' + lvl(0, 'decimal', 'Chapter %1:', 'Heading1') + lvl(1, 'decimal', '%1.%2.', 'Heading2') + lvl(2, 'lowerLetter', '(%3)', 'Heading3') + '</w:abstractNum>' +
       '<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="multilevel"/>' + lvl(0, 'upperRoman', 'Article %1.', 'Art') + lvl(1, 'decimalZero', 'Section %1.%2', 'Sec') + lvl(2, 'lowerLetter', '%3)', 'Sub') + '</w:abstractNum>' +
       '<w:abstractNum w:abstractNumId="2"><w:multiLevelType w:val="singleLevel"/>' + lvl(0, 'bullet', '•', 'Bul') + '</w:abstractNum>' +
       ''.join(f'<w:num w:numId="{i+1}"><w:abstractNumId w:val="{i}"/></w:num>' for i in range(3)))
np = lambda n, l: f'<w:numPr><w:ilvl w:val="{l}"/><w:numId w:val="{n}"/></w:numPr>'
S = pst('Art', 'Art', ppr=np(1+1, 0)) + pst('Sec', 'Sec', ppr=np(2, 1)) + pst('Sub', 'Sub', ppr=np(2, 2)) + pst('Bul', 'Bul', ppr=np(3, 0)) + pst('Plain', 'Plain')
hnum = lambda n: f'<w:numPr><w:ilvl w:val="{n}"/><w:numId w:val="1"/></w:numPr>'
rows = [(f'{s} {sw}', fld(f'STYLEREF {s} {sw}')) for s in ('1', '2', '3', 'Art', 'Sec', 'Sub') for sw in ('\\n', '\\r', '\\w', '\\s', '\\n \\t', '\\w \\t')]
rows += [(f'{s} {sw}', fld(f'STYLEREF {s} {sw}')) for s in ('Bul', 'Plain') for sw in ('\\n', '\\w', '\\s')]
save('c-numbers.docx',
     ''.join(p(t, s, extra=hnum(l)) for t, s, l in [('One', 'Heading1', 0), ('One one', 'Heading2', 1), ('Two', 'Heading1', 0), ('Two one', 'Heading2', 1), ('Two two', 'Heading2', 1), ('Letter a', 'Heading3', 2), ('Letter b', 'Heading3', 2)][2:]) +
     ''.join(p(t, s) for t, s in [('First article', 'Art'), ('First section', 'Sec'), ('Sub a', 'Sub'), ('Bullet', 'Bul'), ('No number', 'Plain')]) + sect(top=11000),
     lines(rows), S, numbering=num)

# D: what text is taken, and its look
S = ''.join(pst(f'T{i}', f'T{i}') for i in range(1, 9))
rows = [(f'T{i}', fld(f'STYLEREF T{i}')) for i in range(1, 9)] + [
    ('T4 mergeformat', fld('STYLEREF T4 \\* MERGEFORMAT', p='<w:color w:val="FF0000"/>')), ('T4 charformat', fld('STYLEREF T4 \\* CHARFORMAT', p='<w:color w:val="FF0000"/>')),
    ('T4 plain red', fld('STYLEREF T4', p='<w:color w:val="FF0000"/>')), ('T4 upper', fld('STYLEREF T4 \\* Upper'))]
save('d-text.docx',
     p('<w:r><w:t>Tab</w:t><w:tab/><w:t>stop</w:t></w:r>', 'T1') + p('<w:r><w:t>Line</w:t><w:br/><w:t>break</w:t></w:r>', 'T2') +
     p(r('Shown') + r(' hidden', '<w:vanish/>') + r(' shown'), 'T3') + p(r('Plain ') + r('italic', '<w:i/>') + r(' bold', '<w:b/><w:sz w:val="32"/>'), 'T4') +
     p(r('Noted') + '<w:r><w:footnoteReference w:id="1"/></w:r>' + r(' text'), 'T5') + p(r('Page ') + fld('PAGE', '9') + r(' field'), 'T6') +
     p('<w:del w:id="90" w:author="A"><w:r><w:delText>Deleted</w:delText></w:r></w:del><w:ins w:id="91" w:author="A">' + r('Inserted') + '</w:ins>' + r(' kept'), 'T7') +
     p('<w:r><w:t>Hard</w:t><w:noBreakHyphen/><w:t>hyphen</w:t><w:softHyphen/><w:t>soft</w:t><w:sym w:font="Symbol" w:char="F061"/></w:r>', 'T8') + sect(),
     lines(rows), S, footnotes='<w:footnote w:id="1">' + p('Note') + '</w:footnote>')

# E: fields in the body: are they computed on opening, and what does an update give
body = p('Heading A', 'Heading1') + ''.join(p(r(f'{l} [') + f + r(']')) for l, f in [
    ('S1 body', fld('STYLEREF "Heading 1"')), ('S2 body s', fld('STYLEREF 1 \\s')), ('S3 body p', fld('STYLEREF "Heading 1" \\p')),
    ('S4 later style', fld('STYLEREF "Heading 2"')),
    ('P1 next page', fld('PAGEREF Next \\h')), ('P2 roman section', fld('PAGEREF Roman')), ('P3 arabic switch', fld('PAGEREF Roman \\* Arabic')),
    ('P4 roman switch', fld('PAGEREF Next \\* roman')), ('P5 p below', fld('PAGEREF Below \\p')), ('P6 p other page', fld('PAGEREF Next \\p')), ('P7 p roman', fld('PAGEREF Roman \\p \\h')),
    ('P8 unknown', fld('PAGEREF Missing \\h')), ('P9 other case', fld('PAGEREF nEXT')), ('P10 after a break in its paragraph', fld('PAGEREF AfterBreak')),
    ('P11 between paragraphs', fld('PAGEREF Between')), ('P12 in the long paragraph', fld('PAGEREF InLong')), ('P13 mergeformat', fld('PAGEREF Next \\* MERGEFORMAT')), ('P14 simple', simple('PAGEREF Next'))])
body += p(bm(1, 'Below', r('Bookmark Below'))) + p(r('P15 p above [') + fld('PAGEREF Below \\p') + r(']'))
body += p(bm(2, 'Next', r('Heading B')), 'Heading1', True) + p('Heading two', 'Heading2') + p(r('S5 body [') + fld('STYLEREF "Heading 1"') + r(']'))
body += p(r('Text, then a page break') + '<w:r><w:br w:type="page"/></w:r>' + bm(3, 'AfterBreak', r('Bookmark AfterBreak')))
body += '<w:bookmarkStart w:id="4" w:name="Between"/><w:bookmarkEnd w:id="4"/>' + p('Paragraph after a bookmark that stands between paragraphs', None, True)
body += p(r(' '.join([filler] * 7)) + bm(5, 'InLong', r(' Bookmark InLong')))
body += '<w:p><w:pPr>' + sect(top=1134) + '</w:pPr></w:p>' + p(bm(6, 'Roman', r('Bookmark Roman'))) + sect(more='<w:pgNumType w:fmt="lowerRoman" w:start="7"/>', top=1134)
save('e-body.docx', body, lines([('page', fld('PAGE')), ('H1', fld('STYLEREF "Heading 1"')), ('header PAGEREF', fld('PAGEREF Next')), ('header PAGEREF p', fld('PAGEREF Next \\p'))]))

# F: the header grows with the text and pushes the heading it names away
long_title = ' '.join(['A long heading text that takes several header lines'] * 7)
hdr = p(fld('STYLEREF "Heading 1"', 'STORED', '<w:sz w:val="28"/>'))
rows_ = lambda n, k: ''.join(p(f'{k} line {i + 1}') for i in range(n))
exact = '<w:spacing w:line="300" w:lineRule="exact"/>'
el = lambda n, k: ''.join(p(f'{k} line {i + 1}', extra=exact) for i in range(n))
# 16838 - 1134 - 1134 = 14570 twips = 48 lines of 300 and a rest of 170.
save('f-height.docx', p('Short', 'Heading1', extra=exact) + el(47, 'Page 1') + el(44, 'Page 2') + p(long_title, 'Heading1', extra='<w:keepLines/><w:spacing w:line="60" w:lineRule="exact"/>') + el(60, 'Tail') + sect(top=1134), hdr)
