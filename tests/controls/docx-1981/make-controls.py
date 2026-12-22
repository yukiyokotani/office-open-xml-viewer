#!/usr/bin/env python3
"""Word controls for issue #1981 (tracked cursive text). Standard library only.

Each .docx holds numbered cases, one paragraph each; cases.json lists them.
Every case is |text| between two LTR-neutral bars in untracked runs, so the
distance between the bars is the advance Word gives the tracked run, and is
followed by the next case. Run: python3 make-controls.py
"""
import json, os, zipfile

W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
TEXTS = {
    'joined': 'محمد', 'lam-alef': 'سلام', 'marks': 'بِسْمِ', 'allah': 'الله',
    'right-joining': 'ادبر', 'tatweel': 'مـــن', 'digits': 'نجم 123',
    'syriac': 'ܫܠܡܐ', 'nko': 'ߒߞߏ',
}
PITCHES = [0, 20, 60, 120, -10, -20, -40, -120, -400]  # twentieths of a point


def run(text, font, spacing=0, extra=''):
    sp = f'<w:spacing w:val="{spacing}"/>' if spacing else ''
    return (f'<w:r><w:rPr><w:rFonts w:ascii="{font}" w:hAnsi="{font}" w:cs="{font}"/>{sp}{extra}'
            f'<w:sz w:val="48"/><w:szCs w:val="48"/><w:rtl/></w:rPr><w:t xml:space="preserve">{text}</w:t></w:r>')


def para(inner, jc=''):
    return f'<w:p><w:pPr><w:bidi/>{jc}</w:pPr>{inner}</w:p>'


def write(name, body, direction=''):
    sect = ('<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1000" w:right="1000" w:bottom="1000" '
            f'w:left="1000" w:header="500" w:footer="500" w:gutter="0"/>{direction}</w:sectPr>')
    parts = {
        '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
        '_rels/.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
        'officeDocument" Target="word/document.xml"/></Relationships>',
        'word/document.xml': f'<w:document {W}><w:body>{body}{sect}</w:body></w:document>',
    }
    with zipfile.ZipFile(os.path.join(os.path.dirname(os.path.abspath(__file__)), name), 'w', zipfile.ZIP_DEFLATED) as z:
        for path, xml in parts.items():
            info = zipfile.ZipInfo(path, date_time=(1980, 1, 1, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            z.writestr(info, HEAD + xml)


files = []


def document(name, question, cases, direction=''):
    body = ''
    listed = []
    for index, (text_id, font, pitch, extra, note) in enumerate(cases, 1):
        body += para(run('|', font) + run(TEXTS[text_id], font, pitch, extra) + run('|', font))
        listed.append({'case': index, 'text': text_id, 'font': font, 'spacingTwips': pitch, **({'also': note} if note else {})})
    write(name, body, direction)
    files.append({'file': name, 'question': question, 'cases': listed})


sweep = lambda text, font: [(text, font, p, '', '') for p in PITCHES]
document('01-joined-sweep.docx', 'Expanded and condensed joined letters: gap, stretched join or overlap at each pitch? Is the floor per letter?', sweep('joined', 'Arial'))
document('02-lam-alef-sweep.docx', 'Does the lam-alef ligature survive tracking, and does it take one pitch or two?', sweep('lam-alef', 'Arial'))
document('03-marks-sweep.docx', 'Do combining marks stay on their base, and do they add a pitch?', sweep('marks', 'Arial'))
document('04-words.docx', 'Whole-word ligature, letters that do not join forward, authored tatweel, digits.',
         [(t, 'Arial', p, '', '') for t in ('allah', 'right-joining', 'tatweel', 'digits') for p in (0, 60, -20, -400)])
document('05-contextual-faces.docx', 'Faces that shape across letters: per-letter tracking, per word, or none?',
         [('joined', f, p, '', '') for f in ('Times New Roman', 'Arabic Typesetting', 'Urdu Typesetting') for p in (0, 60, -20, -400)])
document('06-other-scripts.docx', 'Is Syriac and N\'Ko text tracked as Arabic is?',
         [('syriac', 'Estrangelo Edessa', p, '', '') for p in (0, 60, -20, -400)] + [('nko', 'Ebrima', p, '', '') for p in (0, 60, -20, -400)])
document('07-scaled.docx', 'w:w 150% with tracking: is the pitch scaled?',
         [('joined', 'Arial', p, '<w:w w:val="150"/>', 'w:w 150') for p in (0, 60, -20, -400)])
document('08-vertical.docx', 'The same joined sweep in tbRl (sideways) text.',
         sweep('joined', 'Arial'), '<w:textDirection w:val="tbRl"/>')
with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'cases.json'), 'w', encoding='utf-8') as out:
    json.dump({'issue': 1981, 'texts': TEXTS, 'files': files}, out, ensure_ascii=False, indent=2)
    out.write('\n')
