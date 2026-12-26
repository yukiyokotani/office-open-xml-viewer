import { PPTX } from '../lib/grid.mjs';
import { NO_LINE, bodyPr, field, header, pptxPackage, textBox, xfrm } from '../lib/pptx.mjs';
import { NS, XML_DECL, attrs, esc } from '../lib/xml.mjs';

// Two SmartArt diagrams of one node each. PowerPoint gives a line of SmartArt
// text the natural height of its font, and a line of any other shape without
// compatLnSpc 1.2 times the size (ECMA-376 §21.1.2.1.1, §21.4).
const uses = (...prefixes) => prefixes.map((p) => `xmlns:${p}="${NS[p]}"`).join(' ');
const LAYOUT_ID = 'urn:ooxml-viewer:corpus:layout:one-box';
const STYLE_ID = 'urn:ooxml-viewer:corpus:style:plain';
const COLORS_ID = 'urn:ooxml-viewer:corpus:colors:plain';
const id = (n) => `{0000000${n}-0000-4000-8000-000000000000}`;
const [DOC, NODE, PAR, SIB, ROOT, BOX, C1, C2, C3] = [1, 2, 3, 4, 5, 6, 7, 8, 9].map(id);
const LABEL = 'node1';
const TITLES = '<dgm:title val=""/><dgm:desc val=""/>';
const ZERO = '<a:scrgbClr r="0" g="0" b="0"/>';
const STYLE = `<a:lnRef idx="0">${ZERO}</a:lnRef><a:fillRef idx="0">${ZERO}</a:fillRef><a:effectRef idx="0">${ZERO}</a:effectRef>`
  + '<a:fontRef idx="minor"><a:schemeClr val="tx1"/></a:fontRef>';
const CAMERA = '<dgm:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></dgm:scene3d>';

/** One paragraph of written line breaks at 100 % line spacing in the theme fonts. */
const paragraph = (lang, lines) => {
  const rPr = (tag) => `<a:${tag}${attrs({ lang, sz: PPTX.TYPE.caption.sz })}>`
    + '<a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/>'
    + `</a:${tag}>`;
  const zero = (tag) => `<a:${tag}><a:spcPct val="0"/></a:${tag}>`;
  return `<a:p><a:pPr algn="l"><a:lnSpc><a:spcPct val="100000"/></a:lnSpc>${zero('spcBef')}${zero('spcAft')}<a:buNone/></a:pPr>`
    + lines.map((text) => `<a:r>${rPr('rPr')}<a:t>${esc(text)}</a:t></a:r>`).join(`<a:br>${rPr('rPr')}</a:br>`)
    + '</a:p>';
};

const dataPart = (n, text) => {
  const empty = '<dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-GB"/></a:p></dgm:t>';
  const pt = (modelId, extra, prSet, t = '') => `<dgm:pt${attrs({ modelId, ...extra })}><dgm:prSet${attrs(prSet)}/><dgm:spPr/>${t}</dgm:pt>`;
  const cxn = (modelId, extra) => `<dgm:cxn${attrs({ modelId, ...extra })}/>`;
  return `${XML_DECL}<dgm:dataModel ${uses('dgm', 'a')}><dgm:ptLst>`
    + pt(DOC, { type: 'doc' }, {
      loTypeId: LAYOUT_ID, loCatId: 'list', qsTypeId: STYLE_ID, qsCatId: 'simple', csTypeId: COLORS_ID, csCatId: 'mainScheme',
    }, empty)
    + pt(NODE, {}, { custT: 1 }, `<dgm:t>${bodyPr()}<a:lstStyle/>${text}</dgm:t>`)
    + pt(PAR, { type: 'parTrans', cxnId: C1 }, {}, empty)
    + pt(SIB, { type: 'sibTrans', cxnId: C1 }, {}, empty)
    + pt(ROOT, { type: 'pres' }, { presAssocID: DOC, presName: 'diagram', presStyleCnt: 0 })
    + pt(BOX, { type: 'pres' }, { presAssocID: NODE, presName: 'box', presStyleLbl: LABEL, presStyleIdx: 0, presStyleCnt: 1 })
    + '</dgm:ptLst><dgm:cxnLst>'
    + cxn(C1, { srcId: DOC, destId: NODE, srcOrd: 0, destOrd: 0, parTransId: PAR, sibTransId: SIB })
    + cxn(C2, { type: 'presOf', srcId: NODE, destId: BOX, srcOrd: 0, destOrd: 0, presId: LAYOUT_ID })
    + cxn(C3, { type: 'presParOf', srcId: ROOT, destId: BOX, srcOrd: 0, destOrd: 0, presId: LAYOUT_ID })
    + '</dgm:cxnLst><dgm:bg/><dgm:whole/><dgm:extLst><a:ext uri="http://schemas.microsoft.com/office/drawing/2008/diagram">'
    + `<dsp:dataModelExt ${uses('dsp')} relId="rId${n}6" minVer="${NS.dgm}"/></a:ext></dgm:extLst></dgm:dataModel>`;
};

const LAYOUT_PART = `${XML_DECL}<dgm:layoutDef ${uses('dgm', 'a')} uniqueId="${LAYOUT_ID}">${TITLES}`
  + '<dgm:catLst><dgm:cat type="list" pri="400"/></dgm:catLst><dgm:layoutNode name="diagram"><dgm:alg type="composite"/>'
  + `<dgm:shape><dgm:adjLst/></dgm:shape><dgm:presOf/>`
  + '<dgm:constrLst><dgm:constr type="w" for="ch" forName="box" refType="w"/><dgm:constr type="h" for="ch" forName="box" refType="h"/></dgm:constrLst>'
  + '<dgm:ruleLst/><dgm:forEach name="Nodes" axis="ch" ptType="node"><dgm:layoutNode name="box"><dgm:alg type="tx"/>'
  + `<dgm:shape type="rect"><dgm:adjLst/></dgm:shape><dgm:presOf axis="desOrSelf" ptType="node"/>`
  + '<dgm:constrLst/><dgm:ruleLst/></dgm:layoutNode></dgm:forEach></dgm:layoutNode></dgm:layoutDef>';
const STYLE_PART = `${XML_DECL}<dgm:styleDef ${uses('dgm', 'a')} uniqueId="${STYLE_ID}">${TITLES}`
  + `<dgm:catLst><dgm:cat type="simple" pri="10100"/></dgm:catLst>${CAMERA}`
  + `<dgm:styleLbl name="${LABEL}">${CAMERA}<dgm:sp3d/><dgm:txPr/><dgm:style>${STYLE}</dgm:style></dgm:styleLbl></dgm:styleDef>`;
const TX1 = '<a:schemeClr val="tx1"/>';
const COLORS_PART = `${XML_DECL}<dgm:colorsDef ${uses('dgm', 'a')} uniqueId="${COLORS_ID}">${TITLES}`
  + `<dgm:catLst><dgm:cat type="mainScheme" pri="10100"/></dgm:catLst><dgm:styleLbl name="${LABEL}">`
  + `<dgm:fillClrLst meth="repeat"><a:schemeClr val="bg1"/></dgm:fillClrLst><dgm:linClrLst meth="repeat">${TX1}</dgm:linClrLst>`
  + `<dgm:effectClrLst/><dgm:txLinClrLst/><dgm:txFillClrLst meth="repeat">${TX1}</dgm:txFillClrLst><dgm:txEffectClrLst/></dgm:styleLbl></dgm:colorsDef>`;

const drawingPart = (box, text) => {
  const own = xfrm({ ...box, x: 0, y: 0 });
  return `${XML_DECL}<dsp:drawing ${uses('dgm', 'dsp', 'a')}><dsp:spTree>`
    + '<dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/>'
    + `<dsp:sp modelId="${BOX}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr>`
    + `<dsp:spPr>${own}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/>${NO_LINE}</dsp:spPr><dsp:style>${STYLE}</dsp:style>`
    + `<dsp:txBody>${bodyPr()}<a:lstStyle/>${text}</dsp:txBody>${own.replaceAll('a:xfrm', 'dsp:txXfrm')}</dsp:sp></dsp:spTree></dsp:drawing>`;
};

const diagramFrame = (shapeId, name, box, n) => `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${shapeId}" name="${name}"/>`
  + `<p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>${xfrm(box).replaceAll('a:xfrm', 'p:xfrm')}`
  + `<a:graphic><a:graphicData uri="${NS.dgm}"><dgm:relIds ${uses('dgm')} r:dm="rId${n}2" r:lo="rId${n}3" r:qs="rId${n}4" r:cs="rId${n}5"/>`
  + '</a:graphicData></a:graphic></p:graphicFrame>';

const LINES = {
  latin: paragraph('en-GB', ['SmartArt text, line 1 of 5', 'Noto Sans, 10 pt, 100 %', 'line 3 of 5', 'line 4 of 5', 'line 5 of 5']),
  japanese: paragraph('ja-JP', ['図の文字、五行の一行目', '大きさ 10 pt、行間 100 %', '三行目', '四行目', '五行目']),
};
const SHAPE_LINES = {
  latin: LINES.latin.replace('SmartArt text', 'Text box'),
  japanese: LINES.japanese.replace('図の文字', '枠の文字'),
};
const [LEFT, RIGHT] = [field(1, 6, 2, 2), field(7, 12, 2, 2)];
const CT = 'application/vnd.openxmlformats-officedocument.drawingml.diagram';
const DRAWING_REL = 'http://schemas.microsoft.com/office/2007/relationships/diagramDrawing';

export default {
  id: 'pptx-035',
  slug: 'smartart-lines',
  format: 'pptx',
  title: 'Lines of SmartArt text',
  covers: [
    'ppt/slides/slide1.xml|a:graphicData>dgm:relIds',
    'ppt/diagrams/data1.xml|dgm:pt>dgm:t',
    'ppt/diagrams/drawing1.xml|dsp:sp>dsp:txBody',
    'ppt/diagrams/drawing1.xml|a:lnSpc>a:spcPct',
    'ppt/diagrams/drawing2.xml|a:ea@typeface',
  ],
  parts: () => {
    const diagrams = [[LEFT, LINES.latin], [RIGHT, LINES.japanese]].map(([box, text], i) => [i + 1, box, text]);
    return pptxPackage([
      header({
        id: 'pptx-035',
        title: 'Lines of SmartArt text',
        verify: [
          'Verify: the lines of the SmartArt text (upper row) are further apart than those of the text',
          'boxes below it, and the Japanese SmartArt lines are the furthest apart.',
        ],
      }),
      diagramFrame(3, 'SmartArt, Latin', LEFT, 1),
      diagramFrame(4, 'SmartArt, Japanese', RIGHT, 2),
      textBox(5, 'Text box, Latin', field(1, 6, 3, 3), [{ xml: SHAPE_LINES.latin }]),
      textBox(6, 'Text box, Japanese', field(7, 12, 3, 3), [{ xml: SHAPE_LINES.japanese }]),
      textBox(7, 'Caption', field(1, 12, 4, 4), [
        { style: 'caption', text: 'Both rows: theme fonts, 10 pt, lnSpc 100 %, written line breaks, zero insets, no compatLnSpc.' },
      ]),
    ], {
      rels: diagrams.flatMap(([n]) => [
        [`rId${n}2`, 'diagramData', `../diagrams/data${n}.xml`],
        [`rId${n}3`, 'diagramLayout', `../diagrams/layout${n}.xml`],
        [`rId${n}4`, 'diagramQuickStyle', `../diagrams/quickStyle${n}.xml`],
        [`rId${n}5`, 'diagramColors', `../diagrams/colors${n}.xml`],
        [`rId${n}6`, DRAWING_REL, `../diagrams/drawing${n}.xml`],
      ]),
      overrides: Object.fromEntries(diagrams.flatMap(([n]) => [
        [`ppt/diagrams/data${n}.xml`, `${CT}Data+xml`],
        [`ppt/diagrams/layout${n}.xml`, `${CT}Layout+xml`],
        [`ppt/diagrams/quickStyle${n}.xml`, `${CT}Style+xml`],
        [`ppt/diagrams/colors${n}.xml`, `${CT}Colors+xml`],
        [`ppt/diagrams/drawing${n}.xml`, 'application/vnd.ms-office.drawingml.diagramDrawing+xml'],
      ])),
      parts: Object.fromEntries(diagrams.flatMap(([n, box, text]) => [
        [`ppt/diagrams/data${n}.xml`, dataPart(n, text)],
        [`ppt/diagrams/layout${n}.xml`, LAYOUT_PART],
        [`ppt/diagrams/quickStyle${n}.xml`, STYLE_PART],
        [`ppt/diagrams/colors${n}.xml`, COLORS_PART],
        [`ppt/diagrams/drawing${n}.xml`, drawingPart(box, text)],
      ])),
    });
  },
};
