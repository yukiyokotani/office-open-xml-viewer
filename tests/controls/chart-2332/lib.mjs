// Writer for the issue 2332 chart controls: decks of small labelled charts,
// one parameter per chart. Child order follows the ECMA-376 dml-chart schema.
import { textBox, pptxPackage, field } from '../../corpus/lib/pptx.mjs';
import { relationships } from '../../corpus/lib/opc.mjs';
import { XML_DECL } from '../../corpus/lib/xml.mjs';
import { THEME } from '../../corpus/lib/pptx.mjs';

export const CHART_CT = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';
const NS = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
export const v = (tag, val) => (val == null ? '' : `<c:${tag} val="${val}"/>`);
export const solid = (rgb) => `<a:solidFill><a:srgbClr val="${rgb}"/></a:solidFill>`;
export const ln = (w, rgb, inner = '') => `<a:ln w="${w}">${rgb ? solid(rgb) : ''}${inner}</a:ln>`;
export const sp = (inner) => `<c:spPr>${inner}</c:spPr>`;
export const grad = (ang = 0) => `<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="${ang}" scaled="0"/></a:gradFill>`;
export const patt = '<a:pattFill prst="wdUpDiag"><a:fgClr><a:srgbClr val="FF0000"/></a:fgClr><a:bgClr><a:srgbClr val="FFFF00"/></a:bgClr></a:pattFill>';
export const BLUE = '1F77B4', ORANGE = 'FF7F0E', GREEN = '2CA02C', RED = 'D62728', VIOLET = '9467BD';

const pts = (list) => `<c:ptCount val="${list.length}"/>${list.map((x, i) => (x == null ? '' : `<c:pt idx="${i}"><c:v>${x}</c:v></c:pt>`)).join('')}`;
export const num = (list, code = 'General') => `<c:numLit><c:formatCode>${code}</c:formatCode>${pts(list)}</c:numLit>`;
export const str = (list) => `<c:strLit>${pts(list)}</c:strLit>`;
export const CATS = ['A', 'B', 'C', 'D', 'E'];

/** One series. kind: bar|line|area|scatter|bubble|pie|stock. */
export function ser(kind, i, o = {}) {
  const color = o.color === undefined ? [BLUE, ORANGE, GREEN, RED, VIOLET][i % 5] : o.color;
  const stroke = kind === 'line' || kind === 'scatter' || kind === 'stock';
  const spPr = o.spPr ?? (color == null ? '' : stroke
    ? sp(kind === 'line' ? ln(o.w ?? 25400, color) : '<a:ln w="19050"><a:noFill/></a:ln>')
    : sp(solid(color)));
  const marker = stroke ? (o.marker ?? (kind === 'scatter'
    ? `<c:marker><c:symbol val="circle"/><c:size val="6"/>${sp(solid(color ?? BLUE))}</c:marker>` : '<c:marker><c:symbol val="none"/></c:marker>')) : '';
  const cat = o.dates ? `<c:cat>${num(o.dates, o.dateCode ?? 'yyyy\\-mm\\-dd')}</c:cat>` : `<c:cat>${str(o.cats ?? CATS)}</c:cat>`;
  const data = kind === 'scatter' || kind === 'bubble'
    ? `<c:xVal>${num(o.xs)}</c:xVal><c:yVal>${num(o.vals)}</c:yVal>${kind === 'bubble' ? `<c:bubbleSize>${num(o.sizes)}</c:bubbleSize>` : ''}`
    : `${cat}<c:val>${num(o.vals)}</c:val>`;
  return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:v>${o.name ?? `S${i + 1}`}</c:v></c:tx>${spPr}`
    + `${kind === 'bar' || kind === 'bubble' ? '<c:invertIfNegative val="0"/>' : ''}${marker}${o.dPt ?? ''}${o.dLbls ?? ''}${o.trendline ?? ''}${o.errBars ?? ''}${data}`
    + `${kind === 'line' || kind === 'scatter' ? v('smooth', o.smooth ?? 0) : ''}${kind === 'bubble' ? v('bubble3D', o.bubble3D ?? 0) : ''}</c:ser>`;
}
const ids = (list) => list.map((id) => v('axId', id)).join('');
export const group = {
  bar: (sers, ax, o = {}) => `<c:barChart>${v('barDir', o.dir ?? 'col')}${v('grouping', o.grouping ?? 'clustered')}<c:varyColors val="0"/>${sers.join('')}${v('gapWidth', o.gap ?? 60)}${o.grouping && o.grouping !== 'clustered' ? v('overlap', 100) : ''}${o.serLines ?? ''}${ids(ax)}</c:barChart>`,
  line: (sers, ax, o = {}) => `<c:lineChart>${v('grouping', o.grouping ?? 'standard')}<c:varyColors val="0"/>${sers.join('')}${o.extra ?? ''}<c:marker val="1"/>${ids(ax)}</c:lineChart>`,
  area: (sers, ax, o = {}) => `<c:areaChart>${v('grouping', o.grouping ?? 'standard')}<c:varyColors val="0"/>${sers.join('')}${o.extra ?? ''}${ids(ax)}</c:areaChart>`,
  stock: (sers, ax, o = {}) => `<c:stockChart>${sers.join('')}${o.extra ?? ''}${ids(ax)}</c:stockChart>`,
  scatter: (sers, ax) => `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${sers.join('')}${ids(ax)}</c:scatterChart>`,
  bubble: (sers, ax) => `<c:bubbleChart><c:varyColors val="0"/>${sers.join('')}<c:bubbleScale val="50"/>${ids(ax)}</c:bubbleChart>`,
  ofPie: (s, o = {}) => `<c:ofPieChart>${v('ofPieType', o.type ?? 'pie')}<c:varyColors val="1"/>${s}${v('gapWidth', o.gap)}${v('splitType', o.split)}${v('splitPos', o.pos)}${v('secondPieSize', o.size)}${o.serLines ?? '<c:serLines/>'}</c:ofPieChart>`,
};
const RULE = sp(ln(6350, '000000'));
/** One axis. tag: catAx|dateAx|valAx. */
export function axis(tag, id, cross, pos, o = {}) {
  const tail = tag === 'valAx' ? `${v('crossBetween', o.between === undefined ? 'between' : o.between)}${v('majorUnit', o.major)}${v('minorUnit', o.minor)}`
    : tag === 'catAx' ? '<c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/>'
      : `<c:auto val="${o.auto ?? 0}"/><c:lblOffset val="100"/>${v('baseTimeUnit', o.base)}${v('majorUnit', o.major)}${v('majorTimeUnit', o.majorTime)}${v('minorUnit', o.minor)}${v('minorTimeUnit', o.minorTime)}`;
  return `<c:${tag}><c:axId val="${id}"/><c:scaling>${v('logBase', o.log)}${v('orientation', o.orient ?? 'minMax')}${v('max', o.max)}${v('min', o.min)}</c:scaling>`
    + `${v('delete', o.hidden ? 1 : 0)}${v('axPos', pos)}${o.grid ?? ''}${o.title ?? ''}<c:numFmt formatCode="${o.code ?? 'General'}" sourceLinked="0"/>`
    + `${v('majorTickMark', o.tick ?? 'out')}${v('minorTickMark', o.minorTick ?? 'none')}${v('tickLblPos', o.lbl ?? 'nextTo')}${o.spPr ?? RULE}`
    + `<c:crossAx val="${cross}"/>${o.at != null ? v('crossesAt', o.at) : v('crosses', o.crosses ?? 'autoZero')}${tail}</c:${tag}>`;
}
export const catVal = (cat = {}, val = {}) => axis('catAx', 1, 2, 'b', cat) + axis('valAx', 2, 1, 'l', val);
export const secondary = (cat = {}, val = {}) => axis('valAx', 4, 3, 'r', { crosses: 'max', ...val }) + axis('catAx', 3, 4, 'b', { hidden: true, ...cat });

/** Whole chart part. */
export function chart(plot, o = {}) {
  const TEXT = `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${o.sz ?? 700}"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:latin typeface="Noto Sans"/></a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>`;
  return `${XML_DECL}<c:chartSpace ${NS}><c:roundedCorners val="0"/>${v('style', o.style)}<c:chart>${o.title ?? ''}${o.title ? '' : '<c:autoTitleDeleted val="1"/>'}<c:plotArea><c:layout/>${plot}</c:plotArea>`
    + `${o.legend ? '<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>' : ''}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>`
    + `${o.spPr ?? sp(`<a:noFill/>${ln(3175, 'BFBFBF')}`)}${o.noText ? '' : TEXT}</c:chartSpace>`;
}
export const richTitle = (text, spPr = '', bodyPr = '<a:bodyPr/>', sz = 900) => `<c:title><c:tx><c:rich>${bodyPr}<a:lstStyle/><a:p><a:pPr><a:defRPr sz="${sz}" b="0"/></a:pPr><a:r><a:rPr lang="en-US" sz="${sz}" b="0"/><a:t>${text}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/>${spPr}</c:title>`;

const ACC = ['4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47'];
const theme = ACC.reduce((t, rgb, i) => t.replace(new RegExp(`<a:accent${i + 1}>.*?</a:accent${i + 1}>`), `<a:accent${i + 1}><a:srgbClr val="${rgb}"/></a:accent${i + 1}>`), THEME);

/** Deck of cases [{ id, xml, label, w?: columns (default 3), kind?, rels? }], laid out left to right in 3 rows. */
export function deck(title, cases) {
  const rows = [];
  for (const c of cases) {
    const w = c.w ?? 3;
    const last = rows[rows.length - 1];
    if (!last || last.used + w > 12 || last.rowKey !== (c.rowKey ?? '')) rows.push({ used: w, rowKey: c.rowKey ?? '', items: [[1, c]] });
    else { last.items.push([last.used + 1, c]); last.used += w; }
  }
  const slides = [], rels = [], parts = {}, overrides = {};
  let n = 0;
  for (let s = 0; s < rows.length; s += 3) {
    const shapes = [textBox(2, 'Header', { ...field(1, 12, 1, 1), y: 228600, cy: 152400 }, [{ style: 'caption', bold: true, text: `${title} - slide ${s / 3 + 1}` }])];
    const r = [];
    rows.slice(s, s + 3).forEach((row, k) => row.items.forEach(([col, c]) => {
      n += 1;
      const box = { ...field(col, col + (c.w ?? 3) - 1, 1, 1), y: 457200 + k * 2082800, cy: 304800 };
      const rid = `rId${n + 100}`;
      shapes.push(textBox(1000 + n, `label ${c.id}`, box, [{ style: 'caption', text: `${c.id} ${c.label}` }]));
      const f = { x: box.x, y: box.y + 304800, cx: box.cx, cy: 1701800 };
      const ex = c.kind === 'chartex';
      shapes.push(ex ? c.frame(n, f, rid) : `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${2000 + n}" name="${c.id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${f.x}" y="${f.y}"/><a:ext cx="${f.cx}" cy="${f.cy}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="${rid}"/></a:graphicData></a:graphic></p:graphicFrame>`);
      const name = ex ? `chartEx${n}` : `chart${n}`;
      parts[`ppt/charts/${name}.xml`] = c.xml;
      overrides[`ppt/charts/${name}.xml`] = ex ? c.ct : CHART_CT;
      Object.entries(c.side ?? {}).forEach(([file, { xml, ct }]) => { parts[`ppt/charts/${file}${n}.xml`] = xml; overrides[`ppt/charts/${file}${n}.xml`] = ct; });
      if (c.side) parts[`ppt/charts/_rels/${name}.xml.rels`] = relationships(Object.entries(c.side).map(([file, { rel }], i) => [`rId${i + 1}`, rel, `${file}${n}.xml`]));
      r.push([rid, ex ? c.rel : 'chart', `../charts/${name}.xml`]);
    }));
    slides.push(shapes); rels.push(r);
  }
  parts['ppt/theme/theme1.xml'] = theme;
  const pkg = pptxPackage(slides[0], { parts, overrides, rels: rels[0], slides: slides.slice(1) });
  rels.slice(1).forEach((list, i) => { pkg[`ppt/slides/_rels/slide${i + 2}.xml.rels`] = relationships([['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml'], ...list]); });
  return pkg;
}
