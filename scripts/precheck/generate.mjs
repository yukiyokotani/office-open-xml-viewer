// Generated large documents for the speed comparison: node generate.mjs CHECKOUT OUTDIR
import { writeFileSync, mkdirSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
const [root, out] = process.argv.slice(2); mkdirSync(out, { recursive: true });
const { zipStored } = await import(pathToFileURL(join(root, 'tests/corpus/lib/zip.mjs')));
const H = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const W = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="${R}"`;
const rels = (l) => H + `<Relationships xmlns="${PR}">${l.map(([id, t, g]) => `<Relationship Id="${id}" Type="${R}/${t}" Target="${g}"/>`).join('')}</Relationships>`;
const types = (o) => H + `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${o.map(([p, t]) => `<Override PartName="${p}" ContentType="application/vnd.openxmlformats-officedocument.${t}+xml"/>`).join('')}</Types>`;
const L = 'The quick viewer lays out each paragraph with justified text, tabs and mixed runs so that line breaking, measuring and pagination all take part in the cost.'.split(' ');
const J = '文書の各段落は、禁則処理と行分割、および文字間隔の調整を含めて組版される。長い文書では、この計算が全体の時間の大半を占める。';
const lat = (i, n) => Array.from({ length: n }, (_, k) => L[(i * 7 + k * 3) % L.length]).join(' ');
const docx = (body) => zipStored({
  '[Content_Types].xml': types([['/word/document.xml', 'wordprocessingml.document.main'], ['/word/styles.xml', 'wordprocessingml.styles'], ['/word/settings.xml', 'wordprocessingml.settings']]),
  '_rels/.rels': rels([['rId1', 'officeDocument', 'word/document.xml']]),
  'word/_rels/document.xml.rels': rels([['rId1', 'styles', 'styles.xml'], ['rId2', 'settings', 'settings.xml']]),
  'word/settings.xml': H + `<w:settings ${W}><w:characterSpacingControl w:val="compressPunctuation"/><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`,
  'word/styles.xml': H + `<w:styles ${W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Noto Sans" w:hAnsi="Noto Sans" w:eastAsia="Noto Sans JP"/><w:sz w:val="21"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="120"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`,
  'word/document.xml': H + `<w:document ${W}><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`,
});
const run = (t, pr = '') => `<w:r>${pr ? `<w:rPr>${pr}</w:rPr>` : ''}<w:t xml:space="preserve">${t}</w:t></w:r>`;
const p = (r, pr = '') => `<w:p>${pr ? `<w:pPr>${pr}</w:pPr>` : ''}${r}</w:p>`;
const N = (n, f) => Array.from({ length: n }, (_, i) => f(i)).join('');
writeFileSync(join(out, 'gen-latin.docx'), docx(N(+(process.env.LATIN ?? 220), (i) => p(run(lat(i, 30) + ' ') + run(lat(i + 1, 10) + ' ', '<w:b/>') + run(lat(i + 2, 25)), '<w:jc w:val="both"/>'))));
writeFileSync(join(out, 'gen-cjk.docx'), docx(N(+(process.env.CJK ?? 160), (i) => p(run(J.slice(i % 20) + J) + run(' ' + lat(i, 4) + ' ') + run(J.slice(0, 40)), '<w:jc w:val="both"/>'))));
const B = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((s) => `<w:${s} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`).join('');
writeFileSync(join(out, 'gen-table.docx'), docx(`<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/><w:tblBorders>${B}</w:tblBorders></w:tblPr><w:tblGrid>${N(5, () => '<w:gridCol w:w="1800"/>')}</w:tblGrid>${N(+(process.env.ROWS ?? 250), (i) => `<w:tr>${i ? '' : '<w:trPr><w:tblHeader/></w:trPr>'}${N(5, (c) => `<w:tc><w:tcPr><w:tcW w:w="1800" w:type="dxa"/></w:tcPr>${p(run(c === 2 ? J.slice(i % 9, i % 9 + 22) : lat(i + c, 6)))}</w:tc>`)}</w:tr>`)}</w:tbl>` + p('')));
const X = `xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${R}"`;
const col = (c) => String.fromCharCode(65 + c);
writeFileSync(join(out, 'gen-sheet.xlsx'), zipStored({
  '[Content_Types].xml': types([['/xl/workbook.xml', 'spreadsheetml.sheet.main'], ['/xl/worksheets/sheet1.xml', 'spreadsheetml.worksheet'], ['/xl/styles.xml', 'spreadsheetml.styles']]),
  '_rels/.rels': rels([['rId1', 'officeDocument', 'xl/workbook.xml']]),
  'xl/_rels/workbook.xml.rels': rels([['rId1', 'worksheet', 'worksheets/sheet1.xml'], ['rId2', 'styles', 'styles.xml']]),
  'xl/workbook.xml': H + `<workbook ${X}><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`,
  'xl/styles.xml': H + `<styleSheet ${X}><fonts count="2"><font><sz val="11"/><name val="Noto Sans"/></font><font><b/><sz val="11"/><name val="Noto Sans"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFDDEEFF"/></patternFill></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="4"><xf/><xf numFmtId="4" applyNumberFormat="1"/><xf fontId="1" fillId="2" applyFont="1" applyFill="1"/><xf numFmtId="14" applyNumberFormat="1"/></cellXfs></styleSheet>`,
  'xl/worksheets/sheet1.xml': H + `<worksheet ${X}><sheetData>${N(20000, (r) => `<row r="${r + 1}">${N(12, (c) => { const a = `r="${col(c)}${r + 1}"`; return r === 0 || c === 0 ? `<c ${a} s="2" t="inlineStr"><is><t>${L[(r + c) % L.length]} ${r}</t></is></c>` : `<c ${a} s="${c % 4 === 3 ? 3 : c % 2}"><v>${((r * 37 + c * 911) % 99991) / 7}</v></c>`; })}</row>`)}</sheetData><conditionalFormatting sqref="B2:H20001"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>9000</formula></cfRule><cfRule type="colorScale" priority="2"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFFFFFFF"/><color rgb="FF88CC88"/></colorScale></cfRule></conditionalFormatting></worksheet>`,
}));
const P = `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${R}" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"`;
const TREE = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>';
const S3 = '<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>';
const theme = H + `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="T"><a:themeElements><a:clrScheme name="c">${[['dk1', '000000'], ['lt1', 'FFFFFF'], ['dk2', '222222'], ['lt2', 'EEEEEE'], ['accent1', '4472C4'], ['accent2', 'ED7D31'], ['accent3', 'A5A5A5'], ['accent4', 'FFC000'], ['accent5', '5B9BD5'], ['accent6', '70AD47'], ['hlink', '0563C1'], ['folHlink', '954F72']].map(([n, v]) => `<a:${n}><a:srgbClr val="${v}"/></a:${n}>`).join('')}</a:clrScheme><a:fontScheme name="f"><a:majorFont><a:latin typeface="Noto Sans"/><a:ea typeface="Noto Sans JP"/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Noto Sans"/><a:ea typeface="Noto Sans JP"/><a:cs typeface=""/></a:minorFont></a:fontScheme><a:fmtScheme name="m"><a:fillStyleLst>${S3.repeat(3)}</a:fillStyleLst><a:lnStyleLst>${`<a:ln w="9525">${S3}</a:ln>`.repeat(3)}</a:lnStyleLst><a:effectStyleLst>${'<a:effectStyle><a:effectLst/></a:effectStyle>'.repeat(3)}</a:effectStyleLst><a:bgFillStyleLst>${S3.repeat(3)}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`;
const shape = (i, k) => `<p:sp><p:nvSpPr><p:cNvPr id="${k + 2}" name="S${k}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${300000 + (k % 5) * 2300000}" y="${200000 + Math.floor(k / 5) * 1100000}"/><a:ext cx="2200000" cy="1000000"/></a:xfrm><a:prstGeom prst="${['rect', 'roundRect', 'ellipse', 'chevron', 'hexagon'][k % 5]}"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="accent${k % 6 + 1}"><a:lumMod val="60000"/><a:lumOff val="40000"/></a:schemeClr></a:solidFill></p:spPr><p:txBody><a:bodyPr wrap="square"><a:normAutofit/></a:bodyPr><a:p><a:r><a:rPr lang="en-US" sz="1000"/><a:t>${lat(i + k, 10)}</a:t></a:r></a:p><a:p><a:r><a:rPr lang="ja-JP" sz="900"/><a:t>${J.slice(k % 10, k % 10 + 18)}</a:t></a:r></a:p></p:txBody></p:sp>`;
const files = {
  'ppt/theme/theme1.xml': theme,
  'ppt/slideMasters/slideMaster1.xml': H + `<p:sldMaster ${P}><p:cSld><p:spTree>${TREE}</p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>`,
  'ppt/slideMasters/_rels/slideMaster1.xml.rels': rels([['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml'], ['rId2', 'theme', '../theme/theme1.xml']]),
  'ppt/slideLayouts/slideLayout1.xml': H + `<p:sldLayout ${P}><p:cSld><p:spTree>${TREE}</p:spTree></p:cSld></p:sldLayout>`,
  'ppt/slideLayouts/_rels/slideLayout1.xml.rels': rels([['rId1', 'slideMaster', '../slideMasters/slideMaster1.xml']]),
  '_rels/.rels': rels([['rId1', 'officeDocument', 'ppt/presentation.xml']]),
};
const SL = 200, ct = [['/ppt/presentation.xml', 'presentationml.presentation.main'], ['/ppt/slideMasters/slideMaster1.xml', 'presentationml.slideMaster'], ['/ppt/slideLayouts/slideLayout1.xml', 'presentationml.slideLayout'], ['/ppt/theme/theme1.xml', 'theme']], pr = [['rId1', 'slideMaster', 'slideMasters/slideMaster1.xml']];
for (let i = 0; i < SL; i++) {
  files[`ppt/slides/slide${i + 1}.xml`] = H + `<p:sld ${P}><p:cSld><p:spTree>${TREE}${N(30, (k) => shape(i, k))}</p:spTree></p:cSld></p:sld>`;
  files[`ppt/slides/_rels/slide${i + 1}.xml.rels`] = rels([['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml']]);
  ct.push([`/ppt/slides/slide${i + 1}.xml`, 'presentationml.slide']); pr.push([`rId${i + 2}`, 'slide', `slides/slide${i + 1}.xml`]);
}
files['ppt/presentation.xml'] = H + `<p:presentation ${P}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst>${N(SL, (i) => `<p:sldId id="${256 + i}" r:id="rId${i + 2}"/>`)}</p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`;
files['ppt/_rels/presentation.xml.rels'] = rels(pr); files['[Content_Types].xml'] = types(ct);
writeFileSync(join(out, 'gen-shapes.pptx'), zipStored(files));
