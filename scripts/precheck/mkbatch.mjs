// Derive a "batch" fixture (one page load, many documents) from each package's VRT fixture.
//   node mkbatch.mjs CHECKOUT   -> packages/<fmt>/tests/visual/precheck-batch.html (untracked)
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
const root = process.argv[2];
const D = {
  docx: `let d; window.loadDoc = async (f, w) => { d?.destroy(); d = await DocxDocument.load('/' + f, { math, threeD, regionMap, tiff, chartEx }); window.unit = (i) => stableCanvasRender({ render: () => d.renderPage(canvas, i, { width: w || 595, dpr: 1 }), fonts: document.fonts, nextFrame: () => new Promise((r) => requestAnimationFrame(r)) }); return d.pageCount; };`,
  pptx: `let d; window.loadDoc = async (f, w) => { d?.destroy(); viewerOptions.width = w || 1280; let bad; viewerOptions.onError = (e) => { bad = e; }; d = new PptxViewer(canvas, viewerOptions); await d.load(await (await fetch('/' + f)).arrayBuffer()); if (bad) throw bad; window.unit = (i) => d.goToSlide(i); return d.slideCount; };`,
  xlsx: `let d; window.loadDoc = async (f) => { d?.destroy(); d = await XlsxWorkbook.load('/' + f, { threeD, regionMap, tiff, chartEx }); window.unit = (i) => d.renderViewport(canvas, i, { row: 1, col: 1, rows: 40, cols: 10 }, { width: 1280, height: 960, dpr: 1 }); return d.sheetCount; };`,
};
for (const [fmt, code] of Object.entries(D)) {
  const dir = join(root, 'packages', fmt, 'tests/visual');
  let s = readFileSync(join(dir, 'fixture.html'), 'utf8');
  const at = fmt === 'pptx' ? s.indexOf('let viewer;') : s.indexOf("try {\n    if (params.get('fonts')");
  if (at < 0) throw new Error(fmt);
  s = s.slice(0, at) + (fmt === 'pptx' ? "scrollHost.remove(); await loadFixtureFonts(fixtureFontStylesheets, ['nunito sans']);" : '')
    + "await loadFixtureFonts(corpusFontStylesheets, ['noto sans', 'noto sans jp', 'noto sans arabic', 'noto sans hebrew']);\n"
    + code + "\ndocument.body.dataset.status = 'ready';\n</script>\n</body>\n</html>\n";
  writeFileSync(join(dir, 'precheck-batch.html'), s);
}
