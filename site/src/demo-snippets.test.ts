import { describe, expect, it } from 'vitest';
import { docxSnippets, pptxSnippets } from './lib/demo-snippets.js';

describe('official-site engine snippet names', () => {
  it('names DocxDocument values doc, which does not hide the browser document', () => {
    expect(docxSnippets.scroll).toContain("import { DocxScrollViewer, googleFonts } from '@silurus/ooxml/docx'");
    expect(docxSnippets.scroll).toContain('new DocxScrollViewer(scroller');
    expect(docxSnippets.scroll).not.toContain('DocxDocument.load');
    expect(docxSnippets.thumbnails).toContain('const doc = await DocxDocument.load');
    expect(docxSnippets.masterdetail).toContain('const doc = await DocxDocument.load');
    expect(docxSnippets.masterdetail).toContain('DocxViewer.fromDocument(detailCanvas, doc, {');
    expect(docxSnippets.masterdetail).not.toContain('viewer.load(');
  });

  it('uses presentation for PptxPresentation values', () => {
    expect(pptxSnippets.scroll).toContain("import { PptxScrollViewer, googleFonts } from '@silurus/ooxml/pptx'");
    expect(pptxSnippets.scroll).toContain('new PptxScrollViewer(scroller');
    expect(pptxSnippets.scroll).not.toContain('PptxPresentation.load');
    expect(pptxSnippets.thumbnails).toContain('const presentation = await PptxPresentation.load');
    expect(pptxSnippets.masterdetail).toContain('const presentation = await PptxPresentation.load');
    expect(pptxSnippets.masterdetail).toContain('PptxViewer.fromPresentation(detailCanvas, presentation, {');
    expect(pptxSnippets.masterdetail).not.toContain('viewer.load(');
    expect(Object.values(pptxSnippets).join('\n')).not.toContain('const doc');
  });
});
