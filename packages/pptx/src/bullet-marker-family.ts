import type { TextBody } from './types';

type MarkerParagraph = Pick<TextBody['paragraphs'][number], 'bullet' | 'runs' | 'defFontFamily'>;

/**
 * The authored family a paragraph's character or auto-number marker paints
 * with (renderer paragraphBullet, §21.1.2.4): its `a:buFont`; without one
 * (`a:buFontTx`, §21.1.2.4.7, or no typeface element) the marker follows the
 * text, the first run that names a family, else the paragraph's default.
 * Paint, font demand, substitute proof and face requests all resolve the
 * marker face here, so they agree.
 */
export function bulletMarkerFamily(paragraph: MarkerParagraph): string | null {
  const bullet = paragraph.bullet;
  if (bullet.type !== 'char' && bullet.type !== 'autoNum') return null;
  if (bullet.fontFamily) return bullet.fontFamily;
  for (const run of paragraph.runs) {
    if (run.type === 'text' && run.fontFamily) return run.fontFamily;
  }
  return paragraph.defFontFamily ?? null;
}
