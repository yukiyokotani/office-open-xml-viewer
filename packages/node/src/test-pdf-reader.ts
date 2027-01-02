import { inflateSync } from 'node:zlib';

/** A font's `/ToUnicode` map and the hexadecimal digits of one of its codes. */
interface PdfFont { readonly map: Map<number, string>; readonly digits: number }

export interface ReadPdfPage {
  /** `/MediaBox` as written: left, bottom, right, top. */
  readonly box: readonly number[];
  /** Decoded drawing operators. */
  readonly content: string;
  /** Text in drawing order, decoded through the fonts' `/ToUnicode` maps. */
  readonly text: string;
  /** Line widths by the name of the graphics state that sets them. */
  readonly lineWidths: ReadonlyMap<string, number>;
}

/**
 * A small strict PDF reader for tests, independent of the export's own code. It
 * resolves every object through the chain of cross-reference tables (ISO 32000-1
 * §7.5.4 to §7.5.6) and throws where an offset does not hit its object, which
 * the usual readers repair in silence.
 */
export function readPdf(file: Uint8Array): ReadPdfPage[] {
  const pdf = Buffer.from(file.buffer, file.byteOffset, file.byteLength);
  const raw = pdf.toString('latin1');
  if (!raw.startsWith('%PDF-') || !raw.trimEnd().endsWith('%%EOF')) throw new Error('not a whole PDF file');
  const offsets = new Map<number, number>();
  let root: number | undefined;
  let at: number | undefined = Number(/startxref\s+(\d+)\s+%%EOF\s*$/.exec(raw)![1]);
  while (at !== undefined) {
    let cursor = at;
    const line = (): string => {
      const end = raw.indexOf('\n', cursor);
      const value = raw.slice(cursor, end);
      cursor = end + 1;
      return value;
    };
    if (line().trim() !== 'xref') throw new Error(`no cross-reference table at ${at}`);
    for (let head = line(); !head.startsWith('trailer'); head = line()) {
      const [first, count] = head.split(' ').map(Number) as [number, number];
      for (let i = 0; i < count; i += 1) {
        const entry = raw.slice(cursor, cursor + 20);
        if (!/^\d{10} \d{5} [nf][ \r][\r\n]$/.test(entry)) throw new Error(`entry ${JSON.stringify(entry)}`);
        cursor += 20;
        // The newest table comes first and wins.
        if (entry[17] === 'n' && !offsets.has(first + i)) offsets.set(first + i, Number(entry.slice(0, 10)));
      }
    }
    const trailer = raw.slice(cursor, raw.indexOf('startxref', cursor));
    root ??= Number(/\/Root (\d+) 0 R/.exec(trailer)![1]);
    const previous = /\/Prev (\d+)/.exec(trailer);
    at = previous ? Number(previous[1]) : undefined;
  }
  const dictionary = (id: number): string => {
    const start = offsets.get(id);
    if (start === undefined || !raw.startsWith(`${id} 0 obj`, start)) throw new Error(`object ${id} is not at ${start}`);
    const ends = [raw.indexOf('endobj', start), raw.indexOf('stream\n', start)].filter((end) => end >= 0);
    return raw.slice(start, Math.min(...ends));
  };
  const stream = (id: number): string => {
    const head = dictionary(id);
    const start = raw.indexOf('stream\n', offsets.get(id)!) + 'stream\n'.length;
    const data = pdf.subarray(start, start + Number(/\/Length (\d+)/.exec(head)![1]));
    return (head.includes('/FlateDecode') ? inflateSync(data) : data).toString('latin1');
  };
  const utf16 = (hex: string): string => Buffer.from(hex, 'hex').swap16().toString('utf16le');
  const unicode = (font: number): PdfFont => {
    const map = new Map<number, string>();
    const source = /\/ToUnicode (\d+) 0 R/.exec(dictionary(font));
    if (!source) return { map, digits: 4 };
    const cmap = stream(Number(source[1]));
    for (const [, block] of cmap.matchAll(/beginbfchar([\s\S]*?)endbfchar/g)) {
      for (const [, code, to] of block!.matchAll(/<(\w+)> <(\w+)>/g)) map.set(parseInt(code!, 16), utf16(to!));
    }
    for (const [, block] of cmap.matchAll(/beginbfrange([\s\S]*?)endbfrange/g)) {
      for (const [, low, high, to] of block!.matchAll(/<(\w+)> <(\w+)> <(\w+)>/g)) {
        for (let code = parseInt(low!, 16); code <= parseInt(high!, 16); code += 1) {
          map.set(code, String.fromCharCode(parseInt(to!, 16) + code - parseInt(low!, 16)));
        }
      }
    }
    return { map, digits: /begincodespacerange\s*<(\w+)>/.exec(cmap)![1]!.length };
  };
  const pages: ReadPdfPage[] = [];
  const walk = (id: number): void => {
    const body = dictionary(id);
    const kids = /\/Kids \[([^\]]*)\]/.exec(body);
    if (kids) {
      for (const [, kid] of kids[1]!.matchAll(/(\d+) 0 R/g)) walk(Number(kid));
      return;
    }
    const fonts = new Map([...body.matchAll(/\/F(\d+) (\d+) 0 R/g)].map(([, name, font]) => [name!, unicode(Number(font))]));
    const lineWidths = new Map<string, number>();
    for (const [, name, state] of body.matchAll(/\/(G\d+) (\d+) 0 R/g)) {
      const width = /\/LW ([\d.]+)/.exec(dictionary(Number(state)));
      if (width) lineWidths.set(name!, Number(width[1]));
    }
    const content = stream(Number(/\/Contents (\d+) 0 R/.exec(body)![1]));
    let font: PdfFont | undefined;
    let text = '';
    for (const [, name, codes] of content.matchAll(/\/F(\d+) [\d.]+ Tf|<(\w+)> Tj/g)) {
      if (name) font = fonts.get(name);
      else if (font) {
        for (let i = 0; i < codes!.length; i += font.digits) text += font.map.get(parseInt(codes!.slice(i, i + font.digits), 16)) ?? '';
      }
    }
    pages.push({
      box: /\/MediaBox \[([^\]]*)\]/.exec(body)![1]!.trim().split(/\s+/).map(Number),
      content,
      text,
      lineWidths,
    });
  };
  walk(Number(/\/Pages (\d+) 0 R/.exec(dictionary(root!))![1]));
  return pages;
}
