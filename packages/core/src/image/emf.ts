import {
  MAX_METAFILE_CLIP_COMMANDS, MAX_METAFILE_PATH_COMMANDS,
  OoxmlDecodedImageLimitError, isOoxmlDecodedImageLimitError,
} from './pixel-budget.js';
// ── EMF (Enhanced Metafile) player ───────────────────────────────────────────
//
// Browsers cannot decode EMF via `createImageBitmap`, so the renderer falls back
// to this player for `.emf` blips — the EMF twin of {@link ./wmf.ts}. It is a
// *minimal but spec-faithful* [MS-EMF] interpreter: enough to rasterize the
// vector charts/diagrams Office embeds (e.g. sample-13.docx `word/media/
// image3.emf` / `image4.emf`, which carry their bars/axes as POLYGON16 /
// POLYLINE16 records and their labels as EXTTEXTOUTW text-out records, all
// scaled by a long run of MODIFYWORLDTRANSFORM affines).
//
// Format reference: ECMA-376 references WMF/EMF; the byte layout below follows
// the [MS-EMF] Enhanced Metafile Format spec.
//   - File = a sequence of records, each `u32 iType, u32 nSize`, then nSize−8
//     data bytes. nSize is 4-byte aligned; walk `offset += nSize`. The first
//     record is EMR_HEADER (iType=1); the last is EMR_EOF (iType=14).
//   - All values little-endian. COLORREF = u32 0x00BBGGRR (low byte = R), shared
//     byte layout with WMF (we reuse {@link colorRefToCss}).
//   - The full [MS-EMF] coordinate pipeline is world → page → device → target:
//       1. WORLD → PAGE: the world transform (EMR_SETWORLDTRANSFORM /
//          EMR_MODIFYWORLDTRANSFORM, [MS-EMF] 2.3.12), a 2×3 affine. Getting the
//          multiply order right ([MS-EMF] 2.3.12: MWT_LEFTMULTIPLY ⇒ the
//          supplied XFORM is the LEFT operand, `newWT = xform × WT`) is what
//          makes bars/axes/labels land in the right place in world-scaled files.
//       2. PAGE → DEVICE: the window→viewport mapping (SETMAPMODE +
//          SET{WINDOW,VIEWPORT}{ORG,EXT}EX + SCALE{WINDOW,VIEWPORT}EXTEX,
//          [MS-EMF] 2.3.11 / 2.1.21 MapMode). GDI computes device coords as
//          `D = (P − winOrg)·(vpExt/winExt) + vpOrg`. Under the default MM_TEXT
//          (winOrg=vpOrg=0, winExt=vpExt=1) this is the identity, so files that
//          scale purely with the world transform are unaffected; files that set
//          MM_ANISOTROPIC/ISOTROPIC + explicit window/viewport extents (common
//          for charts pasted as EMF, e.g. from Excel/Visio into pptx) map
//          correctly instead of collapsing to a blank/off-canvas raster.
//       3. DEVICE → TARGET: the EMR_HEADER rclFrame/rclBounds rectangle scaled
//          onto the W×H raster (see the HEADER case).
//
// Implemented records: HEADER, SETMAPMODE, SETWINDOWORGEX/SETWINDOWEXTEX,
// SETVIEWPORTORGEX/SETVIEWPORTEXTEX, SCALEWINDOWEXTEX/SCALEVIEWPORTEXTEX,
// SETWORLDTRANSFORM, MODIFYWORLDTRANSFORM,
// SAVEDC/RESTOREDC, SELECTOBJECT (incl. stock objects), DELETEOBJECT,
// CREATEPEN, EXTCREATEPEN, CREATEBRUSHINDIRECT, CREATEMONOBRUSH /
// CREATEDIBPATTERNBRUSHPT (→ average solid color), EXTCREATEFONTINDIRECTW,
// POLYLINE16/POLYGON16/POLYBEZIER16/POLYLINETO16/POLYBEZIERTO16 (+ their 32-bit
// twins), POLYPOLYGON16/POLYPOLYLINE16 (+ 32-bit twins), MOVETOEX, LINETO,
// RECTANGLE, ROUNDRECT, ELLIPSE, ARC, ARCTO, ANGLEARC, CHORD, PIE,
// SETARCDIRECTION, SETPOLYFILLMODE, EXTTEXTOUTW, SETTEXTCOLOR, SETTEXTALIGN,
// SETBKMODE, BITBLT (DIB source, or PATCOPY/BLACKNESS/WHITENESS/D without
// one), STRETCHDIBITS (minimal DIB decoder), EOF.
// BEGINPATH/ENDPATH/CLOSEFIGURE retain line/polygon/cubic/rectangle/arc/ellipse
// geometry in the device context's own path (EmfPath), apart from ordinary
// drawing; FILLPATH/STROKEPATH/STROKEANDFILLPATH paint it, FLATTENPATH keeps
// it, ABORTPATH discards it, and SAVEDC/RESTOREDC save and restore it. Clipping: SELECTCLIPPATH (AND/COPY),
// INTERSECTCLIPRECT, EXCLUDECLIPRECT and EXTSELECTCLIPRGN (AND/COPY/DIFF and
// the default-clip reset), scoped by SAVEDC/RESTOREDC; a clip record inside an
// open path bracket, or after ENDPATH while the closed path awaits the record
// that consumes it, clips without touching the path's figures.
// Content the player cannot reproduce (text variants other than EXTTEXTOUTW,
// POLYDRAW, region painting, flood fill, other blits, gradient fill, glyph
// paths, WIDENPATH, arcs under a reflected mapping, EMF+-only content that
// fails validation, damaged or malformed records) is collected into the
// playback's report. `renderEmfToBitmap` returns it with the bitmap
// (`EmfRasterResult`), and `decodeRasterOrMetafile` applies the caller's
// `IncompleteMetafilePolicy`: reject the picture, or keep the partial drawing
// with the report attached. Around a gap, playback draws exactly what it drew
// before the gap was detected, so the compatibility policy changes no output;
// playback has no global side effect. State records without a visible effect
// (SETICMMODE, SETMITERLIMIT, SETROP2, SETSTRETCHBLTMODE, SETMETARGN, palettes,
// dual-mode EMF+ comments) and unrecognized iTypes are skipped by nSize.
//
// Shared across the docx, pptx and xlsx renderers via
// {@link ./raster-or-metafile.ts}#decodeRasterOrMetafile, which sniffs the bytes and routes
// true EMF here.

import { metafileSymbolCodeToUnicode, metafileSymbolRepertoireFace } from '../fonts/metafile-symbol-encoding.js';
import { symbolCodeCoverage } from './wmf-text.js';
import { cssGenericFamily, genericClassFromPitchFamily } from '../fonts/font-class.js';
import { decodeDib, blitDibToCtx, type DecodedDib } from './dib.js';
import { colorRefToCss, isEmf } from './wmf.js';
import { createAuxCanvas } from '../canvas/aux-canvas.js';
import { quoteCssFontFamily, scopeServedFontFamilies } from '../internal/css-font-family.js';
import { EmfPlusPlayer, scanEmfPlus } from './emf-plus.js';

// EMF record type codes ([MS-EMF] 2.1.1 EMR enumeration; the subset we act on,
// others are skipped by nSize).
const EMR = {
  HEADER: 1,
  POLYBEZIER: 2,
  POLYGON: 3,
  POLYLINE: 4,
  POLYBEZIERTO: 5,
  POLYLINETO: 6,
  POLYPOLYLINE: 7,
  POLYPOLYGON: 8,
  SETWINDOWEXTEX: 9,
  SETWINDOWORGEX: 10,
  SETVIEWPORTEXTEX: 11,
  SETVIEWPORTORGEX: 12,
  EOF: 14,
  SETMAPMODE: 17,
  SETPOLYFILLMODE: 19,
  SETBKMODE: 18,
  SETTEXTALIGN: 22,
  SETTEXTCOLOR: 24,
  MOVETOEX: 27,
  SCALEVIEWPORTEXTEX: 31,
  SCALEWINDOWEXTEX: 32,
  SAVEDC: 33,
  RESTOREDC: 34,
  SETWORLDTRANSFORM: 35,
  MODIFYWORLDTRANSFORM: 36,
  SELECTOBJECT: 37,
  CREATEPEN: 38,
  CREATEBRUSHINDIRECT: 39,
  DELETEOBJECT: 40,
  ANGLEARC: 41,
  ELLIPSE: 42,
  RECTANGLE: 43,
  ROUNDRECT: 44,
  ARC: 45,
  CHORD: 46,
  PIE: 47,
  LINETO: 54,
  ARCTO: 55,
  POLYDRAW: 56,
  BEGINPATH: 59,
  ENDPATH: 60,
  CLOSEFIGURE: 61,
  FILLPATH: 62,
  STROKEANDFILLPATH: 63,
  STROKEPATH: 64,
  FLATTENPATH: 65,
  WIDENPATH: 66,
  SELECTCLIPPATH: 67,
  ABORTPATH: 68,
  EXTCREATEFONTINDIRECTW: 82,
  EXTTEXTOUTA: 83,
  EXTTEXTOUTW: 84,
  POLYBEZIER16: 85,
  POLYGON16: 86,
  POLYLINE16: 87,
  POLYBEZIERTO16: 88,
  POLYLINETO16: 89,
  POLYPOLYLINE16: 90,
  POLYPOLYGON16: 91,
  POLYDRAW16: 92,
  CREATEMONOBRUSH: 93,
  CREATEDIBPATTERNBRUSHPT: 94,
  EXTCREATEPEN: 95,
  POLYTEXTOUTA: 96,
  POLYTEXTOUTW: 97,
  SMALLTEXTOUT: 108,
  BITBLT: 76,
  STRETCHDIBITS: 81,
  SETPIXELV: 15,
  OFFSETCLIPRGN: 26,
  SETMETARGN: 28,
  EXCLUDECLIPRECT: 29,
  INTERSECTCLIPRECT: 30,
  EXTFLOODFILL: 53,
  SETARCDIRECTION: 57,
  GDICOMMENT: 70,
  FILLRGN: 71,
  FRAMERGN: 72,
  INVERTRGN: 73,
  PAINTRGN: 74,
  EXTSELECTCLIPRGN: 75,
  STRETCHBLT: 77,
  MASKBLT: 78,
  PLGBLT: 79,
  SETDIBITSTODEVICE: 80,
  ALPHABLEND: 114,
  TRANSPARENTBLT: 116,
  GRADIENTFILL: 118,
} as const;

/** Names of drawing records this player cannot draw ([MS-EMF] 2.1.1), used to
 *  report — never silently drop — content that a playback leaves out. */
const UNSUPPORTED_DRAWING: Readonly<Record<number, string>> = {
  [EMR.POLYDRAW]: 'EMR_POLYDRAW',
  [EMR.POLYDRAW16]: 'EMR_POLYDRAW16',
  [EMR.EXTTEXTOUTA]: 'EMR_EXTTEXTOUTA',
  [EMR.POLYTEXTOUTA]: 'EMR_POLYTEXTOUTA',
  [EMR.POLYTEXTOUTW]: 'EMR_POLYTEXTOUTW',
  [EMR.SMALLTEXTOUT]: 'EMR_SMALLTEXTOUT',
  [EMR.SETPIXELV]: 'EMR_SETPIXELV',
  [EMR.EXTFLOODFILL]: 'EMR_EXTFLOODFILL',
  [EMR.FILLRGN]: 'EMR_FILLRGN',
  [EMR.FRAMERGN]: 'EMR_FRAMERGN',
  [EMR.INVERTRGN]: 'EMR_INVERTRGN',
  [EMR.PAINTRGN]: 'EMR_PAINTRGN',
  [EMR.STRETCHBLT]: 'EMR_STRETCHBLT',
  [EMR.MASKBLT]: 'EMR_MASKBLT',
  [EMR.PLGBLT]: 'EMR_PLGBLT',
  [EMR.SETDIBITSTODEVICE]: 'EMR_SETDIBITSTODEVICE',
  [EMR.ALPHABLEND]: 'EMR_ALPHABLEND',
  [EMR.TRANSPARENTBLT]: 'EMR_TRANSPARENTBLT',
  [EMR.GRADIENTFILL]: 'EMR_GRADIENTFILL',
};

// ArcDirection enumeration ([MS-EMF] 2.1.2).
const AD_COUNTERCLOCKWISE = 1;
const AD_CLOCKWISE = 2;

// RegionMode enumeration ([MS-EMF] 2.1.29).
const RGN_AND = 1;
const RGN_DIFF = 4;
const RGN_COPY = 5;

// Stock object handle ids ([MS-EMF] 2.1.31 StockObject) — high bit 0x80000000
// set in a SELECTOBJECT handle.
const STOCK = {
  WHITE_BRUSH: 0x80000000,
  LTGRAY_BRUSH: 0x80000001,
  GRAY_BRUSH: 0x80000002,
  DKGRAY_BRUSH: 0x80000003,
  BLACK_BRUSH: 0x80000004,
  NULL_BRUSH: 0x80000005,
  WHITE_PEN: 0x80000006,
  BLACK_PEN: 0x80000007,
  NULL_PEN: 0x80000008,
  DC_BRUSH: 0x80000012,
  DC_PEN: 0x8000000e,
} as const;

// MapMode enumeration ([MS-EMF] 2.1.21). The metric modes below express a fixed
// physical size per logical unit; GDI derives their window/viewport extents from
// the reference-device resolution in the EMR_HEADER. MM_TEXT is 1 device px per
// logical unit (y-down); the metric modes are y-UP (viewport Y extent negative).
const MM = {
  TEXT: 1,
  LOMETRIC: 2, // 0.1 mm per unit
  HIMETRIC: 3, // 0.01 mm per unit
  LOENGLISH: 4, // 0.01 inch per unit
  HIENGLISH: 5, // 0.001 inch per unit
  TWIPS: 6, // 1/1440 inch per unit
  ISOTROPIC: 7,
  ANISOTROPIC: 8,
} as const;

// ── color ─────────────────────────────────────────────────────────────────
// COLORREF → CSS is shared with WMF (identical 0x00BBGGRR layout); imported as
// `colorRefToCss`.

// ── object table ─────────────────────────────────────────────────────────

interface Pen {
  kind: 'pen';
  stroke: string | null; // null = PS_NULL (no stroke)
  width: number; // logical width; mapped to device px via world+device scale
}
interface Brush {
  kind: 'brush';
  fill: string | null; // null = BS_NULL / hollow (no fill)
}
interface Font {
  kind: 'font';
  charset: number; // LOGFONT CharSet; SYMBOL_CHARSET uses a private font encoding
  pitchAndFamily: number; // LOGFONT PitchAndFamily ([MS-WMF] 2.2.2.14)
  height: number; // |lfHeight|, logical units
  weight: number; // lfWeight (400 normal, 700 bold)
  italic: boolean;
  face: string;
  escapement: number; // lfEscapement — tenths of a degree, counterclockwise
}
type EmfObject = Pen | Brush | Font;

// ── 2×3 affine world transform ([MS-EMF] 2.2.28 XFORM) ──────────────────────

interface Xform {
  m11: number;
  m12: number;
  m21: number;
  m22: number;
  dx: number;
  dy: number;
}

const identity = (): Xform => ({ m11: 1, m12: 0, m21: 0, m22: 1, dx: 0, dy: 0 });

/**
 * Affine product `A × B`, treating each 2×3 as a 3×3 with bottom row [0,0,1]
 * ([MS-EMF] 2.3.12). For MWT_LEFTMULTIPLY the supplied XFORM is the LEFT
 * operand (`newWT = xform × WT`); for MWT_RIGHTMULTIPLY it is the RIGHT operand.
 */
function mulXform(A: Xform, B: Xform): Xform {
  return {
    m11: A.m11 * B.m11 + A.m21 * B.m12,
    m12: A.m12 * B.m11 + A.m22 * B.m12,
    m21: A.m11 * B.m21 + A.m21 * B.m22,
    m22: A.m12 * B.m21 + A.m22 * B.m22,
    dx: A.m11 * B.dx + A.m21 * B.dy + A.dx,
    dy: A.m12 * B.dx + A.m22 * B.dy + A.dy,
  };
}

// ── little-endian cursor over a record's data region ────────────────────────
//
// EMF is 32-bit, so the primitives are i32/u32/f32 (plus i16 for POINTS).

class EmfCursor {
  private p: number;
  constructor(
    private readonly dv: DataView,
    private readonly start: number,
    private readonly end: number, // exclusive
  ) {
    this.p = start;
  }
  get pos(): number {
    return this.p;
  }
  set pos(v: number) {
    if (!Number.isInteger(v) || v < this.start || v > this.end) throw new RangeError('Invalid EMF cursor position');
    this.p = v;
  }
  get remaining(): number {
    return this.end - this.p;
  }
  private require(size: number): void {
    // MS-EMF 2.3: every field belongs to this record, even when the backing
    // DataView also contains the next record. Truncation is content damage,
    // never evidence of geometry that would cross a resource ceiling.
    if (!Number.isInteger(size) || size < 0 || this.remaining < size) throw new RangeError('Truncated EMF record');
  }
  u16(): number {
    this.require(2);
    const v = this.dv.getUint16(this.p, true);
    this.p += 2;
    return v;
  }
  i16(): number {
    this.require(2);
    const v = this.dv.getInt16(this.p, true);
    this.p += 2;
    return v;
  }
  i32(): number {
    this.require(4);
    const v = this.dv.getInt32(this.p, true);
    this.p += 4;
    return v;
  }
  u32(): number {
    this.require(4);
    const v = this.dv.getUint32(this.p, true);
    this.p += 4;
    return v;
  }
  f32(): number {
    this.require(4);
    const v = this.dv.getFloat32(this.p, true);
    this.p += 4;
    return v;
  }
  /** Read a 2×3 XFORM (6×f32). */
  xform(): Xform {
    return {
      m11: this.f32(),
      m12: this.f32(),
      m21: this.f32(),
      m22: this.f32(),
      dx: this.f32(),
      dy: this.f32(),
    };
  }
  skip(n: number): void {
    this.require(n);
    this.p += n;
  }
}

// ── any 2D context we can replay onto (Offscreen or HTMLCanvas) ─────────────

type AnyCtx = CanvasRenderingContext2D | OffscreenCanvasRenderingContext2D;

interface PlayState {
  ctx: AnyCtx;
  W: number; // target raster width (px)
  H: number; // target raster height (px)
  // device extent from EMR_HEADER rclBounds ([MS-EMF] 2.2.9)
  left: number;
  top: number;
  boundsW: number;
  boundsH: number;
  // GDI state
  wt: Xform; // current world transform (world → page)
  // window→viewport mapping ([MS-EMF] 2.3.11): page → device via
  // `D = (P − winOrg)·(vpExt/winExt) + vpOrg`. MM_TEXT default is the identity
  // (winOrg=vpOrg=0, winExt=vpExt=1), so world-scaled files are unchanged.
  mapMode: number;
  winOrgX: number;
  winOrgY: number;
  winExtX: number;
  winExtY: number;
  vpOrgX: number;
  vpOrgY: number;
  vpExtX: number;
  vpExtY: number;
  // Reference-device resolution from the EMR_HEADER, used to derive fixed
  // window/viewport extents for the metric map modes ([MS-EMF] 2.1.21).
  devPxPerMmX: number;
  devPxPerMmY: number;
  objects: Map<number, EmfObject>; // indexed by ihObject
  curPen: Pen | null;
  curBrush: Brush | null;
  curFont: Font | null;
  /** The document's served families and their private registered families
   *  (core `LoadedFontSources.families`); see wmf-text.ts. */
  fontFamilies?: ReadonlyMap<string, string>;
  textColor: string;
  bkMode: number; // 1 = TRANSPARENT
  textAlign: number;
  fillRule: CanvasFillRule;
  curX: number; // current position (logical)
  curY: number;
  stack: SavedDc[]; // SAVEDC/RESTOREDC graphics-state stack
  /** Answers of {@link facePresent}, by style and families. */
  facesPresent: Map<string, boolean>;
  drew: boolean;
  // The device context's path ([MS-EMF] 2.3.10), kept apart from the Canvas
  // current path that ordinary drawing records use (see EmfPath).
  path: EmfPath;
  inPath: boolean; // between BEGINPATH and ENDPATH — geometry builds `path`, no draw
  // A bracket closed by ENDPATH whose path no FILLPATH, STROKEPATH,
  // STROKEANDFILLPATH, SELECTCLIPPATH or ABORTPATH has consumed yet.
  pathHeld: boolean;
  pathDiscarded: boolean;
  // Path commands held by every live PathBuffer: the current path's and the
  // prefixes SAVEDC snapshots still reach, each buffer counted once.
  pathRetained: number;
  maxPathCommands: number;
  arcDirection: number; // EMR_SETARCDIRECTION ArcDirection; default AD_COUNTERCLOCKWISE
  // Clipping state. The GDI clip region is kept as the list of regions it is
  // the intersection of (empty = the default, unclipped). The canvas holds
  // one outstanding save, the playback base; the canvas clip is that list
  // applied on top of it. A change that is not an intersection (a reset, an
  // offset, RESTOREDC) rebuilds the canvas clip from the list, so it is exact
  // at every DC level. The list is persistent (see ClipList), so SAVEDC
  // snapshots and intersections share it instead of copying it.
  clip: ClipList;
  // Clip replay work charged so far (see MAX_EMF_CLIP_COMMANDS).
  clipWork: number;
  maxClipCommands: number;
  unsupported: Set<string>; // records that drew nothing although they draw content
}

/**
 * Maximum Canvas path commands retained by one EMF path bracket. This preserves
 * every previously admitted single geometry record: POLYPOLYGON may contain up
 * to 0x200000 points in at most 0x10000 closed sub-paths. The cumulative bound
 * prevents many individually valid records from multiplying that retained work.
 *
 * The same bound covers everything the device context retains, not only the
 * open bracket: the current path plus every prefix a SAVEDC snapshot keeps
 * (see PathBuffer). Repeated SAVEDC therefore cannot hold more path data than
 * one maximal path, which is what the playback kept before paths were saved.
 */
const MAX_EMF_PATH_COMMANDS = MAX_METAFILE_PATH_COMMANDS;

/**
 * Maximum clip replay work for one playback, in Canvas path commands: every
 * trace of a clip region (its first application and each rebuild of the canvas
 * clip on RESTOREDC, a clip reset or OFFSETCLIPRGN) is charged its outline's
 * commands, plus the path data SELECTCLIPPATH keeps for later rebuilds. A
 * canvas clip cannot be translated or popped region by region, so a rebuild
 * re-traces the whole intersection; without a ceiling, a large region offset
 * many times, or a long SAVEDC / intersect / RESTOREDC run over a deep clip,
 * would cost quadratic work from a small file. Four maximal paths' worth
 * leaves every admitted single region (one maximal SELECTCLIPPATH or
 * EXTSELECTCLIPRGN) room for several rebuilds.
 */
const MAX_EMF_CLIP_COMMANDS = MAX_METAFILE_CLIP_COMMANDS;

/** Maximum regions in one clip intersection: one maximal RGN_DIFF region
 *  (one region per rectangle) fits over an existing clip. Reported as a
 *  polygon count, the outlines the clip retains. */
const MAX_EMF_CLIP_REGIONS = 0x20000;

interface EmfReplayLimits {
  /** Package-internal override used by focused boundary tests. */
  maxPathCommands?: number;
}

/**
 * The path of the playback device context ([MS-EMF] 2.3.10 path bracket
 * records; GDI path semantics as exercised by Wine's gdi32 path tests).
 *
 * GDI keeps one path per device context, separate from ordinary drawing:
 *   - BEGINPATH discards any previous path and opens a new one; drawing
 *     records until ENDPATH add figures to it instead of painting.
 *   - ENDPATH closes the bracket; the path is then held in the DC. Drawing
 *     records outside a bracket paint immediately and never touch it.
 *   - FILLPATH, STROKEPATH, STROKEANDFILLPATH and SELECTCLIPPATH consume the
 *     held path; FLATTENPATH and WIDENPATH transform it and keep it held.
 *     All of them fail, leaving the path as it is, while the bracket is still
 *     open or when no path is held. ABORTPATH discards an open or held path.
 *   - SAVEDC saves the path with the rest of the DC state and RESTOREDC
 *     brings it back, including whether the bracket was open ([MS-EMF] 2.3.11
 *     state records EMR_SAVEDC / EMR_RESTOREDC restore the saved DC).
 *
 * Canvas has a single current path, which ordinary drawing resets, and
 * save()/restore() do not preserve it (HTML Canvas 2D). The DC path is
 * therefore recorded here in target pixels and traced onto the context only
 * by the record that consumes it.
 *
 * The commands live in a PathBuffer that SAVEDC snapshots share instead of
 * copying (see PathBuffer for how unreachable data is released).
 */
class EmfPath implements Sink {
  buf: PathBuffer = newPathBuffer();
  moveTo(x: number, y: number): void {
    this.buf.ops.push(PATH_MOVE, x, y);
  }
  lineTo(x: number, y: number): void {
    this.buf.ops.push(PATH_LINE, x, y);
  }
  bezierCurveTo(x1: number, y1: number, x2: number, y2: number, x: number, y: number): void {
    this.buf.ops.push(PATH_CUBIC, x1, y1, x2, y2, x, y);
  }
  closePath(): void {
    this.buf.ops.push(PATH_CLOSE);
  }
}

/**
 * Recorded path commands shared by the current path and SAVEDC snapshots.
 *
 * A buffer is only appended to while it is the current path. SAVEDC records
 * the buffer's extent in `saved` (and in its SavedDc) rather than copying it;
 * extents on one buffer are pushed in order and never decrease, so the last
 * one is the longest prefix any snapshot reaches. When the current path
 * leaves a buffer (a record discards the path, or RESTOREDC selects another
 * one) or a snapshot is popped, the buffer is cut back to that last extent,
 * or emptied when no snapshot is left, so no snapshot keeps the tail appended
 * after it was taken. `commands` counts the budgeted commands the buffer
 * holds and is charged to PlayState.pathRetained.
 */
interface PathBuffer {
  ops: number[];
  commands: number;
  saved: { length: number; commands: number }[];
}

function newPathBuffer(): PathBuffer {
  return { ops: [], commands: 0, saved: [] };
}

/** Cut a buffer that is no longer the current path back to what its
 *  remaining snapshots reach. Idempotent. */
function releasePathBuffer(s: PlayState, buf: PathBuffer): void {
  const keep = buf.saved[buf.saved.length - 1] ?? { length: 0, commands: 0 };
  if (buf.ops.length <= keep.length && buf.commands <= keep.commands) return;
  s.pathRetained -= buf.commands - keep.commands;
  buf.commands = keep.commands;
  // Shrinking the length lets the engine trim the backing store.
  buf.ops.length = keep.length;
}
const PATH_MOVE = 0;
const PATH_LINE = 1;
const PATH_CUBIC = 2;
const PATH_CLOSE = 3;

/** Trace recorded path commands onto a fresh Canvas current path. */
function tracePath(ctx: AnyCtx, ops: readonly number[]): void {
  ctx.beginPath();
  for (let i = 0; i < ops.length;) {
    switch (ops[i]) {
      case PATH_MOVE:
        ctx.moveTo(ops[i + 1], ops[i + 2]);
        i += 3;
        break;
      case PATH_LINE:
        ctx.lineTo(ops[i + 1], ops[i + 2]);
        i += 3;
        break;
      case PATH_CUBIC:
        ctx.bezierCurveTo(ops[i + 1], ops[i + 2], ops[i + 3], ops[i + 4], ops[i + 5], ops[i + 6]);
        i += 7;
        break;
      default:
        ctx.closePath();
        i += 1;
    }
  }
}

/** Where a geometry record's figure goes: the DC path inside a bracket,
 *  otherwise the Canvas current path it paints at once. */
function geometrySink(s: PlayState): Sink {
  return s.inPath ? s.path : s.ctx;
}

/** Give the current path a fresh, empty buffer and release the old one. */
function replacePathBuffer(s: PlayState): void {
  const old = s.path.buf;
  s.path.buf = newPathBuffer();
  releasePathBuffer(s, old);
}

/** Drop the DC path (open or held) and start from an empty one. */
function discardPath(s: PlayState): void {
  replacePathBuffer(s);
  s.inPath = false;
  s.pathHeld = false;
  s.pathDiscarded = false;
}

/** Charge `additional` commands to the open bracket before they are recorded.
 *  Past MAX_EMF_PATH_COMMANDS for everything the DC retains, the bracket is
 *  rejected. This is a resource ceiling, independent of the caller's
 *  incomplete-metafile compatibility policy. */
function reservePathCommands(s: PlayState, additional: number): boolean {
  if (!s.inPath) return true;
  if (s.pathDiscarded) return false;
  const next = s.pathRetained + additional;
  if (!Number.isSafeInteger(next) || additional < 0 || next > s.maxPathCommands) {
    replacePathBuffer(s);
    s.pathDiscarded = true;
    throw new OoxmlDecodedImageLimitError(
      'metafile-path-commands', s.maxPathCommands,
      Number.isSafeInteger(next) && next > s.maxPathCommands ? next : Number.MAX_SAFE_INTEGER,
    );
  }
  s.pathRetained = next;
  s.path.buf.commands += additional;
  return true;
}

function readablePointCount(c: EmfCursor, count: number, rp: PointReader): number {
  const bytesPerPoint = rp === readPoint16 ? 4 : 8;
  return Math.min(count, Math.floor(c.remaining / bytesPerPoint));
}

/** Snapshot of the graphics state pushed by EMR_SAVEDC. */
interface SavedDc {
  wt: Xform;
  mapMode: number;
  winOrgX: number;
  winOrgY: number;
  winExtX: number;
  winExtY: number;
  vpOrgX: number;
  vpOrgY: number;
  vpExtX: number;
  vpExtY: number;
  curPen: Pen | null;
  curBrush: Brush | null;
  curFont: Font | null;
  textColor: string;
  bkMode: number;
  textAlign: number;
  fillRule: CanvasFillRule;
  curX: number;
  curY: number;
  arcDirection: number;
  clip: ClipList;
  // The DC path (see PathBuffer): the shared buffer and its extent at
  // SAVEDC, and the bracket state that goes with it.
  pathBuf: PathBuffer;
  pathLength: number;
  pathCommands: number;
  inPath: boolean;
  pathHeld: boolean;
  pathDiscarded: boolean;
}

// ── coordinate pipeline ─────────────────────────────────────────────────────
//
// [MS-EMF] maps world → page → device → target:
//   1. world → PAGE via the world transform ([MS-EMF] 2.2.28 XFORM):
//        `Xp = m11·Xw + m21·Yw + dx`, `Yp = m12·Xw + m22·Yw + dy`
//   2. page → DEVICE via the window→viewport mapping ([MS-EMF] 2.3.11):
//        `Xd = (Xp − winOrgX)·(vpExtX/winExtX) + vpOrgX` (and likewise Y)
//   3. device → TARGET via the header frame/bounds → W×H raster scale.

/** world → page X (world transform only). */
function pageX(s: PlayState, xl: number, yl: number): number {
  return s.wt.m11 * xl + s.wt.m21 * yl + s.wt.dx;
}
/** world → page Y (world transform only). */
function pageY(s: PlayState, xl: number, yl: number): number {
  return s.wt.m12 * xl + s.wt.m22 * yl + s.wt.dy;
}

/** Raw page → device scale along X (`vpExtX/winExtX`), before any isotropic
 *  aspect correction; 1 under MM_TEXT. */
function rawPageScaleX(s: PlayState): number {
  return s.winExtX !== 0 ? s.vpExtX / s.winExtX : 1;
}
/** Raw page → device scale along Y (`vpExtY/winExtY`); 1 under MM_TEXT. */
function rawPageScaleY(s: PlayState): number {
  return s.winExtY !== 0 ? s.vpExtY / s.winExtY : 1;
}
/**
 * The common magnitude both axes use under MM_ISOTROPIC ([MS-EMF] 2.1.21):
 * "one unit along the x-axis is equal to one unit along the y-axis". GDI
 * realises that by shrinking the axis with the larger extent ratio down to the
 * SMALLER of the two |vpExt/winExt| ratios, so the picture fits its viewport
 * without distortion. Returns the shared |scale|; the callers reapply each
 * axis's sign so the y-flip (negative viewport extent) is preserved.
 */
function isotropicMagnitude(s: PlayState): number {
  return Math.min(Math.abs(rawPageScaleX(s)), Math.abs(rawPageScaleY(s)));
}
/** page → device scale along X. Under MM_ISOTROPIC both axes share the smaller
 *  |ratio| (equal-aspect, §2.1.21); otherwise the raw x ratio. */
function pageScaleX(s: PlayState): number {
  if (s.mapMode === MM.ISOTROPIC) {
    const raw = rawPageScaleX(s);
    return raw < 0 ? -isotropicMagnitude(s) : isotropicMagnitude(s);
  }
  return rawPageScaleX(s);
}
/** page → device scale along Y. Under MM_ISOTROPIC both axes share the smaller
 *  |ratio| (equal-aspect, §2.1.21); otherwise the raw y ratio. */
function pageScaleY(s: PlayState): number {
  if (s.mapMode === MM.ISOTROPIC) {
    const raw = rawPageScaleY(s);
    return raw < 0 ? -isotropicMagnitude(s) : isotropicMagnitude(s);
  }
  return rawPageScaleY(s);
}
/** page → device X ([MS-EMF] 2.3.11). */
function deviceX(s: PlayState, xp: number): number {
  return (xp - s.winOrgX) * pageScaleX(s) + s.vpOrgX;
}
/** page → device Y ([MS-EMF] 2.3.11). */
function deviceY(s: PlayState, yp: number): number {
  return (yp - s.winOrgY) * pageScaleY(s) + s.vpOrgY;
}

/** logical (world) point → target px: world transform, then window→viewport
 *  page→device, then device→target. */
function toPx(s: PlayState, xl: number, yl: number): [number, number] {
  const Xd = deviceX(s, pageX(s, xl, yl));
  const Yd = deviceY(s, pageY(s, xl, yl));
  const px = ((Xd - s.left) * s.W) / s.boundsW;
  const py = ((Yd - s.top) * s.H) / s.boundsH;
  return [px, py];
}

/** Average world scale magnitude (column-vector lengths) — the world→page part
 *  of the pen/font scale. */
function worldScale(s: PlayState): number {
  const sx = Math.hypot(s.wt.m11, s.wt.m12);
  const sy = Math.hypot(s.wt.m21, s.wt.m22);
  return (sx + sy) / 2;
}
/** Average page→device scale magnitude (window→viewport); 1 under MM_TEXT. */
function pageScale(s: PlayState): number {
  return (Math.abs(pageScaleX(s)) + Math.abs(pageScaleY(s))) / 2;
}
/** Average device→target scale (px per device unit). */
function deviceScale(s: PlayState): number {
  return (s.W / s.boundsW + s.H / s.boundsH) / 2;
}
/** Y-only world scale magnitude (Y column length) — for font px sizing. */
function worldScaleY(s: PlayState): number {
  return Math.hypot(s.wt.m21, s.wt.m22);
}
/** Y-only device→target scale — for font px sizing. */
function deviceScaleY(s: PlayState): number {
  return s.H / s.boundsH;
}

/** Device line width: scale the pen's logical width through world → page →
 *  device → target and clamp to ≥0.75 so hairlines stay visible. */
function deviceLineWidth(s: PlayState, logicalWidth: number): number {
  const w = logicalWidth * worldScale(s) * pageScale(s) * deviceScale(s);
  return Math.max(0.75, w);
}

/**
 * Apply EMR_SETMAPMODE ([MS-EMF] 2.3.11 / MapMode enumeration 2.1.21).
 *
 * MM_TEXT / MM_ANISOTROPIC / MM_ISOTROPIC leave the current window & viewport
 * origins/extents in place (the app sets them with the SET*ORGEX/SET*EXTEX
 * records). The five metric modes impose a fixed physical scale — one logical
 * unit is a fixed fraction of an inch or millimetre — with a y-UP axis; GDI
 * realizes that by fixed window/viewport extents derived from the reference
 * device resolution (px per mm from the EMR_HEADER). We compute those extents
 * so the page→device stage reproduces the physical scale. Origins reset to 0.
 */
function applyMapMode(s: PlayState, mode: number): void {
  s.mapMode = mode;
  if (mode === MM.TEXT) {
    // 1 logical unit = 1 device px, y-down. Reset to the identity mapping.
    s.winOrgX = 0;
    s.winOrgY = 0;
    s.vpOrgX = 0;
    s.vpOrgY = 0;
    s.winExtX = 1;
    s.winExtY = 1;
    s.vpExtX = 1;
    s.vpExtY = 1;
    return;
  }
  if (mode === MM.ANISOTROPIC || mode === MM.ISOTROPIC) {
    // The application supplies window/viewport extents explicitly; keep the
    // current ones (default 1:1 until a SET*EXTEX record arrives). ANISOTROPIC
    // scales each axis independently; ISOTROPIC forces both axes to the SMALLER
    // |vpExt/winExt| ratio (equal-aspect, [MS-EMF] 2.1.21) — that correction is
    // applied in pageScaleX/pageScaleY (gated on `mapMode === MM.ISOTROPIC`), so
    // it tracks any later SET*EXTEX / SCALE*EXTEX without recomputation here.
    return;
  }
  // Metric modes: a fixed physical unit per logical unit, y-UP. Realize as a
  // window extent of `unitMm` logical units mapping to `devPxPerMm` device px,
  // i.e. vpExt/winExt = px per logical unit. Needs the header device resolution;
  // if it is unknown, leave the mapping untouched (degrade to world-transform).
  if (s.devPxPerMmX <= 0 || s.devPxPerMmY <= 0) return;
  const MM_PER_INCH = 25.4;
  // Physical size, in millimetres, of ONE logical unit for each metric mode.
  const unitMm =
    mode === MM.LOMETRIC
      ? 0.1
      : mode === MM.HIMETRIC
        ? 0.01
        : mode === MM.LOENGLISH
          ? 0.01 * MM_PER_INCH
          : mode === MM.HIENGLISH
            ? 0.001 * MM_PER_INCH
            : mode === MM.TWIPS
              ? MM_PER_INCH / 1440
              : 0;
  if (unitMm <= 0) return;
  s.winOrgX = 0;
  s.winOrgY = 0;
  s.vpOrgX = 0;
  s.vpOrgY = 0;
  // 1 logical unit → unitMm mm → unitMm·devPxPerMm device px. Encode as
  // winExt=1, vpExt=px-per-unit. Viewport Y is negated: metric modes are y-UP
  // while device space is y-down ([MS-EMF] 2.1.21).
  s.winExtX = 1;
  s.winExtY = 1;
  s.vpExtX = unitMm * s.devPxPerMmX;
  s.vpExtY = -(unitMm * s.devPxPerMmY);
}

// ── stock objects ([MS-EMF] 2.1.31) ─────────────────────────────────────────

const STOCK_BRUSH: Record<number, Brush> = {
  [STOCK.WHITE_BRUSH]: { kind: 'brush', fill: '#ffffff' },
  [STOCK.LTGRAY_BRUSH]: { kind: 'brush', fill: '#c0c0c0' },
  [STOCK.GRAY_BRUSH]: { kind: 'brush', fill: '#808080' },
  [STOCK.DKGRAY_BRUSH]: { kind: 'brush', fill: '#404040' },
  [STOCK.BLACK_BRUSH]: { kind: 'brush', fill: '#000000' },
  [STOCK.NULL_BRUSH]: { kind: 'brush', fill: null },
};
const STOCK_PEN: Record<number, Pen> = {
  [STOCK.WHITE_PEN]: { kind: 'pen', stroke: '#ffffff', width: 1 },
  [STOCK.BLACK_PEN]: { kind: 'pen', stroke: '#000000', width: 1 },
  [STOCK.NULL_PEN]: { kind: 'pen', stroke: null, width: 1 },
  [STOCK.DC_PEN]: { kind: 'pen', stroke: '#000000', width: 1 },
};

/** Apply a stock-object handle to the current pen/brush. Unknown stock ids are
 *  a no-op (leave current). */
function selectStock(s: PlayState, handle: number): void {
  const brush = STOCK_BRUSH[handle];
  if (brush) {
    s.curBrush = brush;
    return;
  }
  const pen = STOCK_PEN[handle];
  if (pen) {
    s.curPen = pen;
    return;
  }
  if (handle === STOCK.DC_BRUSH) {
    // DC_BRUSH defaults to white; keep current if any, else fall back to black.
    s.curBrush = s.curBrush ?? { kind: 'brush', fill: '#000000' };
  }
  // Anything else: no-op.
}

// ── DIB decoder ([MS-WMF] 2.2.2.9 DeviceIndependentBitmap, BITMAPINFOHEADER) ──
//
// The decode + blit live in the shared {@link ./dib.ts} module (used by both the
// EMF and WMF players); imported here as {@link decodeDib} / {@link blitDibToCtx}
// / {@link DecodedDib}. `dibAverageColor` (EMF-only, for CREATEDIBPATTERNBRUSHPT
// → average solid color) stays local.

/** Average RGB of a decoded DIB (skipping fully transparent pixels) → CSS. */
function dibAverageColor(dib: DecodedDib): string {
  let r = 0;
  let g = 0;
  let b = 0;
  let n = 0;
  for (let i = 0; i < dib.data.length; i += 4) {
    if (dib.data[i + 3] === 0) continue;
    r += dib.data[i];
    g += dib.data[i + 1];
    b += dib.data[i + 2];
    n++;
  }
  if (n === 0) return '#808080';
  const hex = (v: number) =>
    Math.round(v / n)
      .toString(16)
      .padStart(2, '0');
  return `#${hex(r)}${hex(g)}${hex(b)}`;
}

// ── point readers (16-bit vs 32-bit) ────────────────────────────────────────

type PointReader = (c: EmfCursor) => [number, number];
const readPoint16: PointReader = (c) => [c.i16(), c.i16()];
const readPoint32: PointReader = (c) => [c.i32(), c.i32()];

// Existing per-record work/allocation ceilings are library policy, not MS-EMF
// count restrictions. An oversized declaration is only proof when its complete
// payload is present; otherwise keep the old malformed-record fallback.
const MAX_EMF_RECORD_POINTS = 0x100000;
const MAX_EMF_POLYPOLY_POINTS = 0x200000;
const MAX_EMF_RECORD_POLYGONS = 0x10000;
const MAX_EMF_REGION_RECTANGLES = 0x10000;
const MAX_EMF_TEXT_UNITS = 0x10000;

function admitRecordPoints(c: EmfCursor, count: number, rp: PointReader): boolean {
  if (count <= MAX_EMF_RECORD_POINTS) return true;
  if (readablePointCount(c, count, rp) !== count) return false;
  throw new OoxmlDecodedImageLimitError('metafile-record-points', MAX_EMF_RECORD_POINTS, count);
}

// ── poly drawing ────────────────────────────────────────────────────────────

/** EMR_POLYLINE(16): open path stroked with the current pen. */
function strokePolyline(s: PlayState, c: EmfCursor, rp: PointReader): void {
  if (c.remaining < 20) return; // incomplete bounds/count header is malformed
  c.skip(16); // RECTL rclBounds — drawing uses world transform, not bounds
  const count = c.u32();
  if (count < 2) return;
  if (!admitRecordPoints(c, count, rp)) return;
  if (!s.inPath && (!s.curPen || s.curPen.stroke == null)) {
    // No geometry to paint. Per-record admission still precedes this no-op:
    // a fully supplied oversized record must not depend on selected DC state.
    return;
  }
  const { ctx } = s;
  const sink = geometrySink(s);
  const appendPath = reservePathCommands(s, readablePointCount(c, count, rp));
  if (!s.inPath) ctx.beginPath();
  let lx = 0;
  let ly = 0;
  for (let i = 0, readable = readablePointCount(c, count, rp); i < readable; i++) {
    const [xl, yl] = rp(c);
    const [px, py] = toPx(s, xl, yl);
    if (appendPath) {
      if (i === 0) sink.moveTo(px, py);
      else sink.lineTo(px, py);
    }
    lx = xl;
    ly = yl;
  }
  if (!s.inPath && s.curPen?.stroke != null) {
    ctx.strokeStyle = s.curPen.stroke;
    ctx.lineWidth = deviceLineWidth(s, s.curPen.width);
    ctx.stroke();
    s.drew = true;
  }
  s.curX = lx;
  s.curY = ly;
}

/** EMR_POLYLINETO(16): like POLYLINE but the implicit first point is the
 *  current position; updates current position. */
function strokePolylineTo(s: PlayState, c: EmfCursor, rp: PointReader): void {
  if (c.remaining < 20) return; // incomplete bounds/count header is malformed
  c.skip(16);
  const count = c.u32();
  if (count < 1 || !admitRecordPoints(c, count, rp)) return;
  const { ctx } = s;
  const draw = s.inPath || (s.curPen != null && s.curPen.stroke != null);
  const appendPath = !s.inPath || reservePathCommands(s, readablePointCount(c, count, rp));
  if (draw) {
    if (!s.inPath) {
      ctx.beginPath();
      const [px0, py0] = toPx(s, s.curX, s.curY);
      ctx.moveTo(px0, py0);
    }
  }
  for (let i = 0, readable = readablePointCount(c, count, rp); i < readable; i++) {
    const [xl, yl] = rp(c);
    if (draw && appendPath) {
      const [px, py] = toPx(s, xl, yl);
      geometrySink(s).lineTo(px, py);
    }
    s.curX = xl;
    s.curY = yl;
  }
  if (draw && !s.inPath && s.curPen) {
    ctx.strokeStyle = s.curPen.stroke as string;
    ctx.lineWidth = deviceLineWidth(s, s.curPen.width);
    ctx.stroke();
    s.drew = true;
  }
}

/** EMR_POLYGON(16): closed path filled (brush) + stroked (pen). */
function fillStrokePolygon(s: PlayState, c: EmfCursor, rp: PointReader): void {
  if (c.remaining < 20) return; // incomplete bounds/count header is malformed
  c.skip(16);
  const count = c.u32();
  if (count < 2 || !admitRecordPoints(c, count, rp)) return;
  const { ctx } = s;
  const sink = geometrySink(s);
  const readableCount = readablePointCount(c, count, rp);
  // No first point means no figure and no closePath command to retain.
  const appendPath = reservePathCommands(s, readableCount > 0 ? readableCount + 1 : 0);
  if (!s.inPath) ctx.beginPath();
  let started = false;
  for (let i = 0, readable = readablePointCount(c, count, rp); i < readable; i++) {
    const [xl, yl] = rp(c);
    const [px, py] = toPx(s, xl, yl);
    if (!started) {
      if (appendPath) sink.moveTo(px, py);
      started = true;
    } else if (appendPath) sink.lineTo(px, py);
  }
  if (!started) return;
  if (appendPath) sink.closePath();
  if (s.inPath) return; // path bracket: defer fill/stroke
  if (s.curBrush && s.curBrush.fill != null) {
    ctx.fillStyle = s.curBrush.fill;
    ctx.fill(s.fillRule);
    s.drew = true;
  }
  if (s.curPen && s.curPen.stroke != null) {
    ctx.strokeStyle = s.curPen.stroke;
    ctx.lineWidth = deviceLineWidth(s, s.curPen.width);
    ctx.stroke();
    s.drew = true;
  }
}

/** EMR_POLYBEZIER(16) / ...TO: cubic Bézier — start (or current pos for the
 *  ...TO variant), then triples of (control, control, end). Stroked open. */
function strokePolyBezier(
  s: PlayState,
  c: EmfCursor,
  rp: PointReader,
  isTo: boolean,
): void {
  if (c.remaining < 20) return; // incomplete bounds/count header is malformed
  c.skip(16);
  const count = c.u32();
  if (count < 1 || !admitRecordPoints(c, count, rp)) return;
  const readableCount = readablePointCount(c, count, rp);
  const startPoints = isTo ? 0 : 1;
  const commands = readableCount < startPoints + 3
    ? 0 : startPoints + Math.floor((readableCount - startPoints) / 3);
  const appendPath = !s.inPath || reservePathCommands(s, commands);
  if (s.inPath && !appendPath) {
    for (let i = 0; i < readableCount; i++) {
      const [xl, yl] = rp(c);
      s.curX = xl;
      s.curY = yl;
    }
    return;
  }
  const pts: Array<[number, number]> = [];
  for (let i = 0, readable = readablePointCount(c, count, rp); i < readable; i++) {
    pts.push(rp(c));
  }
  if (pts.length < (isTo ? 3 : 4)) {
    if (pts.length) {
      s.curX = pts[pts.length - 1][0];
      s.curY = pts[pts.length - 1][1];
    }
    return;
  }
  const draw = s.inPath || (s.curPen != null && s.curPen.stroke != null);
  const { ctx } = s;
  const sink = geometrySink(s);
  if (draw) {
    if (!s.inPath) ctx.beginPath();
    const start = isTo ? toPx(s, s.curX, s.curY) : toPx(s, pts[0][0], pts[0][1]);
    if (!isTo || !s.inPath) sink.moveTo(start[0], start[1]);
  }
  let i = isTo ? 0 : 1;
  for (; i + 2 < pts.length + (isTo ? 1 : 0); i += 3) {
    const c1 = pts[i];
    const c2 = pts[i + 1];
    const end = pts[i + 2];
    if (!c1 || !c2 || !end) break;
    if (draw) {
      const p1 = toPx(s, c1[0], c1[1]);
      const p2 = toPx(s, c2[0], c2[1]);
      const pe = toPx(s, end[0], end[1]);
      sink.bezierCurveTo(p1[0], p1[1], p2[0], p2[1], pe[0], pe[1]);
    }
    s.curX = end[0];
    s.curY = end[1];
  }
  if (draw && !s.inPath && s.curPen) {
    ctx.strokeStyle = s.curPen.stroke as string;
    ctx.lineWidth = deviceLineWidth(s, s.curPen.width);
    ctx.stroke();
    s.drew = true;
  }
}

/** EMR_POLYPOLYGON(16) / POLYPOLYLINE(16): one path spanning all sub-polys so
 *  the fill rule resolves holes correctly. Polygon variant fills+strokes;
 *  polyline variant only strokes. */
function fillStrokePolyPoly(
  s: PlayState,
  c: EmfCursor,
  rp: PointReader,
  isPolygon: boolean,
): void {
  if (c.remaining < 24) return; // incomplete bounds/count header is malformed
  c.skip(16); // RECTL rclBounds
  const numPolys = c.u32();
  const totalPoints = c.u32();
  if (numPolys === 0 || numPolys > Math.floor(c.remaining / 4)) return;
  const countsStart = c.pos;
  let countedPoints = 0;
  for (let i = 0; i < numPolys; i++) {
    countedPoints += c.u32();
    if (countedPoints > totalPoints) return; // inconsistent, with arithmetic bounded by u32 totals
  }
  if (countedPoints !== totalPoints) return;
  const readableCount = readablePointCount(c, totalPoints, rp);
  if (numPolys > MAX_EMF_RECORD_POLYGONS || totalPoints > MAX_EMF_POLYPOLY_POINTS) {
    // Validate both count tables and actual payload before classifying a
    // resource crossing; never allocate an oversized counts/points array.
    if (readableCount !== totalPoints) return;
    if (numPolys > MAX_EMF_RECORD_POLYGONS) {
      throw new OoxmlDecodedImageLimitError('metafile-record-polygons', MAX_EMF_RECORD_POLYGONS, numPolys);
    }
    throw new OoxmlDecodedImageLimitError('metafile-record-points', MAX_EMF_POLYPOLY_POINTS, totalPoints);
  }
  // Empty sub-polygons paint nothing, but a complete count table still
  // proves its polygon-count crossing. Do not let zero total points bypass
  // admission; inconsistent or truncated tables already returned above.
  if (totalPoints === 0) return;
  const pointsStart = c.pos;
  c.pos = countsStart;
  const counts: number[] = [];
  let remainingPoints = readableCount;
  let commands = 0;
  for (let i = 0; i < numPolys; i++) {
    const count = c.u32();
    const readable = Math.min(count, remainingPoints);
    remainingPoints -= readable;
    counts.push(count);
    // Counts below two are skipped. A truncated nonempty polygon retains its
    // readable prefix and closing command, but an empty one appends nothing.
    if (count >= 2 && readable > 0) commands += readable + (isPolygon ? 1 : 0);
  }
  c.pos = pointsStart;
  const { ctx } = s;
  const appendPath = reservePathCommands(s, commands);
  const sink = geometrySink(s);
  if (!s.inPath) ctx.beginPath(); // in a path bracket: accumulate in the DC path
  let any = false;
  for (const cnt of counts) {
    const readable = readablePointCount(c, cnt, rp);
    if (cnt < 2 || readable === 0) {
      for (let i = 0; i < readable; i++) rp(c);
      continue;
    }
    for (let i = 0; i < readable; i++) {
      const [xl, yl] = rp(c);
      if (appendPath) {
        const [px, py] = toPx(s, xl, yl);
        if (i === 0) sink.moveTo(px, py);
        else sink.lineTo(px, py);
      }
    }
    if (isPolygon && appendPath) sink.closePath();
    any = true;
  }
  if (!any || s.inPath) return; // path bracket: geometry added, defer fill/stroke
  if (isPolygon && s.curBrush && s.curBrush.fill != null) {
    ctx.fillStyle = s.curBrush.fill;
    ctx.fill(s.fillRule);
    s.drew = true;
  }
  if (s.curPen && s.curPen.stroke != null) {
    ctx.strokeStyle = s.curPen.stroke;
    ctx.lineWidth = deviceLineWidth(s, s.curPen.width);
    ctx.stroke();
    s.drew = true;
  }
}

/** Fill+stroke an axis-aligned rectangle (EMR_RECTANGLE) given logical corners. */
function fillStrokeRect(s: PlayState, l: number, t: number, r: number, b: number): void {
  const { ctx } = s;
  const c0 = toPx(s, l, t);
  const c1 = toPx(s, r, t);
  const c2 = toPx(s, r, b);
  const c3 = toPx(s, l, b);
  const sink = geometrySink(s);
  const appendPath = reservePathCommands(s, 5);
  if (!s.inPath) ctx.beginPath();
  if (appendPath) {
    sink.moveTo(c0[0], c0[1]);
    sink.lineTo(c1[0], c1[1]);
    sink.lineTo(c2[0], c2[1]);
    sink.lineTo(c3[0], c3[1]);
    sink.closePath();
  }
  if (s.inPath) return; // path bracket: defer fill/stroke
  if (s.curBrush && s.curBrush.fill != null) {
    ctx.fillStyle = s.curBrush.fill;
    ctx.fill(s.fillRule);
    s.drew = true;
  }
  if (s.curPen && s.curPen.stroke != null) {
    ctx.strokeStyle = s.curPen.stroke;
    ctx.lineWidth = deviceLineWidth(s, s.curPen.width);
    ctx.stroke();
    s.drew = true;
  }
}

/** EMR_FILLPATH / STROKEPATH / STROKEANDFILLPATH: consume the held DC path
 *  with the selected brush and/or pen ([MS-EMF] 2.3.10). Without a held path
 *  (none, or a bracket still open) GDI fails and the path stays as it is. */
function paintSelectedPath(s: PlayState, fill: boolean, stroke: boolean): void {
  if (!s.pathHeld) return;
  const paint = !s.pathDiscarded;
  const ops = s.path.buf.ops;
  // Trace before the path is discarded: releasing its buffer may cut it.
  if (paint) tracePath(s.ctx, ops);
  discardPath(s);
  if (!paint) return;
  const { ctx } = s;
  if (fill && s.curBrush?.fill != null) {
    ctx.fillStyle = s.curBrush.fill;
    ctx.fill(s.fillRule);
    s.drew = true;
  }
  if (stroke && s.curPen?.stroke != null) {
    ctx.strokeStyle = s.curPen.stroke;
    ctx.lineWidth = deviceLineWidth(s, s.curPen.width);
    ctx.stroke();
    s.drew = true;
  }
  ctx.beginPath();
}

// ── elliptical arcs, pies, chords and rounded rectangles ([MS-EMF] 2.3.5) ─────
//
// Geometry is built as cubic Bézier segments in LOGICAL space and mapped point
// by point through `toPx`. Every stage of that mapping is affine, so the curves
// stay exact under world transforms, anisotropic window/viewport scaling and
// rotation (a Canvas `ellipse` call would stay axis-aligned).
//
// Drawing direction (Win32 GDI `SetArcDirection` / `SetGraphicsMode`): the
// default direction is counterclockwise. In GM_COMPATIBLE it applies in device
// space, in GM_ADVANCED in logical space; the two agree unless the logical →
// device mapping reflects an axis. The EMF records do not say which mode the
// recording DC used, so a reflected mapping is reported unsupported rather than
// guessed. "Counterclockwise" is visual on a y-down surface, i.e. a DECREASING
// parametric angle measured with y pointing down.

type LPoint = readonly [number, number];
interface ArcGeometry {
  start: LPoint;
  curves: Array<readonly [LPoint, LPoint, LPoint]>;
  end: LPoint;
}

/** Elliptical arc from parametric angle `theta0` over `sweep` radians, as at
 *  most-90° cubic segments (the standard 4/3·tan(Δ/4) handle length). */
function ellipseArc(
  cx: number,
  cy: number,
  rx: number,
  ry: number,
  theta0: number,
  sweep: number,
): ArcGeometry {
  const n = Math.max(1, Math.ceil(Math.abs(sweep) / (Math.PI / 2) - 1e-9));
  const d = sweep / n;
  const k = (4 / 3) * Math.tan(d / 4);
  const at = (a: number): LPoint => [cx + rx * Math.cos(a), cy + ry * Math.sin(a)];
  const curves: Array<readonly [LPoint, LPoint, LPoint]> = [];
  for (let i = 0; i < n; i++) {
    const a0 = theta0 + i * d;
    const a1 = a0 + d;
    const [x0, y0] = at(a0);
    const [x1, y1] = at(a1);
    curves.push([
      [x0 - k * rx * Math.sin(a0), y0 + k * ry * Math.cos(a0)],
      [x1 + k * rx * Math.sin(a1), y1 - k * ry * Math.cos(a1)],
      [x1, y1],
    ]);
  }
  return { start: at(theta0), curves, end: at(theta0 + sweep) };
}

/** Signed sweep from `a0` to `a1` in the current drawing direction; equal
 *  radials give a complete ellipse (Win32 `Arc` remarks). */
function directedSweep(a0: number, a1: number, direction: number): number {
  let sweep = a1 - a0;
  if (direction === AD_CLOCKWISE) {
    while (sweep <= 0) sweep += 2 * Math.PI;
    while (sweep > 2 * Math.PI) sweep -= 2 * Math.PI;
  } else {
    while (sweep >= 0) sweep -= 2 * Math.PI;
    while (sweep < -2 * Math.PI) sweep += 2 * Math.PI;
  }
  return sweep;
}

/** The arc of the ellipse inscribed in `box` between the radials from its
 *  centre to `p0` and `p1` (Win32 `Arc`/`Chord`/`Pie`). Null for an empty box. */
function radialArc(
  box: readonly [number, number, number, number],
  p0: LPoint,
  p1: LPoint,
  direction: number,
): (ArcGeometry & { center: LPoint }) | null {
  const [l, t, r, b] = box;
  const rx = Math.abs(r - l) / 2;
  const ry = Math.abs(b - t) / 2;
  if (rx === 0 || ry === 0) return null;
  const cx = (l + r) / 2;
  const cy = (t + b) / 2;
  // The radial through p meets the ellipse at parametric angle
  // atan2((py−cy)/ry, (px−cx)/rx).
  const a0 = Math.atan2((p0[1] - cy) / ry, (p0[0] - cx) / rx);
  const a1 = Math.atan2((p1[1] - cy) / ry, (p1[0] - cx) / rx);
  return { ...ellipseArc(cx, cy, rx, ry, a0, directedSweep(a0, a1, direction)), center: [cx, cy] };
}

/** True when the logical → target mapping reflects an axis (negative
 *  determinant), where the arc drawing direction depends on the recording
 *  graphics mode. */
function mappingReflects(s: PlayState): boolean {
  const [ox, oy] = toPx(s, 0, 0);
  const [xx, xy] = toPx(s, 1, 0);
  const [yx, yy] = toPx(s, 0, 1);
  return (xx - ox) * (yy - oy) - (xy - oy) * (yx - ox) < 0;
}

type Sink = Pick<CanvasRenderingContext2D, 'moveTo' | 'lineTo' | 'bezierCurveTo' | 'closePath'>;

function emitCurves(s: PlayState, sink: Sink, geometry: ArcGeometry): void {
  for (const [c1, c2, end] of geometry.curves) {
    const p1 = toPx(s, c1[0], c1[1]);
    const p2 = toPx(s, c2[0], c2[1]);
    const pe = toPx(s, end[0], end[1]);
    sink.bezierCurveTo(p1[0], p1[1], p2[0], p2[1], pe[0], pe[1]);
  }
}

/** Paint the figure just built on the context: fill with the brush when
 *  `filled`, then stroke with the pen. */
function paintFigure(s: PlayState, filled: boolean): void {
  const { ctx } = s;
  if (filled && s.curBrush && s.curBrush.fill != null) {
    ctx.fillStyle = s.curBrush.fill;
    ctx.fill(s.fillRule);
    s.drew = true;
  }
  if (s.curPen && s.curPen.stroke != null) {
    ctx.strokeStyle = s.curPen.stroke;
    ctx.lineWidth = deviceLineWidth(s, s.curPen.width);
    ctx.stroke();
    s.drew = true;
  }
}

/** Record a drawing record this playback leaves out. The picture's report
 *  carries it (see {@link EmfRasterResult}); the rest of the picture, including
 *  the open path bracket's other figures, plays exactly as it did before the
 *  record was recognized, so a compatibility caller keeps its previous output
 *  and a strict caller rejects the picture on the report. */
function unsupportedDrawing(s: PlayState, name: string): void {
  s.unsupported.add(name);
}

type ArcKind = 'arc' | 'arcTo' | 'chord' | 'pie';

/** EMR_ARC(45) / EMR_ARCTO(55) / EMR_CHORD(46) / EMR_PIE(47): RECTL rclBox,
 *  POINTL ptlStart, POINTL ptlEnd ([MS-EMF] drawing records; Win32 `Arc`,
 *  `ArcTo`, `Chord`, `Pie`).
 *  Arc is stroked and leaves the current position alone; ArcTo first draws a
 *  line from the current position and moves it to the arc end; Chord closes
 *  the arc with a chord and Pie with two radials, both filled and stroked. */
function drawRadialArc(s: PlayState, c: EmfCursor, kind: ArcKind, name: string): void {
  const box = [c.i32(), c.i32(), c.i32(), c.i32()] as const;
  const p0: LPoint = [c.i32(), c.i32()];
  const p1: LPoint = [c.i32(), c.i32()];
  if (mappingReflects(s)) {
    unsupportedDrawing(s, `${name} (reflected mapping)`);
    return;
  }
  const geometry = radialArc(box, p0, p1, s.arcDirection);
  if (!geometry) return; // an empty bounding box has no curve
  // Inside a path bracket the geometry is appended to the DC path
  // under the bracket's command budget. MS-EMF 2.3.5.2–4 / 2.3.5.15:
  // ARC/ARCTO append one move/line, CHORD also closes, PIE also has a radial.
  const extra = kind === 'pie' ? 3 : kind === 'chord' ? 2 : 1;
  if (!reservePathCommands(s, geometry.curves.length + extra)) return;
  const { ctx } = s;
  const sink = geometrySink(s);
  const start = toPx(s, geometry.start[0], geometry.start[1]);
  if (!s.inPath) ctx.beginPath();
  if (kind === 'arcTo') {
    // In a path bracket a TO record continues the open figure, as the other
    // ...TO records do; outside one it starts at the current position.
    if (!s.inPath) ctx.moveTo(...toPx(s, s.curX, s.curY));
    sink.lineTo(start[0], start[1]);
  } else if (kind === 'pie') {
    sink.moveTo(...toPx(s, geometry.center[0], geometry.center[1]));
    sink.lineTo(start[0], start[1]);
  } else {
    sink.moveTo(start[0], start[1]);
  }
  emitCurves(s, sink, geometry);
  if (kind === 'chord' || kind === 'pie') sink.closePath();
  if (kind === 'arcTo') {
    s.curX = geometry.end[0];
    s.curY = geometry.end[1];
  }
  if (!s.inPath) paintFigure(s, kind === 'chord' || kind === 'pie');
}

/** EMR_ANGLEARC(41): POINTL ptlCenter, u32 nRadius, f32 eStartAngle,
 *  f32 eSweepAngle ([MS-EMF] drawing record). Win32 `AngleArc`: a line from the
 *  current position to the arc start, then a circular arc measured
 *  counterclockwise from the x-axis (independent of the arc direction); the
 *  current position moves to the arc end. A sweep beyond 360° retraces the
 *  circle, which adds no stroked pixels, so it is bounded to one turn. */
function drawAngleArc(s: PlayState, c: EmfCursor): void {
  const cx = c.i32();
  const cy = c.i32();
  const radius = c.u32();
  const startDeg = c.f32();
  const sweepDeg = c.f32();
  if (!Number.isFinite(startDeg) || !Number.isFinite(sweepDeg)) return;
  if (mappingReflects(s)) {
    unsupportedDrawing(s, 'EMR_ANGLEARC (reflected mapping)');
    return;
  }
  if (s.inPath && Math.abs(sweepDeg) > 360) {
    // A retraced circle changes even-odd path fills; not modelled.
    unsupportedDrawing(s, 'EMR_ANGLEARC (multiple sweeps in a path)');
    return;
  }
  const sweep = Math.max(-360, Math.min(360, sweepDeg));
  // Counterclockwise on a y-down surface = decreasing parametric angle.
  const theta0 = (-startDeg * Math.PI) / 180;
  const geometry = ellipseArc(cx, cy, radius, radius, theta0, (-sweep * Math.PI) / 180);
  // Zero sweep appends only the connecting line; no cubic is emitted below.
  if (!reservePathCommands(s, (sweep === 0 ? 0 : geometry.curves.length) + 1)) return;
  const { ctx } = s;
  const sink = geometrySink(s);
  const start = toPx(s, geometry.start[0], geometry.start[1]);
  if (!s.inPath) {
    ctx.beginPath();
    ctx.moveTo(...toPx(s, s.curX, s.curY));
  }
  sink.lineTo(start[0], start[1]);
  if (sweep !== 0) emitCurves(s, sink, geometry);
  s.curX = geometry.end[0];
  s.curY = geometry.end[1];
  if (!s.inPath) paintFigure(s, false);
}

/** EMR_ROUNDRECT(44): RECTL rclBox, SIZEL szlCorner ([MS-EMF] drawing record) — the
 *  corner ellipse's width and height, clamped to the box (Win32 `RoundRect`).
 *  The outline follows the arc direction like `Rectangle`. */
function drawRoundRect(s: PlayState, c: EmfCursor): void {
  const l0 = c.i32();
  const t0 = c.i32();
  const r0 = c.i32();
  const b0 = c.i32();
  const cw = c.i32();
  const ch = c.i32();
  if (mappingReflects(s)) {
    unsupportedDrawing(s, 'EMR_ROUNDRECT (reflected mapping)');
    return;
  }
  const [l, r] = l0 <= r0 ? [l0, r0] : [r0, l0];
  const [t, b] = t0 <= b0 ? [t0, b0] : [b0, t0];
  const rx = Math.min(Math.abs(cw) / 2, (r - l) / 2);
  const ry = Math.min(Math.abs(ch) / 2, (b - t) / 2);
  // Four joining moves/lines and a close; curves only for nonzero corners.
  const curved = rx > 0 && ry > 0;
  if (!reservePathCommands(s, curved ? 9 : 5)) return;
  const { ctx } = s;
  const sink = geometrySink(s);
  if (!s.inPath) ctx.beginPath();
  // Clockwise (increasing angle, y-down) corner order: top-right, bottom-right,
  // bottom-left, top-left; counterclockwise walks the same corners backwards.
  const clockwise = s.arcDirection === AD_CLOCKWISE;
  const corners: Array<[number, number, number]> = [
    [r - rx, t + ry, -Math.PI / 2],
    [r - rx, b - ry, 0],
    [l + rx, b - ry, Math.PI / 2],
    [l + rx, t + ry, Math.PI],
  ];
  const order = clockwise ? corners : [...corners].reverse();
  order.forEach(([cx, cy, a], i) => {
    const arc = clockwise
      ? ellipseArc(cx, cy, rx, ry, a, Math.PI / 2)
      : ellipseArc(cx, cy, rx, ry, a + Math.PI / 2, -Math.PI / 2);
    const start = toPx(s, arc.start[0], arc.start[1]);
    if (i === 0) sink.moveTo(start[0], start[1]);
    else sink.lineTo(start[0], start[1]);
    if (curved) emitCurves(s, sink, arc);
  });
  sink.closePath();
  if (!s.inPath) paintFigure(s, true);
}

/** Intersect (or, with `exclude`, subtract) a logical rectangle from the clip
 *  region: EMR_INTERSECTCLIPRECT(30) / EMR_EXCLUDECLIPRECT(29), RECTL rclClip
 *  ([MS-EMF] clipping records). Scoped by the enclosing SAVEDC/RESTOREDC. */
function clipRect(s: PlayState, c: EmfCursor, exclude: boolean): void {
  const l = c.i32();
  const t = c.i32();
  const r = c.i32();
  const b = c.i32();
  const corners = [toPx(s, l, t), toPx(s, r, t), toPx(s, r, b), toPx(s, l, b)];
  clipWith(s, exclude ? 'evenodd' : 'nonzero', exclude ? 10 : 5, (sink) => {
    if (exclude) outerFrame(sink);
    sink.moveTo(...corners[0]);
    for (const corner of corners.slice(1)) sink.lineTo(...corner);
    sink.closePath();
  });
}

/**
 * Intersect the clip with the region `build` traces. A clipping record acts
 * on the device context's clip region at once and never on the path
 * ([MS-EMF] 2.3.2 clipping records; the path bracket of 2.3.10 collects only
 * drawing records), so a clip change inside an open BEGINPATH … ENDPATH
 * bracket must leave the bracket's figures intact for the FILLPATH,
 * STROKEPATH or SELECTCLIPPATH that closes it, and applies to that later
 * painting. The same holds after ENDPATH: the closed path stays selected in
 * the device context until one of those records (or ABORTPATH) consumes it.
 * The DC path lives in its own EmfPath, so the region is simply traced on the
 * Canvas current path and clipped.
 */
function clipWith(
  s: PlayState,
  rule: CanvasFillRule,
  commands: number,
  build: (ctx: AnyCtx) => void,
): void {
  const length = (s.clip?.length ?? 0) + 1;
  if (length > MAX_EMF_CLIP_REGIONS) {
    throw new OoxmlDecodedImageLimitError('metafile-record-polygons', MAX_EMF_CLIP_REGIONS, length);
  }
  // beginPath and clip count with the outline, so even an empty one costs.
  const region: ClipRegion = { build, rule, dx: 0, dy: 0, cost: commands + 2 };
  chargeClipWork(s, region.cost);
  s.clip = { region, prev: s.clip, length };
  applyClip(s.ctx, region);
}

/** One region of the clip intersection: a traced outline, its winding rule,
 *  the device offset accumulated by EMR_OFFSETCLIPRGN, and the Canvas
 *  commands one trace of it issues. */
interface ClipRegion {
  build: (ctx: AnyCtx) => void;
  rule: CanvasFillRule;
  dx: number;
  dy: number;
  cost: number;
}

/** The clip intersection as a persistent list, newest region first (null =
 *  the default, unclipped region). Appending and SAVEDC snapshots share the
 *  tail; equal lists are the same node. */
type ClipList = { readonly region: ClipRegion; readonly prev: ClipList; readonly length: number } | null;

/** Charge `commands` of clip replay work before it is done. */
function chargeClipWork(s: PlayState, commands: number): void {
  const next = s.clipWork + commands;
  if (!Number.isSafeInteger(next) || next > s.maxClipCommands) {
    throw new OoxmlDecodedImageLimitError(
      'metafile-path-commands', s.maxClipCommands,
      Number.isSafeInteger(next) ? next : Number.MAX_SAFE_INTEGER,
    );
  }
  s.clipWork = next;
}

/** The regions of `clip`, oldest first, after charging one trace of each. */
function chargedClipRegions(s: PlayState, clip: ClipList): ClipRegion[] {
  let cost = 0;
  for (let node = clip; node; node = node.prev) cost += node.region.cost;
  chargeClipWork(s, cost);
  const regions: ClipRegion[] = new Array(clip?.length ?? 0);
  for (let node = clip; node; node = node.prev) regions[node.length - 1] = node.region;
  return regions;
}

function applyClip(ctx: AnyCtx, region: ClipRegion): void {
  ctx.beginPath();
  if (region.dx || region.dy) {
    // Path points take the transform current when they are added, so the
    // offset applies to the outline only.
    ctx.translate(region.dx, region.dy);
    region.build(ctx);
    ctx.translate(-region.dx, -region.dy);
  } else {
    region.build(ctx);
  }
  try {
    ctx.clip(region.rule);
  } catch {
    /* a ctx without clip() (some mocks): leave unclipped */
  }
}

/** Replace the clip region and rebuild the canvas clip from the playback's
 *  base save (no-op when the region is unchanged). */
function setClip(s: PlayState, clip: ClipList): void {
  if (clip === s.clip) return;
  // Charge the whole rebuild before touching the canvas.
  replaceClip(s, clip, chargedClipRegions(s, clip));
}

/** Rebuild the canvas clip as `regions` (already charged), oldest first. */
function replaceClip(s: PlayState, clip: ClipList, regions: readonly ClipRegion[]): void {
  s.clip = clip;
  s.ctx.restore();
  s.ctx.save();
  for (const region of regions) applyClip(s.ctx, region);
}

/** EMR_EXTSELECTCLIPRGN(75): u32 RgnDataSize, u32 RegionMode, RegionData
 *  ([MS-EMF] clipping record); region rectangles are in device units. RGN_COPY with no
 *  data restores the default clip; AND, COPY and DIFF with rectangle data are
 *  applied; OR and XOR are reported unsupported. */
function extSelectClipRgn(s: PlayState, c: EmfCursor): void {
  const size = c.u32();
  const mode = c.u32();
  const name = 'EMR_EXTSELECTCLIPRGN';
  if (mode === RGN_COPY && size === 0) {
    setClip(s, null);
    return;
  }
  // RegionDataHeader: dwSize (32), iType (1), nCount,
  // nRgnSize, rclBounds; then nCount RECTL.
  if (size < 32 || c.remaining < size) throw new RangeError('Truncated EMF region');
  c.u32();
  c.u32();
  const count = c.u32();
  c.u32();
  c.skip(16);
  if (count > Math.floor((size - 32) / 16)) throw new RangeError('Invalid EMF region');
  // MS-EMF 2.2.24 / 2.3.2.2: Count rectangles must fit RgnDataSize.
  // The ceiling is library policy, applied only after those bytes are proven
  // present, before allocation or any clip/mode fallback can hide a crossing.
  if (count > MAX_EMF_REGION_RECTANGLES) {
    throw new OoxmlDecodedImageLimitError('metafile-record-rectangles', MAX_EMF_REGION_RECTANGLES, count);
  }
  if (mode !== RGN_AND && mode !== RGN_COPY && mode !== RGN_DIFF) {
    s.unsupported.add(`${name} (mode ${mode})`);
    return;
  }
  if (mode === RGN_COPY) setClip(s, null);
  const dev = (x: number, y: number): [number, number] => [
    ((x - s.left) * s.W) / s.boundsW,
    ((y - s.top) * s.H) / s.boundsH,
  ];
  const rects: Array<[number, number, number, number]> = [];
  for (let i = 0; i < count; i++) rects.push([c.i32(), c.i32(), c.i32(), c.i32()]);
  const rect = (sink: Sink, [l, t, r, b]: [number, number, number, number]) => {
    sink.moveTo(...dev(l, t));
    sink.lineTo(...dev(r, t));
    sink.lineTo(...dev(r, b));
    sink.lineTo(...dev(l, b));
    sink.closePath();
  };
  if (mode === RGN_DIFF) {
    // Subtract each rectangle on its own, so overlapping rectangles stay exact.
    for (const r of rects) {
      clipWith(s, 'evenodd', 10, (sink) => {
        outerFrame(sink);
        rect(sink, r);
      });
    }
    return;
  }
  // Same-orientation rectangles under non-zero winding form their union.
  clipWith(s, 'nonzero', rects.length * 5, (sink) => {
    for (const r of rects) rect(sink, r);
  });
}

/** A frame far outside any target raster; with a rectangle under even-odd
 *  winding it leaves everything except that rectangle. */
function outerFrame(ctx: Sink): void {
  ctx.moveTo(-1e7, -1e7);
  ctx.lineTo(1e7, -1e7);
  ctx.lineTo(1e7, 1e7);
  ctx.lineTo(-1e7, 1e7);
  ctx.closePath();
}

// ── object creators ──────────────────────────────────────────────────────────

/** EMR_CREATEPEN(38): u32 ihObject + LOGPEN{u32 style, POINTL width, COLORREF}. */
function readCreatePen(c: EmfCursor): [number, Pen] {
  const ih = c.u32();
  const style = c.u32();
  const widthX = c.i32();
  c.i32(); // POINTL.y (unused)
  const color = c.u32();
  const stroke = (style & 0xff) === 5 ? null : colorRefToCss(color); // PS_NULL=5
  return [ih, { kind: 'pen', stroke, width: Math.abs(widthX) }];
}

/** EMR_EXTCREATEPEN(95): u32 ihObject, 4×u32 offsets, then ELP {u32 style,
 *  u32 width, u32 brushStyle, COLORREF color, ...}. */
function readExtCreatePen(c: EmfCursor): [number, Pen] {
  const ih = c.u32();
  c.skip(16); // offBmi, cbBmi, offBits, cbBits
  const style = c.u32();
  const width = c.u32();
  c.u32(); // brushStyle
  const color = c.u32();
  const stroke = (style & 0xff) === 5 ? null : colorRefToCss(color); // PS_NULL=5
  return [ih, { kind: 'pen', stroke, width: Math.abs(width) }];
}

/** EMR_CREATEBRUSHINDIRECT(39): u32 ihObject + LOGBRUSH{u32 style, COLORREF,
 *  u32 hatch}. */
function readCreateBrush(c: EmfCursor): [number, Brush] {
  const ih = c.u32();
  const style = c.u32();
  const color = c.u32();
  c.u32(); // hatch (HATCHED → solid)
  const fill = style === 1 ? null : colorRefToCss(color); // BS_NULL=1
  return [ih, { kind: 'brush', fill }];
}

function decodeRecordDib(
  c: EmfCursor, dv: DataView, recStart: number,
  offBmi: number, cbBmi: number, offBits: number, cbBits: number,
): DecodedDib | null {
  // MS-EMF 2.3.1 / 2.3.7 bitmap offsets address data after the fixed fields,
  // inside this record. Reject invalid ranges before the shared decoder can
  // interpret header fields as a bitmap or classify a resource crossing.
  const headerSize = c.pos - recStart;
  if (offBmi < headerSize || offBits < headerSize) return null;
  return decodeDib(dv, recStart + offBmi, cbBmi, recStart + offBits, cbBits);
}

/**
 * EMR_CREATEMONOBRUSH(93) / EMR_CREATEDIBPATTERNBRUSHPT(94): u32 ihObject,
 * u32 iUsage, u32 offBmi, u32 cbBmi, u32 offBits, u32 cbBits, then a DIB.
 *
 * APPROXIMATION: DIB pattern brush ([MS-EMF] 2.3.7) rendered as its average
 * solid color pending true pattern-brush support. If DIB decode fails, fall
 * back to mid-gray so bars still show.
 */
function readDibPatternBrush(c: EmfCursor, dv: DataView, recStart: number): [number, Brush] {
  const ih = c.u32();
  c.u32(); // iUsage
  const offBmi = c.u32();
  const cbBmi = c.u32();
  const offBits = c.u32();
  const cbBits = c.u32();
  let fill = '#808080';
  try {
    const dib = decodeRecordDib(c, dv, recStart, offBmi, cbBmi, offBits, cbBits);
    if (dib) fill = dibAverageColor(dib);
  } catch (error) {
    if (isOoxmlDecodedImageLimitError(error)) throw error;
    /* keep mid-gray fallback */
  }
  return [ih, { kind: 'brush', fill }];
}

/** EMR_EXTCREATEFONTINDIRECTW(82): u32 ihObject + LOGFONT (lfHeight,…,lfFaceName
 *  UTF-16 at LOGFONT offset 28). */
function readCreateFont(c: EmfCursor, dv: DataView, recStart: number): [number, Font] {
  // The handle and complete LOGFONTW (92 bytes) belong to this record. A short
  // record cannot borrow charset/face fields from the next drawing operation.
  if (c.remaining < 96) throw new RangeError('Truncated EMF LOGFONTW');
  const ih = c.u32();
  const lfBase = recStart + 12; // ihObject (4) after the 8-byte record header
  const lfHeight = dv.getInt32(lfBase, true);
  // lfWidth(4), lfEscapement(8), lfOrientation(12) — escapement drives rotated
  // axis labels (e.g. a vertical "Dx [mm]" at 900 = 90° CCW).
  const lfEscapement = dv.getInt32(lfBase + 8, true);
  const lfWeight = dv.getInt32(lfBase + 16, true);
  const lfItalic = dv.getUint8(lfBase + 20);
  const charset = dv.getUint8(lfBase + 23);
  const pitchAndFamily = dv.getUint8(lfBase + 27);
  // lfFaceName: UTF-16, up to 32 code units, at LOGFONT offset 28.
  let face = '';
  for (let i = 0; i < 32; i++) {
    const o = lfBase + 28 + i * 2;
    if (o + 2 > dv.byteLength) break;
    const cu = dv.getUint16(o, true);
    if (cu === 0) break;
    face += String.fromCharCode(cu);
  }
  return [
    ih,
    {
      kind: 'font',
      charset,
      pitchAndFamily,
      height: Math.abs(lfHeight),
      weight: lfWeight,
      italic: lfItalic !== 0,
      face,
      escapement: lfEscapement,
    },
  ];
}

// ── text — EMR_EXTTEXTOUTW(84) ([MS-EMF] 2.3.5.8) ────────────────────────────

// ExtTextOutOptions ([MS-EMF] 2.1.11).
const ETO_CLIPPED = 0x0004;
const ETO_GLYPH_INDEX = 0x0010;
const ETO_RTLREADING = 0x0080;
const ETO_PDY = 0x2000;
const TA_RTLREADING = 0x0100; // SETTEXTALIGN (MS-WMF 2.1.2.3)
// GraphicsMode ([MS-EMF] 2.1.16).
const GM_ADVANCED = 2;
// Largest stretch or squeeze that fitting a record to its Dx extent applies
// (see drawText).
const FIT_LIMIT = 4;
// A character that draws as one glyph of its own beside any other such
// character: no script that joins, reorders or runs right to left, and no
// mark, control, emoji modifier or flag letter that shapes a neighbour.
const PLACED_ALONE = /^(?![\p{M}\p{Cf}\p{Cc}\p{Emoji_Modifier}\p{Regional_Indicator}])[\p{Script=Latin}\p{Script=Greek}\p{Script=Cyrillic}\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Bopomofo}\uac00-\ud7a3\p{Script=Common}\p{Co}]$/u;

const FACE_PROBE_TEXT = 'Waggling MILLIONS of quick jays, 0123456789';
const FACE_PROBE_PX = 100;

/** Whether this host draws Latin text with a face of `families` itself: the
 * text then measures the same in front of two different generic families. Where
 * the two generics are one face, the text has to measure unlike it. */
function facePresent(s: PlayState, styleWeight: string, families: string): boolean {
  const key = `${styleWeight}${families}`;
  let present = s.facesPresent.get(key);
  if (present === undefined) {
    const { ctx } = s;
    const painted = ctx.font;
    try {
      const width = (list: string) => {
        ctx.font = `${styleWeight}${FACE_PROBE_PX}px ${list}`;
        return ctx.measureText(FACE_PROBE_TEXT).width;
      };
      const own = width(`${families}, serif`);
      present = own === width(`${families}, monospace`) && (own !== width('serif') || own !== width('monospace'));
    } catch {
      present = false; // a context that cannot measure
    }
    ctx.font = painted;
    s.facesPresent.set(key, present);
  }
  return present;
}

/** A logical (world) vector → target px: the linear part of {@link toPx}. */
function toPxVector(s: PlayState, vx: number, vy: number): [number, number] {
  const px = (s.wt.m11 * vx + s.wt.m21 * vy) * pageScaleX(s);
  const py = (s.wt.m12 * vx + s.wt.m22 * vy) * pageScaleY(s);
  return [(px * s.W) / s.boundsW, (py * s.H) / s.boundsH];
}

function drawText(s: PlayState, c: EmfCursor, dv: DataView, recStart: number): void {
  const recEnd = c.pos + c.remaining;
  if (c.remaining < 48) throw new RangeError('Truncated EMF text record');
  c.skip(16); // RECTL rclBounds (record offset 8..24)
  const graphicsMode = c.u32(); // iGraphicsMode (GM_ADVANCED = 2)
  c.f32(); // exScale
  c.f32(); // eyScale
  // EMRTEXT at record offset 36:
  const refX = c.i32();
  const refY = c.i32();
  const nChars = c.u32();
  const offString = c.u32(); // BYTE offset from RECORD START to UTF-16 string
  const options = c.u32(); // fOptions
  // MS-EMF 2.2.5 / 2.1.11: ETO_NO_RECT omits the optional 16-byte rectangle,
  // moving offDx and the minimum string offset earlier in the record.
  const headerSize = options & 0x100 ? 60 : 76;
  if (recStart + headerSize > recEnd) throw new RangeError('Truncated EMF text header');
  if (nChars === 0) return;
  // MS-EMF 2.2.5 offsets address data inside the containing record. Do not
  // normalize a truncated string using unrelated bytes from following records.
  if (offString < headerSize || recStart + offString + nChars * 2 > recEnd) {
    throw new RangeError('Truncated EMF text string');
  }
  // MS-EMF 2.2.5 / 2.3.5.8 defines UTF-16LE units, not a 64K format
  // maximum. Only a complete string proves this library work-limit crossing;
  // malformed offsets and truncated strings retain content fallback above.
  if (nChars > MAX_EMF_TEXT_UNITS) {
    throw new OoxmlDecodedImageLimitError('metafile-record-text-units', MAX_EMF_TEXT_UNITS, nChars);
  }
  // Read nChars UTF-16LE code units at recStart + offString.
  let str = '';
  for (let i = 0; i < nChars; i++) {
    const o = recStart + offString + i * 2;
    if (o + 2 > dv.byteLength) break;
    str += String.fromCharCode(dv.getUint16(o, true));
  }
  if (str.length === 0) return;
  // MS-EMF 2.2.5 offDx (the last EMRTEXT field): nChars character advances
  // in logical units, or with ETO_PDY nChars (x, y) pairs. MS-EMF calls the
  // values unsigned, but the recording API takes `const INT *lpDx`
  // (ExtTextOutW) and MS-WMF defines its Dx signed: they are read signed,
  // as GDI plays them back. Like the string, the array must lie inside this
  // record (its 32-bit alignment is not required for reading) and apart
  // from the string. offDx 0 means none.
  // GDI places character i at the sum of the advances before it, so the
  // last character's own advance (and its Dy) only moves the current
  // position: what the record paints spans the advances up to the last
  // character plus that character itself. Only that leading sum is used (see
  // the fit below).
  const offDx = dv.getUint32(recStart + headerSize - 4, true);
  // The string as stored: Dx index i belongs to its UTF-16 unit i.
  const authored = str;
  let advances: Int32Array | null = null;
  let offsets: Int32Array | null = null;
  // Glyph indices name glyphs of the recording font program, which playback
  // does not have, but for a bitmap or vector face Windows treats the values
  // as characters, and this player cannot tell the face's technology: such
  // a record plays back whole as stored and unfitted, its Dx unread, as it
  // did before Dx was read.
  if (offDx !== 0 && !(options & ETO_GLYPH_INDEX)) {
    const pdy = (options & ETO_PDY) !== 0;
    const entries = nChars * (pdy ? 2 : 1);
    // The string itself was validated above and is independent of the
    // advances: an array outside the record or over the string is not read,
    // and the text plays at its natural layout, as it did before Dx was read.
    if (offDx >= headerSize && recStart + offDx + entries * 4 <= recEnd
      && !(offDx < offString + nChars * 2 && offString < offDx + entries * 4)) {
      advances = new Int32Array(nChars);
      if (pdy) offsets = new Int32Array(nChars);
      for (let i = 0; i < nChars; i++) {
        const at = recStart + offDx + i * (pdy ? 8 : 4);
        advances[i] = dv.getInt32(at, true);
        if (offsets) offsets[i] = dv.getInt32(at + 4, true);
      }
    }
  }

  const font = s.curFont;
  let symbolConverted = false;
  let symbolAdvances = false;
  // Symbol text this player could not resolve plays as stored, unfitted.
  let symbolUnresolved = false;
  // What each authored character (code point) draws as: itself, or its
  // conversion below (which may add a variation selector).
  let pieces = Array.from(str);
  if (font?.charset === 2 && /[\uf000-\uf0ff]/.test(str)) {
    // MS-EMF 2.3.5.8 carries UTF-16. Windows symbol-font cmap entries occupy
    // F000..F0FF (OpenType cmap, Windows encoding 0): only those private
    // entries are symbol codes, never ordinary Unicode text under an ANSI
    // font. This player draws a record in one Canvas call, so the record
    // takes one disposition: the authored face draws it as stored when that
    // face draws every one of its codes on this host (an installed or served
    // symbol face keeps its own glyphs); otherwise each code converts through
    // the repertoire of the face, or of the font mapper's substitute for a
    // face without a published one (metafileSymbolRepertoireFace), as for
    // every other symbol text. A code neither drawn nor mapped keeps the
    // record as stored with an explicit incompleteness report, enabling
    // strict callers to refuse.
    if (options !== 0) {
      unsupportedDrawing(s, 'EMR_EXTTEXTOUTW (unsupported symbol encoding)');
      symbolUnresolved = true;
    } else {
      // Symbol text with advances has always been reported: this player
      // cannot place each symbol at its advance. The report stands unless
      // the fit below honours the record's extent.
      symbolAdvances = nChars > 1 && offDx !== 0;
      const styleWeight = `${font.italic ? 'italic ' : ''}${font.weight >= 700 ? 'bold ' : ''}`;
      const drawn = symbolCodeCoverage(s.ctx, font.face, styleWeight, s.fontFamilies);
      const symbolCode = (char: string): number | null => {
        const code = char.charCodeAt(0) - 0xf000;
        return code >= 0 && code <= 0xff ? code : null;
      };
      let allDrawn = true;
      for (let i = 0; i < str.length && allDrawn; i++) {
        const code = symbolCode(str[i]!);
        allDrawn = code === null || drawn(code);
      }
      if (!allDrawn) {
        let gap = false;
        // A face that draws some of the codes is on this host: no substitute.
        const present = pieces.some((char) => { const code = symbolCode(char); return code !== null && drawn(code); });
        const repertoire = present ? font.face : metafileSymbolRepertoireFace(font.face, font.pitchAndFamily);
        const converted = pieces.map((char) => {
          const code = symbolCode(char);
          const mapped = code === null ? char : metafileSymbolCodeToUnicode(code, repertoire);
          if (mapped === undefined) gap = true;
          return mapped ?? char;
        });
        if (gap) {
          unsupportedDrawing(s, 'EMR_EXTTEXTOUTW (unsupported symbol encoding)');
          symbolUnresolved = true;
        }
        else { pieces = converted; str = converted.join(''); symbolConverted = true; }
      }
    }
  }
  // Font height is in logical units: world→page (worldScaleY), page→device
  // (|pageScaleY|, 1 under MM_TEXT), then device→target (deviceScaleY).
  const px =
    Math.abs(font?.height ?? 0) *
    worldScaleY(s) *
    Math.abs(pageScaleY(s)) *
    deviceScaleY(s);
  if (!Number.isFinite(px) || px < 1) {
    if (symbolAdvances) unsupportedDrawing(s, 'EMR_EXTTEXTOUTW (symbol character advances)');
    return;
  }

  const { ctx } = s;
  const [dx, dy] = toPx(s, refX, refY);
  ctx.fillStyle = s.textColor;
  const weight = font && font.weight >= 700 ? 'bold ' : '';
  const italic = font?.italic ? 'italic ' : '';
  // A face without font data paints in the generic of the authored family class
  // (LOGFONT PitchAndFamily) and not in the default font of the browser. So does
  // converted symbol text, which has left the face's private encoding.
  const generic = cssGenericFamily(genericClassFromPitchFamily(font?.pitchAndFamily));
  const ownFamilies = symbolConverted || !font?.face ? null
    : scopeServedFontFamilies(quoteCssFontFamily(font.face), s.fontFamilies);
  ctx.font = `${italic}${weight}${px}px ${ownFamilies ? `${ownFamilies}, ${generic}` : generic}`;

  // SETTEXTALIGN: low 2 bits horizontal. TA_LEFT(0), TA_RIGHT(2), TA_CENTER(6).
  const horiz = s.textAlign & 0x6;
  ctx.textAlign = horiz === 0x2 ? 'right' : horiz === 0x6 ? 'center' : 'left';
  // TA_BASELINE(0x18) → alphabetic; else top.
  ctx.textBaseline = (s.textAlign & 0x18) === 0x18 ? 'alphabetic' : 'top';
  // bkMode TRANSPARENT(1): never paint a background box (always the case here).
  // lfEscapement rotates the text about the reference point (tenths of a degree,
  // counterclockwise from the device x-axis). Canvas angles are clockwise on a
  // y-down surface, so negate. Used for vertical axis labels (e.g. 900 = 90°).
  const escTenths = font?.escapement ?? 0;
  const theta = (escTenths / 10) * (Math.PI / 180);
  // Dx advances (MS-EMF 2.2.5) place each glyph in GDI, and the glyphs keep
  // their shape (Word for Windows PDF of docx-151 B and C). Text whose
  // characters each draw as one glyph of their own, left to right, is placed
  // that way (`placed` below) where the host has the face. The glyphs of
  // another face are wider or narrower than those advances, so that letters
  // would collide or stand apart: such text is fitted. Canvas shapes other text itself (joining,
  // conjuncts, marks, bidi) and offers no way to set the advance of the
  // glyphs it produced, so placing glyphs one by one breaks the shaping it
  // does. There the authored extent is honoured instead:
  // the record is drawn as one string, as without Dx, and scaled along its
  // baseline about the reference point so its extent is the Dx sum (TA_LEFT,
  // TA_RIGHT and TA_CENTER keep their anchor). Per-glyph positions within
  // the record are an accepted web-platform limit. The sum maps to px as
  // GDI maps an advance (Wine win32u font.c NtGdiExtTextOutW): the logical
  // vector along the escapement baseline through the world → page → device
  // → target transform; its length is the same in GM_COMPATIBLE, which only
  // flips the vector's axes back. Only the linear part of the transform maps
  // a vector (translations would cancel in floating point). This player
  // draws the unmirrored, unsheared frame at the device escapement, so a
  // mapped baseline that leaves that frame (a GM_ADVANCED reflection, shear
  // or rotation; an escaped baseline under unequal axis scales) cannot carry
  // the extent. A scale past FIT_LIMIT either way is not a face metric
  // difference but spacing (tracking, a large advance) that a uniform
  // stretch cannot represent: stretched or squeezed that far, the glyphs
  // leave the picture or collapse. Those cases, a Dy (ETO_PDY) moving
  // glyphs off the baseline, a negative advance moving one back and an
  // extent ≤ 0 leave the record at its natural layout. A single character
  // has no advance that places another, and a string with no width paints
  // nothing a fit could change: both play as without Dx. Every fallback
  // draws what playback drew before Dx was read, so none is reported: the
  // record's content is all drawn, only its spacing is approximate.
  let fit = 1;
  // The start of each piece along the baseline from the reference point, in px.
  let placed: number[] | null = null;
  const placeable = advances !== null && pieces.length > 1 && ownFamilies !== null
    && !(options & ETO_RTLREADING) && !(s.textAlign & TA_RTLREADING)
    && pieces.every((piece) => PLACED_ALONE.test(piece)) && facePresent(s, `${italic}${weight}`, ownFamilies);
  // A non-finite reference point paints nothing, as without Dx (Canvas
  // would drop a non-finite translate and draw at the origin instead).
  // The last character is the last authored code point (a surrogate pair is
  // one character) past any trailing white space and default-ignorable code
  // points (spaces, bidi marks, joiners paint nothing, so their advances
  // place nothing visible; a visible format character such as U+06DD and
  // U+1680 OGHAM SPACE MARK, the one space with a glyph, count), judged by
  // what it draws as. The fit spans the string through
  // that character and the ignorable code points right after it (a
  // variation selector, a joiner: they shape it).
  let lastIndex = advances ? pieces.length - 1 : -1;
  while (lastIndex > 0 && /^(?:(?!\u1680)[\p{Default_Ignorable_Code_Point}\p{White_Space}])*$/u.test(pieces[lastIndex]!)) lastIndex--;
  // ETO_CLIPPED (MS-EMF 2.1.11) clips the text to the EMRTEXT rectangle,
  // which this player does not apply (its reference point handling for
  // TA_BOTTOM and TA_UPDATECP is approximate, so an applied clip could hide
  // the whole run): a clipped record is left unfitted, so it never paints
  // past what it painted before Dx was read.
  if (advances && lastIndex > 0 && !(options & ETO_CLIPPED) && !symbolUnresolved
    && Number.isFinite(dx) && Number.isFinite(dy)) {
    const ux = Math.cos(theta);
    const uy = -Math.sin(theta);
    const flipX = graphicsMode !== GM_ADVANCED && toPxVector(s, 1, 0)[0] < 0;
    const flipY = graphicsMode !== GM_ADVANCED && toPxVector(s, 0, 1)[1] < 0;
    // GM_COMPATIBLE reverses the escapement when exactly one axis is
    // reflected, maps the advance, then flips the reflected axes back (Wine
    // win32u font.c NtGdiExtTextOutW): compare that baseline with the drawn one.
    let [vx, vy] = toPxVector(s, ux, flipX !== flipY ? -uy : uy);
    const length = Math.hypot(vx, vy);
    if (flipX) vx = -vx;
    if (flipY) vy = -vy;
    // The drawn frame is the device escapement; an unequal axis scale (or a
    // transform) turning the mapped baseline off it cannot carry the extent.
    let frameKept = vx * ux + vy * uy > 0 && Math.abs(vx * uy - vy * ux) <= length * 1e-9;
    if (frameKept && graphicsMode === GM_ADVANCED) {
      // GM_ADVANCED also carries the glyphs' ascent direction through the
      // world transform: one it reflects or shears leaves the upright frame
      // this player draws (and the clip below) as well.
      const [wx, wy] = toPxVector(s, -uy, ux);
      const across = Math.hypot(wx, wy);
      frameKept = wx * -uy + wy * ux > 0 && Math.abs(wx * ux + wy * uy) <= across * 1e-9;
    }
    if (placeable) {
      const characters = Array.from(authored);
      const starts: number[] = [];
      let pen = 0;
      let unit = 0;
      let ordered = true;
      characters.forEach((character, index) => {
        starts.push(pen * length);
        for (let k = 0; k < character.length; k++, unit++) {
          pen += advances[unit]!;
          if (index < lastIndex && (advances[unit]! < 0 || (offsets && offsets[unit] !== 0))) ordered = false;
        }
      });
      if (ordered && frameKept && starts[lastIndex]! > 0) {
        // TA_RIGHT and TA_CENTER align the sum of all advances, as GDI does.
        const before = horiz === 0x2 ? pen * length : horiz === 0x6 ? (pen * length) / 2 : 0;
        placed = starts.map((start) => start - before);
      }
    }
    let paintedEnd = lastIndex + 1;
    while (paintedEnd < pieces.length && /^\p{Default_Ignorable_Code_Point}*$/u.test(pieces[paintedEnd]!)) paintedEnd++;
    // Measuring is optional: a context that cannot measure leaves the record
    // as without Dx.
    let painted = 0;
    let before = 0;
    if (!placeable) try {
      painted = ctx.measureText(pieces.slice(0, paintedEnd).join('')).width;
      if (painted > 0) before = ctx.measureText(pieces.slice(0, lastIndex).join('')).width;
    } catch {
      painted = 0;
    }
    if (painted > 0) {
      const lastStart = Array.from(authored).slice(0, lastIndex).join('').length;
      let lead = 0;
      // A glyph moved off the baseline (ETO_PDY) or back along it (a
      // negative advance) leaves the last character's end short of the
      // painted extent.
      let unordered = false;
      for (let i = 0; i < lastStart; i++) {
        lead += advances[i]!;
        if (advances[i]! < 0 || (offsets && offsets[i] !== 0)) unordered = true;
      }
      const lastWidth = painted - before;
      const extent = lead * length + lastWidth;
      fit = extent / painted;
      if (unordered || !frameKept || !(extent > 0 && fit >= 1 / FIT_LIMIT && fit <= FIT_LIMIT)) {
        fit = 1;
      }
    }
  }
  const draw = (scale: number): void => {
    if (escTenths !== 0 || scale !== 1) {
      ctx.save();
      try {
        ctx.translate(dx, dy);
        if (escTenths !== 0) ctx.rotate(-theta);
        if (scale !== 1) ctx.scale(scale, 1);
        ctx.fillText(str, 0, 0);
      } finally {
        ctx.restore(); // always unwind the save, even if fillText throws
      }
    } else {
      ctx.fillText(str, dx, dy);
    }
    s.drew = true;
  };
  const drawPlaced = (starts: readonly number[]): void => {
    ctx.save();
    try {
      ctx.textAlign = 'left';
      ctx.translate(dx, dy);
      if (escTenths !== 0) ctx.rotate(-theta);
      pieces.forEach((piece, index) => { if (piece.trim() !== '') ctx.fillText(piece, starts[index]!, 0); });
    } finally {
      ctx.restore();
    }
    s.drew = true;
  };
  let fitted = false;
  try {
    if (placed) drawPlaced(placed);
    else draw(fit);
    fitted = placed !== null || fit !== 1;
  } catch {
    // Some ctx mocks lack fillText; a missing fillText must not abort the
    // render. A fitted draw that fails falls back to the natural one.
    if (placed || fit !== 1) {
      try { draw(1); } catch { /* as above */ }
    }
  }
  if (symbolAdvances && !fitted) unsupportedDrawing(s, 'EMR_EXTTEXTOUTW (symbol character advances)');
}

// ── bitmaps — EMR_BITBLT(76) / EMR_STRETCHDIBITS(81) ([MS-EMF] 2.3.1) ─────────

/** Decode a DIB and blit it into the dest rect (logical corners mapped via
 *  toPx). Skips gracefully on unsupported DIBs or missing OffscreenCanvas. */
function blitDib(
  s: PlayState,
  c: EmfCursor,
  dv: DataView,
  recStart: number,
  offBmi: number,
  cbBmi: number,
  offBits: number,
  cbBits: number,
  destL: number,
  destT: number,
  destR: number,
  destB: number,
): void {
  if (cbBmi === 0 || cbBits === 0) return; // no source bitmap (see doBitBlt)
  const dib = decodeRecordDib(c, dv, recStart, offBmi, cbBmi, offBits, cbBits);
  if (!dib) {
    s.unsupported.add('EMF bitmap (DIB encoding)');
    return;
  }
  const [x0, y0] = toPx(s, destL, destT);
  const [x1, y1] = toPx(s, destR, destB);
  if (blitDibToCtx(s.ctx, dib, x0, y0, x1, y1)) s.drew = true;
}

/** EMR_BITBLT(76) ([MS-EMF] 2.3.1.2). */
function doBitBlt(s: PlayState, c: EmfCursor, dv: DataView, recStart: number): void {
  c.skip(16); // RECTL rclBounds
  const xDest = c.i32();
  const yDest = c.i32();
  const cxDest = c.i32();
  const cyDest = c.i32();
  const rop = c.u32(); // bitBltRasterOp
  c.i32(); // xSrc
  c.i32(); // ySrc
  c.skip(24); // XFORM xformSrc (6×f32)
  c.u32(); // bkColorSrc
  c.u32(); // usageSrc
  const offBmi = c.u32();
  const cbBmi = c.u32();
  const offBits = c.u32();
  const cbBits = c.u32();
  if (cbBmi === 0 || cbBits === 0) {
    // No source bitmap: the ternary raster operation paints the destination
    // from the brush alone. PATCOPY copies the brush; BLACKNESS/WHITENESS fill
    // with physical-palette black/white (Win32 BitBlt / PatBlt); the D
    // operation (0x00AA0029) leaves the destination unchanged.
    if (rop === 0x00aa0029) return;
    const fill =
      rop === 0x00f00021 ? s.curBrush?.fill ?? null
        : rop === 0x00000042 ? '#000000'
          : rop === 0x00ff0062 ? '#ffffff'
            : undefined;
    if (fill === undefined) {
      s.unsupported.add(`EMR_BITBLT (raster operation 0x${rop.toString(16)})`);
      return;
    }
    if (fill === null) return; // a hollow brush paints nothing
    const corners = [
      toPx(s, xDest, yDest),
      toPx(s, xDest + cxDest, yDest),
      toPx(s, xDest + cxDest, yDest + cyDest),
      toPx(s, xDest, yDest + cyDest),
    ];
    s.ctx.beginPath();
    s.ctx.moveTo(...corners[0]);
    for (const corner of corners.slice(1)) s.ctx.lineTo(...corner);
    s.ctx.closePath();
    s.ctx.fillStyle = fill;
    s.ctx.fill('nonzero');
    s.drew = true;
    return;
  }
  blitDib(
    s, c, dv, recStart, offBmi, cbBmi, offBits, cbBits,
    xDest, yDest, xDest + cxDest, yDest + cyDest,
  );
}

/** EMR_STRETCHDIBITS(81) ([MS-EMF] 2.3.1.7). */
function doStretchDibits(s: PlayState, c: EmfCursor, dv: DataView, recStart: number): void {
  c.skip(16); // RECTL rclBounds
  const xDest = c.i32();
  const yDest = c.i32();
  c.i32(); // xSrc
  c.i32(); // ySrc
  c.i32(); // cxSrc
  c.i32(); // cySrc
  const offBmi = c.u32();
  const cbBmi = c.u32();
  const offBits = c.u32();
  const cbBits = c.u32();
  c.u32(); // usageSrc
  c.u32(); // bitBltRasterOp
  const cxDest = c.i32();
  const cyDest = c.i32();
  blitDib(
    s, c, dv, recStart, offBmi, cbBmi, offBits, cbBits,
    xDest, yDest, xDest + cxDest, yDest + cyDest,
  );
}

// ── core record-replay loop (pure; testable with a mock ctx) ────────────────

/**
 * Replay an EMF byte buffer onto a 2D context, mapping logical coordinates
 * through the world transform and then into a `W`×`H` target raster. Returns
 * `true` if anything was drawn, `false` for a non-EMF buffer or a metafile that
 * produced no geometry.
 *
 * Pure with respect to the injected `ctx`, so it is unit-testable against a
 * recording mock — no OffscreenCanvas required (the only exception is the
 * optional BITBLT/STRETCHDIBITS path, which needs a temp OffscreenCanvas and is
 * skipped gracefully when absent).
 */
export interface EmfPlaybackOptions {
  /** Receives, once per playback, the content the picture was drawn without
   *  (each entry once). `renderEmfToBitmap` always collects it into its
   *  `EmfRasterResult`; direct `playEmf` callers opt in here. */
  readonly onUnsupported?: (records: readonly string[]) => void;
  /** The document's served families and their private registered families
   *  (core `LoadedFontSources.families`): text paints with the faces the
   *  document's font sources loaded, as the document's own text does. */
  readonly fontFamilies?: ReadonlyMap<string, string>;
}

export function playEmf(
  bytes: Uint8Array,
  ctx: AnyCtx,
  W: number,
  H: number,
  options?: EmfPlaybackOptions,
): boolean;
export function playEmf(
  bytes: Uint8Array,
  ctx: AnyCtx,
  W: number,
  H: number,
  options: EmfPlaybackOptions & EmfReplayLimits = {},
): boolean {
  const limits: EmfReplayLimits = options;
  if (!isEmf(bytes)) return false;
  if (W <= 0 || H <= 0) return false;

  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);

  const newState = (): PlayState => ({
    ctx,
    W,
    H,
    left: 0,
    top: 0,
    boundsW: W,
    boundsH: H,
    wt: identity(),
    // MM_TEXT default: page→device is the identity (winOrg=vpOrg=0,
    // winExt=vpExt=1), so files that scale purely with the world transform are
    // byte-for-byte unaffected by the window→viewport stage.
    mapMode: MM.TEXT,
    winOrgX: 0,
    winOrgY: 0,
    winExtX: 1,
    winExtY: 1,
    vpOrgX: 0,
    vpOrgY: 0,
    vpExtX: 1,
    vpExtY: 1,
    devPxPerMmX: 0,
    devPxPerMmY: 0,
    objects: new Map(),
    curPen: null,
    curBrush: null,
    curFont: null,
    ...(options.fontFamilies ? { fontFamilies: options.fontFamilies } : {}),
    textColor: '#000000',
    bkMode: 1,
    textAlign: 0,
    fillRule: 'nonzero',
    curX: 0,
    curY: 0,
    stack: [],
    drew: false,
    facesPresent: new Map(),
    path: new EmfPath(),
    inPath: false,
    pathHeld: false,
    pathDiscarded: false,
    pathRetained: 0,
    maxPathCommands: Number.isSafeInteger(limits.maxPathCommands)
      && (limits.maxPathCommands as number) > 0
      ? Math.min(limits.maxPathCommands as number, MAX_EMF_PATH_COMMANDS)
      : MAX_EMF_PATH_COMMANDS,
    arcDirection: AD_COUNTERCLOCKWISE,
    clip: null,
    clipWork: 0,
    maxClipCommands: MAX_EMF_CLIP_COMMANDS,
    unsupported: new Set(),
  });

  // EMF+ ([MS-EMFPLUS]): play the EMF+ rendering instead of the GDI records
  // when the metafile has one this player implements (see emf-plus.ts). An
  // EMF+-only file whose stream fails validation has no complete alternative:
  // its failures join the report and the GDI records play as they did before
  // EMF+ support (a dual file's complete GDI rendering needs no report).
  const scan = scanEmfPlus(bytes);
  let s = newState();
  if (!scan.play) {
    if (!scan.dual) for (const failure of scan.failures) s.unsupported.add(failure);
    replayRecords(s, null, false, dv, bytes);
  } else {
    const plus = new EmfPlusPlayer(s);
    replayRecords(s, plus, scan.dual, dv, bytes);
    // The dry run validates everything a record states, but drawing can still
    // fail at run time (e.g. the helper surface of a bitmap blit is refused).
    // A dual file's GDI records are the complete alternative the header
    // asserts, so the partial EMF+ drawing is cleared (EmfPlusClear already
    // owns the whole W×H target, [MS-EMFPLUS] 2.3.4.1) and the GDI rendering
    // is played instead of a picture with a hole. The EMF+ rendering — the one
    // an EMF+-aware player shows — was nevertheless not produced, and Excel
    // writes dual-flagged files whose GDI part draws nothing (see
    // emf-plus.ts), so the failure stays in the report either way: a strict
    // caller rejects the picture, a compatibility caller keeps the GDI drawing
    // with its report. An EMF+-only file keeps what drew and reports it.
    if (plus.drawFailed && scan.dual) {
      const lost = [...s.unsupported];
      try {
        ctx.clearRect(0, 0, W, H);
      } catch {
        /* a ctx without clearRect (some mocks) */
      }
      s = newState();
      replayRecords(s, null, false, dv, bytes);
      for (const failure of lost) s.unsupported.add(failure);
    }
  }
  if (s.unsupported.size > 0) options.onUnsupported?.([...s.unsupported]);
  return s.drew;
}

/** One pass over the record stream. `plus` plays the EMF+ rendering (GDI
 *  records then draw only inside EmfPlusGetDC); `stopOnPlusFailure` ends the
 *  pass at the first EMF+ drawing failure, when a GDI replay will replace it. */
function replayRecords(
  s: PlayState,
  plus: EmfPlusPlayer | null,
  stopOnPlusFailure: boolean,
  dv: DataView,
  bytes: Uint8Array,
): void {
  const ctx = s.ctx;
  // The playback's own base save: the clip is rebuilt on top of it, and
  // playback leaves the caller's context state (including clips) as it found
  // it.
  ctx.save();
  try {
    replayRecordStream(s, plus, stopOnPlusFailure, dv, bytes);
  } finally {
    // Unwind even on a resource failure; the caller may reuse the context.
    ctx.restore();
  }
}

function replayRecordStream(
  s: PlayState,
  plus: EmfPlusPlayer | null,
  stopOnPlusFailure: boolean,
  fileView: DataView,
  bytes: Uint8Array,
): void {
  const ctx = s.ctx;
  let pos = 0;
  while (pos + 8 <= bytes.length) {
    const iType = fileView.getUint32(pos, true);
    const nSize = fileView.getUint32(pos + 4, true);
    // Validate: nSize ≥ 8 (the iType+nSize header) and 4-aligned and in-bounds.
    // A damaged record walk ends playback; what drew so far is kept and the
    // damage is reported.
    if (nSize < 8 || (nSize & 3) !== 0 || pos + nSize > bytes.length) {
      s.unsupported.add('EMF record stream (truncated or invalid record size)');
      break;
    }
    const recEnd = pos + nSize;
    if (iType === EMR.EOF) break;

    // Also bound direct header/DIB reads. Keep absolute offsets, but never
    // let an offset or palette borrow bytes beyond this record (MS-EMF 2.3).
    const dv = new DataView(fileView.buffer, fileView.byteOffset, recEnd);

    // A cursor over the data region (starts at record offset 8).
    const c = new EmfCursor(dv, pos + 8, recEnd);

    if (plus && iType !== EMR.HEADER) {
      if (iType === EMR.GDICOMMENT) {
        plus.playComment(dv, pos, recEnd);
        if (stopOnPlusFailure && plus.drawFailed) break;
        pos = recEnd;
        continue;
      }
      // In EMF+ playback the GDI records are the alternative rendering; only
      // records inside an EmfPlusGetDC scope draw ([MS-EMFPLUS] 2.3.3.1).
      if (!plus.gdiAllowed) {
        pos = recEnd;
        continue;
      }
    }

    // Never throw on a malformed record — just advance by nSize.
    try {
      switch (iType) {
        case EMR.HEADER: {
          // ENHMETAHEADER ([MS-EMF] 2.2.9). rclBounds (the INK bounding box, in
          // device units) @ record offset 8; rclFrame (the intended PICTURE
          // FRAME, in .01 mm) @ 24; szlDevice (reference device size, px) @ 72;
          // szlMillimeters (reference device size, mm) @ 80.
          const bLeft = c.i32();
          const bTop = c.i32();
          const bRight = c.i32();
          const bBottom = c.i32();
          // Default mapping: the ink bounds fill the target. Used when the frame
          // or reference device size is absent/degenerate (mirrors the
          // LibreOffice/POI fallback to the bounds rectangle).
          s.left = bLeft;
          s.top = bTop;
          s.boundsW = Math.max(1, bRight - bLeft);
          s.boundsH = Math.max(1, bBottom - bTop);
          // GDI `PlayEnhMetaFile` maps the FRAME — not the ink bounds — onto the
          // target rectangle, so whitespace around the ink is preserved and a
          // PowerPoint/Word `<a:srcRect>` crop (defined relative to the frame,
          // ECMA-376 §20.1.8.55) aligns with the picture. The records draw in
          // device units (same units as rclBounds), so convert the frame from
          // .01 mm to those device units via the reference device resolution
          // (px per .01 mm = szlDevice / (szlMillimeters · 100)) and map THAT
          // rectangle instead. (Confirmed against [MS-EMF] 2.2.9 + the GDI
          // PlayEnhMetaFile remarks + LibreOffice emfio / Apache POI HEMF, which
          // both size the picture to the frame.)
          if (recEnd >= pos + 88) {
            const fLeft = dv.getInt32(pos + 24, true);
            const fTop = dv.getInt32(pos + 28, true);
            const fRight = dv.getInt32(pos + 32, true);
            const fBottom = dv.getInt32(pos + 36, true);
            const devCx = dv.getInt32(pos + 72, true);
            const devCy = dv.getInt32(pos + 76, true);
            const mmCx = dv.getInt32(pos + 80, true);
            const mmCy = dv.getInt32(pos + 84, true);
            const fwMm = fRight - fLeft;
            const fhMm = fBottom - fTop;
            if (fwMm > 0 && fhMm > 0 && devCx > 0 && devCy > 0 && mmCx > 0 && mmCy > 0) {
              const sx = devCx / (mmCx * 100); // device px per .01 mm (X)
              const sy = devCy / (mmCy * 100); // device px per .01 mm (Y)
              s.left = fLeft * sx;
              s.top = fTop * sy;
              s.boundsW = Math.max(1, fwMm * sx);
              s.boundsH = Math.max(1, fhMm * sy);
              // Reference-device resolution in px per mm, for the metric map
              // modes ([MS-EMF] 2.1.21). szlDevice is px, szlMillimeters is mm.
              s.devPxPerMmX = devCx / mmCx;
              s.devPxPerMmY = devCy / mmCy;
            }
          }
          break;
        }
        case EMR.SETWORLDTRANSFORM: {
          s.wt = c.xform();
          break;
        }
        case EMR.MODIFYWORLDTRANSFORM: {
          const x = c.xform();
          const iMode = c.u32();
          // [MS-EMF] 2.3.12: 1=IDENTITY, 2=LEFTMULTIPLY (xform × WT),
          // 3=RIGHTMULTIPLY (WT × xform), 4=SET.
          if (iMode === 1) s.wt = identity();
          else if (iMode === 2) s.wt = mulXform(x, s.wt);
          else if (iMode === 3) s.wt = mulXform(s.wt, x);
          else if (iMode === 4) s.wt = x;
          break;
        }
        case EMR.SETMAPMODE: {
          // data: u32 MapMode ([MS-EMF] 2.3.11).
          applyMapMode(s, c.u32());
          break;
        }
        case EMR.SETWINDOWORGEX: {
          // data: POINTL { i32 x, i32 y } ([MS-EMF] 2.3.11).
          const x = c.i32();
          const y = c.i32();
          s.winOrgX = x;
          s.winOrgY = y;
          break;
        }
        case EMR.SETWINDOWEXTEX: {
          // data: SIZEL { i32 cx, i32 cy } — the window extent, page space.
          const cx = c.i32();
          const cy = c.i32();
          if (cx !== 0) s.winExtX = cx;
          if (cy !== 0) s.winExtY = cy;
          break;
        }
        case EMR.SETVIEWPORTORGEX: {
          const x = c.i32();
          const y = c.i32();
          s.vpOrgX = x;
          s.vpOrgY = y;
          break;
        }
        case EMR.SETVIEWPORTEXTEX: {
          // data: SIZEL { i32 cx, i32 cy } — the viewport extent, device space.
          const cx = c.i32();
          const cy = c.i32();
          if (cx !== 0) s.vpExtX = cx;
          if (cy !== 0) s.vpExtY = cy;
          break;
        }
        case EMR.SCALEWINDOWEXTEX: {
          // data: i32 xNum, i32 xDenom, i32 yNum, i32 yDenom ([MS-EMF] 2.3.11):
          // window extent ×= num/denom. Divisor 0 leaves that axis unchanged.
          const xNum = c.i32();
          const xDenom = c.i32();
          const yNum = c.i32();
          const yDenom = c.i32();
          if (xDenom !== 0) s.winExtX = (s.winExtX * xNum) / xDenom;
          if (yDenom !== 0) s.winExtY = (s.winExtY * yNum) / yDenom;
          break;
        }
        case EMR.SCALEVIEWPORTEXTEX: {
          const xNum = c.i32();
          const xDenom = c.i32();
          const yNum = c.i32();
          const yDenom = c.i32();
          if (xDenom !== 0) s.vpExtX = (s.vpExtX * xNum) / xDenom;
          if (yDenom !== 0) s.vpExtY = (s.vpExtY * yNum) / yDenom;
          break;
        }
        case EMR.SAVEDC: {
          // The clip region is saved with the rest of the DC state; the
          // canvas clip is rebuilt from it on RESTOREDC.
          s.stack.push({
            wt: { ...s.wt },
            mapMode: s.mapMode,
            winOrgX: s.winOrgX,
            winOrgY: s.winOrgY,
            winExtX: s.winExtX,
            winExtY: s.winExtY,
            vpOrgX: s.vpOrgX,
            vpOrgY: s.vpOrgY,
            vpExtX: s.vpExtX,
            vpExtY: s.vpExtY,
            curPen: s.curPen,
            curBrush: s.curBrush,
            curFont: s.curFont,
            textColor: s.textColor,
            bkMode: s.bkMode,
            textAlign: s.textAlign,
            fillRule: s.fillRule,
            curX: s.curX,
            curY: s.curY,
            arcDirection: s.arcDirection,
            clip: s.clip,
            pathBuf: s.path.buf,
            pathLength: s.path.buf.ops.length,
            pathCommands: s.path.buf.commands,
            inPath: s.inPath,
            pathHeld: s.pathHeld,
            pathDiscarded: s.pathDiscarded,
          });
          s.path.buf.saved.push({ length: s.path.buf.ops.length, commands: s.path.buf.commands });
          break;
        }
        case EMR.RESTOREDC: {
          // data: i32 iRelative (e.g. -1 = pop one). Pop |iRelative| times,
          // clamped to the stack size.
          const iRelative = c.i32();
          const times = Math.min(Math.abs(iRelative) || 1, s.stack.length);
          let saved: SavedDc | undefined;
          // Buffers the popped snapshots leave behind, released below.
          const left = new Set<PathBuffer>();
          for (let i = 0; i < times; i++) {
            saved = s.stack.pop();
            if (saved) {
              saved.pathBuf.saved.pop();
              left.add(saved.pathBuf);
            }
          }
          if (saved) {
            s.wt = saved.wt;
            s.mapMode = saved.mapMode;
            s.winOrgX = saved.winOrgX;
            s.winOrgY = saved.winOrgY;
            s.winExtX = saved.winExtX;
            s.winExtY = saved.winExtY;
            s.vpOrgX = saved.vpOrgX;
            s.vpOrgY = saved.vpOrgY;
            s.vpExtX = saved.vpExtX;
            s.vpExtY = saved.vpExtY;
            s.curPen = saved.curPen;
            s.curBrush = saved.curBrush;
            s.curFont = saved.curFont;
            s.textColor = saved.textColor;
            s.bkMode = saved.bkMode;
            s.textAlign = saved.textAlign;
            s.fillRule = saved.fillRule;
            s.curX = saved.curX;
            s.curY = saved.curY;
            s.arcDirection = saved.arcDirection;
            setClip(s, saved.clip);
            // The saved path comes back with its open/held/discarded state
            // (see PathBuffer). Snapshots above this one were popped with it,
            // so cutting the shared buffer back cannot change a live snapshot.
            left.add(s.path.buf);
            const buf = saved.pathBuf;
            s.path.buf = buf;
            left.delete(buf);
            s.pathRetained -= buf.commands - saved.pathCommands;
            buf.commands = saved.pathCommands;
            buf.ops.length = saved.pathLength;
            for (const other of left) releasePathBuffer(s, other);
            s.inPath = saved.inPath;
            s.pathHeld = saved.pathHeld;
            s.pathDiscarded = saved.pathDiscarded;
          }
          break;
        }
        case EMR.BEGINPATH: {
          // Start a path bracket ([MS-EMF] 2.3.10): any previous path is
          // discarded, and geometry records build the new one instead of
          // drawing, until ENDPATH.
          discardPath(s);
          s.inPath = true;
          break;
        }
        case EMR.CLOSEFIGURE: {
          if (s.inPath && reservePathCommands(s, 1)) s.path.closePath();
          break;
        }
        case EMR.ENDPATH: {
          if (s.inPath) s.pathHeld = true;
          s.inPath = false;
          break;
        }
        case EMR.FILLPATH: {
          paintSelectedPath(s, true, false);
          break;
        }
        case EMR.STROKEANDFILLPATH: {
          paintSelectedPath(s, true, true);
          break;
        }
        case EMR.STROKEPATH: {
          paintSelectedPath(s, false, true);
          break;
        }
        case EMR.ABORTPATH: {
          // Close the bracket and discard its path ([MS-EMF] 2.3.10).
          discardPath(s);
          break;
        }
        case EMR.FLATTENPATH:
          // Flattening only replaces the held path's curves by lines; it does
          // not change the painted area beyond curve-approximation tolerance.
          break;
        case EMR.WIDENPATH:
          // Not implemented: the held path keeps its unwidened figures (the
          // playback before this record was recognized) and is reported.
          // Without a held path GDI fails and nothing changes.
          if (s.pathHeld) s.unsupported.add('EMR_WIDENPATH');
          break;
        case EMR.SELECTCLIPPATH: {
          // data: u32 RegionMode. AND intersects; COPY replaces the clip.
          // OR/XOR/DIFF are reported and intersect instead (the playback that
          // predates the RegionMode operand).
          const mode = c.remaining >= 4 ? c.u32() : RGN_AND;
          // Without a held path (none, or a bracket still open) GDI fails
          // and neither the clip nor the path changes.
          if (!s.pathHeld) break;
          if (mode !== RGN_AND && mode !== RGN_COPY) {
            s.unsupported.add(`EMR_SELECTCLIPPATH (mode ${mode})`);
          } else if (mode === RGN_COPY) {
            setClip(s, null);
          }
          // Use the path just defined as the clip region (intersecting the
          // current clip — the common RGN_AND case, and what a following blit
          // relies on, e.g. sample-13 Fig.3 clips a bar-chart DIB to the bar
          // shapes so its background is masked out). Scoped by the enclosing
          // SAVEDC/RESTOREDC.
          if (!s.pathDiscarded) {
            // The copy outlives the path for every later rebuild: charge
            // what it retains before making it.
            const commands = s.path.buf.commands;
            chargeClipWork(s, commands);
            const ops = s.path.buf.ops.slice();
            clipWith(s, s.fillRule, commands, (ctx) => tracePath(ctx, ops));
          }
          discardPath(s);
          break;
        }
        case EMR.INTERSECTCLIPRECT:
          clipRect(s, c, false);
          break;
        case EMR.EXCLUDECLIPRECT:
          clipRect(s, c, true);
          break;
        case EMR.EXTSELECTCLIPRGN:
          extSelectClipRgn(s, c);
          break;
        case EMR.OFFSETCLIPRGN: {
          // data: PointL offset in logical units ([MS-EMF] 2.3.2.4). Moving
          // the default (unclipped) region changes nothing.
          const ox = c.i32();
          const oy = c.i32();
          if (!s.clip) break;
          const [x0, y0] = toPx(s, 0, 0);
          const [x1, y1] = toPx(s, ox, oy);
          const dx = x1 - x0;
          const dy = y1 - y0;
          if (!dx && !dy) break;
          // The canvas clip cannot be moved in place: the moved list is
          // rebuilt, its trace charged before the list is copied.
          const regions = chargedClipRegions(s, s.clip).map((r) => ({ ...r, dx: r.dx + dx, dy: r.dy + dy }));
          let moved: ClipList = null;
          for (let i = 0; i < regions.length; i++) moved = { region: regions[i], prev: moved, length: i + 1 };
          replaceClip(s, moved, regions);
          break;
        }
        case EMR.SETARCDIRECTION: {
          const direction = c.u32();
          if (direction === AD_COUNTERCLOCKWISE || direction === AD_CLOCKWISE) {
            s.arcDirection = direction;
          }
          break;
        }
        case EMR.GDICOMMENT:
          // Reached only when the GDI rendering is played: a dual-mode EMF+
          // file whose EMF+ part is not implemented here, or no EMF+ at all.
          break;
        case EMR.SELECTOBJECT: {
          const ih = c.u32();
          if ((ih & 0x80000000) !== 0) {
            selectStock(s, ih >>> 0);
          } else {
            const obj = s.objects.get(ih);
            if (obj?.kind === 'pen') s.curPen = obj;
            else if (obj?.kind === 'brush') s.curBrush = obj;
            else if (obj?.kind === 'font') s.curFont = obj;
          }
          break;
        }
        case EMR.DELETEOBJECT: {
          const ih = c.u32();
          const obj = s.objects.get(ih);
          if (obj) {
            if (obj === s.curPen) s.curPen = null;
            if (obj === s.curBrush) s.curBrush = null;
            if (obj === s.curFont) s.curFont = null;
            s.objects.delete(ih);
          }
          break;
        }
        case EMR.CREATEPEN: {
          const [ih, pen] = readCreatePen(c);
          s.objects.set(ih, pen);
          break;
        }
        case EMR.EXTCREATEPEN: {
          const [ih, pen] = readExtCreatePen(c);
          s.objects.set(ih, pen);
          break;
        }
        case EMR.CREATEBRUSHINDIRECT: {
          const [ih, brush] = readCreateBrush(c);
          s.objects.set(ih, brush);
          break;
        }
        case EMR.CREATEMONOBRUSH:
        case EMR.CREATEDIBPATTERNBRUSHPT: {
          const [ih, brush] = readDibPatternBrush(c, dv, pos);
          s.objects.set(ih, brush);
          break;
        }
        case EMR.EXTCREATEFONTINDIRECTW: {
          const [ih, font] = readCreateFont(c, dv, pos);
          s.objects.set(ih, font);
          break;
        }
        case EMR.POLYLINE16:
          strokePolyline(s, c, readPoint16);
          break;
        case EMR.POLYLINE:
          strokePolyline(s, c, readPoint32);
          break;
        case EMR.POLYLINETO16:
          strokePolylineTo(s, c, readPoint16);
          break;
        case EMR.POLYLINETO:
          strokePolylineTo(s, c, readPoint32);
          break;
        case EMR.POLYGON16:
          fillStrokePolygon(s, c, readPoint16);
          break;
        case EMR.POLYGON:
          fillStrokePolygon(s, c, readPoint32);
          break;
        case EMR.POLYBEZIER16:
          strokePolyBezier(s, c, readPoint16, false);
          break;
        case EMR.POLYBEZIER:
          strokePolyBezier(s, c, readPoint32, false);
          break;
        case EMR.POLYBEZIERTO16:
          strokePolyBezier(s, c, readPoint16, true);
          break;
        case EMR.POLYBEZIERTO:
          strokePolyBezier(s, c, readPoint32, true);
          break;
        case EMR.POLYPOLYGON16:
          fillStrokePolyPoly(s, c, readPoint16, true);
          break;
        case EMR.POLYPOLYGON:
          fillStrokePolyPoly(s, c, readPoint32, true);
          break;
        case EMR.POLYPOLYLINE16:
          fillStrokePolyPoly(s, c, readPoint16, false);
          break;
        case EMR.POLYPOLYLINE:
          fillStrokePolyPoly(s, c, readPoint32, false);
          break;
        case EMR.MOVETOEX: {
          const x = c.i32();
          const y = c.i32();
          s.curX = x;
          s.curY = y;
          if (s.inPath && reservePathCommands(s, 1)) {
            const [px, py] = toPx(s, s.curX, s.curY);
            s.path.moveTo(px, py);
          }
          break;
        }
        case EMR.LINETO: {
          const xl = c.i32();
          const yl = c.i32();
          if (s.inPath) {
            if (reservePathCommands(s, 1)) s.path.lineTo(...toPx(s, xl, yl));
          } else if (s.curPen && s.curPen.stroke != null) {
            const [px0, py0] = toPx(s, s.curX, s.curY);
            const [px1, py1] = toPx(s, xl, yl);
            s.ctx.beginPath();
            s.ctx.moveTo(px0, py0);
            s.ctx.lineTo(px1, py1);
            s.ctx.strokeStyle = s.curPen.stroke;
            s.ctx.lineWidth = deviceLineWidth(s, s.curPen.width);
            s.ctx.stroke();
            s.drew = true;
          }
          s.curX = xl;
          s.curY = yl;
          break;
        }
        case EMR.RECTANGLE: {
          const left = c.i32();
          const top = c.i32();
          const right = c.i32();
          const bottom = c.i32();
          fillStrokeRect(s, left, top, right, bottom);
          break;
        }
        case EMR.ELLIPSE: {
          const left = c.i32();
          const top = c.i32();
          const right = c.i32();
          const bottom = c.i32();
          if (s.inPath) {
            // A closed figure starting at the rightmost point, in the current
            // arc direction (Win32 SetArcDirection covers Ellipse).
            if (mappingReflects(s)) {
              unsupportedDrawing(s, 'EMR_ELLIPSE (reflected mapping)');
              break;
            }
            const rx = Math.abs(right - left) / 2;
            const ry = Math.abs(bottom - top) / 2;
            if (rx === 0 || ry === 0) break;
            const sweep = s.arcDirection === AD_CLOCKWISE ? 2 * Math.PI : -2 * Math.PI;
            const arc = ellipseArc((left + right) / 2, (top + bottom) / 2, rx, ry, 0, sweep);
            if (!reservePathCommands(s, arc.curves.length + 2)) break;
            s.path.moveTo(...toPx(s, arc.start[0], arc.start[1]));
            emitCurves(s, s.path, arc);
            s.path.closePath();
            break;
          }
          const [cxl, cyl] = [(left + right) / 2, (top + bottom) / 2];
          const [cx, cy] = toPx(s, cxl, cyl);
          const [ex] = toPx(s, right, cyl);
          const [, ey] = toPx(s, cxl, bottom);
          const rx = Math.abs(ex - cx);
          const ry = Math.abs(ey - cy);
          ctx.beginPath();
          ctx.ellipse(cx, cy, rx, ry, 0, 0, Math.PI * 2);
          if (s.curBrush && s.curBrush.fill != null) {
            ctx.fillStyle = s.curBrush.fill;
            ctx.fill(s.fillRule);
            s.drew = true;
          }
          if (s.curPen && s.curPen.stroke != null) {
            ctx.strokeStyle = s.curPen.stroke;
            ctx.lineWidth = deviceLineWidth(s, s.curPen.width);
            ctx.stroke();
            s.drew = true;
          }
          break;
        }
        case EMR.SETPOLYFILLMODE: {
          const mode = c.u32(); // 1=ALTERNATE→evenodd, 2=WINDING→nonzero
          s.fillRule = mode === 1 ? 'evenodd' : 'nonzero';
          break;
        }
        case EMR.SETTEXTCOLOR: {
          s.textColor = colorRefToCss(c.u32());
          break;
        }
        case EMR.SETTEXTALIGN: {
          s.textAlign = c.u32();
          break;
        }
        case EMR.SETBKMODE: {
          s.bkMode = c.u32(); // 1 = TRANSPARENT
          break;
        }
        case EMR.EXTTEXTOUTW:
          // Canvas text cannot supply GDI glyph outlines to a retained path:
          // inside a bracket the text is reported and still drawn directly,
          // as it was before path brackets were modelled.
          if (s.inPath) unsupportedDrawing(s, 'EMR_EXTTEXTOUTW (glyph path)');
          drawText(s, c, dv, pos);
          break;
        case EMR.BITBLT:
          doBitBlt(s, c, dv, pos);
          break;
        case EMR.STRETCHDIBITS:
          doStretchDibits(s, c, dv, pos);
          break;
        case EMR.ARC:
          drawRadialArc(s, c, 'arc', 'EMR_ARC');
          break;
        case EMR.ARCTO:
          drawRadialArc(s, c, 'arcTo', 'EMR_ARCTO');
          break;
        case EMR.CHORD:
          drawRadialArc(s, c, 'chord', 'EMR_CHORD');
          break;
        case EMR.PIE:
          drawRadialArc(s, c, 'pie', 'EMR_PIE');
          break;
        case EMR.ANGLEARC:
          drawAngleArc(s, c);
          break;
        case EMR.ROUNDRECT:
          drawRoundRect(s, c);
          break;
        default: {
          // Drawing records this player cannot draw are reported (and discard
          // an open path bracket rather than painting a fragment). Every other
          // record — state such as SETICMMODE, SETMITERLIMIT, SETROP2,
          // SETSTRETCHBLTMODE, palettes, SETMETARGN (which keeps the visible
          // clip) — is skipped by nSize.
          const name = UNSUPPORTED_DRAWING[iType];
          if (name) unsupportedDrawing(s, name);
          break;
        }
      }
    } catch (error) {
      if (isOoxmlDecodedImageLimitError(error)) throw error;
      // A malformed record must never abort the whole render: it is reported
      // and playback advances to the next record.
      s.unsupported.add(`EMF record ${iType} (malformed)`);
    }

    pos = recEnd;
  }
}

/**
 * The outcome of rasterizing an EMF through the normal image loading path
 * ({@link renderEmfToBitmap} → `decodeRasterOrMetafile`). `unsupported` names,
 * once each, the content the player could not reproduce: unimplemented drawing
 * records, EMF+ content of an EMF+-only file that failed validation, and
 * damaged or malformed records. An empty list means no omission was detected;
 * it does not prove full fidelity (the glyphs of text with authored Dx
 * advances, for example, keep Canvas spacing within the authored extent).
 * The bitmap is what playback drew around those gaps (`null` when nothing
 * drew); a caller decides whether that partial picture is acceptable.
 */
export interface EmfRasterResult {
  readonly bitmap: ImageBitmap | null;
  readonly unsupported: readonly string[];
}

// ── async OffscreenCanvas wrapper ───────────────────────────────────────────

/**
 * Rasterize an EMF metafile to an `ImageBitmap` of `targetW`×`targetH`, replaying
 * onto an `OffscreenCanvas` 2D context, with the report of content it could
 * not reproduce ({@link EmfRasterResult}). The bitmap is `null` if the bytes
 * are not a parseable EMF or nothing drew (so the caller can fall back to the
 * existing "missing image" behavior without crashing). Mirrors
 * {@link ./wmf.ts}#renderWmfToBitmap.
 */
export async function renderEmfToBitmap(
  bytes: Uint8Array,
  targetW: number,
  targetH: number,
  fontFamilies?: ReadonlyMap<string, string>,
): Promise<EmfRasterResult> {
  const none: EmfRasterResult = { bitmap: null, unsupported: [] };
  if (!isEmf(bytes)) return none;
  if (targetW <= 0 || targetH <= 0) return none;
  // Rasterize on a shared aux canvas (OffscreenCanvas, else a detached <canvas>).
  // Absent both (e.g. a headless test / SSR runtime without either) ⇒ degrade
  // gracefully to null, exactly as the caller already handles an unsupported
  // metafile — never throw.
  const canvas = createAuxCanvas(targetW, targetH);
  if (!canvas) return none;
  const ctx = canvas.getContext('2d') as AnyCtx | null;
  if (!ctx) return none;
  ctx.lineJoin = 'round';
  ctx.lineCap = 'round';
  let unsupported: readonly string[] = [];
  const drew = playEmf(bytes, ctx, targetW, targetH, {
    onUnsupported: (records) => {
      unsupported = records;
    },
    ...(fontFamilies ? { fontFamilies } : {}),
  });
  return { bitmap: drew ? await createImageBitmap(canvas) : null, unsupported };
}
