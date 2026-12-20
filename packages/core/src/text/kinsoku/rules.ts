/* ------------------------------------------------------------------ *
 * Japanese line-breaking (kinsoku shori / 禁則処理)
 *
 * ECMA-376 §17.3.1.16 `w:kinsoku` is a paragraph property for East Asian
 * typography line-breaking rules. Format adapters own interpretation and
 * inheritance; these shared helpers accept the caller's `enabled` toggle,
 * defaulting to true. The primitive does not resolve Word paragraph
 * properties or assume that the property lives in settings.xml.
 *
 * §17.15.1.58 `w:noLineBreaksAfter` / §17.15.1.59 `w:noLineBreaksBefore`
 * let a document override the character set used by the kinsoku engine
 * for a given language (`w:lang`):
 *   - noLineBreaksBefore (§17.15.1.59): characters that "cannot begin a
 *     line" (行頭禁則 — line-start-forbidden).
 *   - noLineBreaksAfter  (§17.15.1.58): characters that "cannot end a
 *     line" (行末禁則 — line-end-forbidden).
 * The spec states the `w:val` "specifies the set of characters" — it is
 * the COMPLETE set, so a present override REPLACES the application's
 * default set for that language (it does not extend it). When the
 * element is absent the application's own default set is used. We
 * implement replace-vs-default exactly per that wording.
 *
 * The default sets below are Word's documented Japanese kinsoku tables
 * (Tools ▸ Options ▸ Typography ▸ "Use default kinsoku rules"). They
 * coincide with JIS X 4051 §6.1 (行頭禁則文字 / 行末禁則文字). We encode
 * them as two flat string constants (data, not scattered conditionals);
 * membership is a Set lookup.
 *
 * These default sets are the shared JIS X 4051-style table that the
 * DrawingML (PPTX) and SpreadsheetML (XLSX) wrap paths use; their apps'
 * own tables are not measured. WordprocessingML layout uses Word's measured
 * per-language tables instead ({@link WORD_KINSOKU_TABLES},
 * {@link resolveWordKinsokuRules}).
 *
 * `lineStartForbidden` / `lineEndForbidden` govern a break between two
 * characters with no space between them (the per-character East Asian path).
 * The optional `spacedLineStart/EndForbidden` sets govern a break at a run of
 * U+0020 spaces: there the character after the spaces may not begin the line
 * and the last character before them may not end it. Callers without them
 * break at every space. The UAX #14 LB13 rule (no break directly before a
 * closing or mid-sentence mark with no space, such as `word)`) is a separate
 * rule: DOCX keeps it at run seams for the ASCII marks, independent of the
 * §17.3.1.16 toggle and of any custom table, beside the Word table.
 * ------------------------------------------------------------------ */

/** §17.15.1.59 default 行頭禁則 — characters that may NOT begin a line.
 *  Closing brackets/quotes, mid/end punctuation, small kana, prolonged
 *  sound mark, iteration marks, and their halfwidth forms. */
const KINSOKU_DEFAULT_LINE_START_FORBIDDEN =
  // closing brackets / quotes (fullwidth)
  '”’）〕］｝〉》」』】〙〗〟｠»' +
  // mid / end punctuation (fullwidth)
  '、。，．・：；／？！‐ー゠–〜～' +
  // small kana
  'ぁぃぅぇぉっゃゅょゎゕゖ' +
  'ァィゥェォッャュョヮヵヶ' +
  'ㇰㇱㇲㇳㇴㇵㇶㇷㇸㇹㇺㇻㇼㇽㇾㇿ' +
  // iteration / sound marks
  '々〻ゝゞヽヾ゛゜' +
  // misc trailing symbols
  '％‰℃°′″' +
  // halfwidth forms (cannot start a line either)
  '｡｣､･ｰﾞﾟ' +
  '!),.:;?]}｠';

/** §17.15.1.58 default 行末禁則 — characters that may NOT end a line.
 *  Opening brackets / quotes and currency/lead symbols. */
const KINSOKU_DEFAULT_LINE_END_FORBIDDEN =
  // opening brackets / quotes (fullwidth)
  '“‘（〔［｛〈《「『【〘〖〝｟«' +
  // currency / lead symbols
  '＄￥＃￡￠' +
  // halfwidth opening forms
  '([{｟';

/** Resolved kinsoku configuration for a document.
 *  `enabled` reflects §17.3.1.16; the two sets are §17.15.1.59 (start) /
 *  §17.15.1.58 (end) (custom sets replace the defaults — see
 *  resolveKinsokuRules). */
export interface KinsokuRules {
  enabled: boolean;
  /** Code points forbidden at line START (行頭禁則) where no space precedes
   *  the break (the per-character East Asian path). */
  lineStartForbidden: ReadonlySet<number>;
  /** Code points forbidden at line END (行末禁則) where no space follows
   *  the break. */
  lineEndForbidden: ReadonlySet<number>;
  /** Code points that may not begin a line after a run of U+0020 spaces:
   *  the line may not break at those spaces. Absent: every space breaks. */
  spacedLineStartForbidden?: ReadonlySet<number>;
  /** Code points that may not end a line when only U+0020 spaces follow
   *  them before the break. Absent: every space breaks. */
  spacedLineEndForbidden?: ReadonlySet<number>;
}

function codePointSet(text: string): ReadonlySet<number> {
  const out = new Set<number>();
  for (const ch of text) out.add(ch.codePointAt(0)!);
  return out;
}

/** Build the active {@link KinsokuRules} from the document settings.
 *  - `enabled` defaults to TRUE when undefined (§17.3.1.16 default).
 *  - A non-undefined custom set REPLACES the default for that direction
 *    (§17.15.1.58 / §17.15.1.59 "specifies the set of characters"). An empty
 *    string is a legitimate replacement that disables that direction.
 */
export function resolveKinsokuRules(settings?: {
  kinsoku?: boolean;
  noLineBreaksBefore?: string;
  noLineBreaksAfter?: string;
}): KinsokuRules {
  return {
    enabled: settings?.kinsoku !== false,
    lineStartForbidden: codePointSet(
      settings?.noLineBreaksBefore ?? KINSOKU_DEFAULT_LINE_START_FORBIDDEN,
    ),
    lineEndForbidden: codePointSet(
      settings?.noLineBreaksAfter ?? KINSOKU_DEFAULT_LINE_END_FORBIDDEN,
    ),
  };
}

/** The default Japanese kinsoku rules (no document overrides). */
export const DEFAULT_KINSOKU_RULES: KinsokuRules = resolveKinsokuRules();

/* ------------------------------------------------------------------ *
 * Word's kinsoku tables (WordprocessingML)
 *
 * §17.3.1.16 says the application's default sets apply for the text's
 * language and §17.15.1.58/.59 name the four languages an application must
 * support. Word for Windows 16.0.20625 was measured with self-authored
 * one-parameter controls: every candidate mark between two kana and after
 * `aaaaaa ` at a 200pt line end, per document East Asian language. The
 * tables below are the measured members, code point for code point.
 * Measured non-members (they may begin or end a line) include the small
 * kana, ー, ｰ, ‐, –, —, 〜, ～, ／, ゠, 〻, 〙, 〟, ｠, », ‼, ⁇, ', ", «, ‹, „,
 * ＃, #, @ and €; in ja-JP also 〗 and ›.
 *
 * `perCharacter`: whether the table also applies between two characters
 * with no space between them. Korean applies its table only at spaces
 * (measured: every mark may begin a line after a kana in ko-KR documents);
 * the other three languages apply it on both paths.
 * ------------------------------------------------------------------ */

/** A language whose kinsoku table Word carries (§17.15.1.58 `w:lang`). */
export type WordKinsokuLanguage = 'ja-JP' | 'zh-CN' | 'zh-TW' | 'ko-KR';

export interface WordKinsokuTable {
  /** Characters that may not begin a line (the §17.15.1.59 role). */
  readonly start: string;
  /** Characters that may not end a line (the §17.15.1.58 role). */
  readonly end: string;
  readonly perCharacter: boolean;
}

export const WORD_KINSOKU_TABLES: Readonly<Record<WordKinsokuLanguage, WordKinsokuTable>> = Object.freeze({
  'ja-JP': Object.freeze({
    start: '!%),.:;?]}¢°’”‰′″℃、。々〉》」』】〕゛゜ゝゞ・ヽヾ！％），．：；？］｝｡｣､･ﾞﾟ￠◽◾',
    end: '$([\\{£¥‘“〈《「『【〔＄（［｛｢￡￥',
    perCharacter: true,
  }),
  'zh-CN': Object.freeze({
    start: '!%),.:;>?]}¢¨°·ˇˉ―‖’”…‰′″›℃、。〃〉》」』】〕〗〞︶︺︾﹀﹄﹚﹜﹞！＂％＇），．：；？］｀｜｝～￠◽◾',
    end: '$([{£¥‘“〈《「『【〔〖〝﹙﹛﹝＄（［｛￡￥',
    perCharacter: true,
  }),
  'zh-TW': Object.freeze({
    start: '!),.:;?]}¢·’”•‥…‧′╴、。〉》」』】〕〞︰︱︳︴︶︸︺︼︾﹀﹂﹄﹏﹐﹑﹒﹔﹕﹖﹗﹚﹜﹞！），．：；？］｜｝､◽◾',
    end: '([{£¥‘“‵〈《「『【〔〝︵︷︹︻︽︿﹁﹃﹙﹛﹝（｛',
    perCharacter: true,
  }),
  'ko-KR': Object.freeze({
    start: '!%),.:;?]}¢°’”′″℃〉》」』】〕！％），．：；？］｝￠◽◾',
    end: '$([\\{£¥‘“〈《「『【〔＄（［｛￡￥￦',
    perCharacter: false,
  }),
});

/** The table Word uses for a document whose East Asian language is
 *  `eastAsiaLanguage` (a BCP 47 tag, any case). Measured: a document without
 *  an East Asian language, or with any language other than the four (en-US
 *  measured), takes the Japanese table. */
export function wordKinsokuLanguage(eastAsiaLanguage: string | undefined): WordKinsokuLanguage {
  const tag = eastAsiaLanguage?.toLowerCase();
  for (const language of Object.keys(WORD_KINSOKU_TABLES) as WordKinsokuLanguage[]) {
    if (language.toLowerCase() === tag) return language;
  }
  return 'ja-JP';
}

/** A §17.15.1.58/.59 custom table: its `w:val` and `w:lang`. A document may
 *  carry one per language; the first for the selected language applies. */
export interface WordKinsokuCustomTable {
  readonly lang?: string;
  readonly val: string;
}

const EMPTY_CODE_POINTS: ReadonlySet<number> = new Set();
const wordRulesCache = new Map<string, KinsokuRules>();

/** Word's {@link KinsokuRules} for a document.
 *  - `eastAsiaLanguage` selects the table ({@link wordKinsokuLanguage}).
 *  - `enabled` follows §17.3.1.16 (default on).
 *  - A custom table applies only when its `w:lang` names the selected
 *    language, and then replaces that direction's table entirely (measured:
 *    a ja-JP start table holding only 」 lets `)`, `.`, `%`, `¢` begin a line
 *    after a space; an en-US table in a document without an East Asian
 *    language changes nothing). A Korean custom table keeps the Korean
 *    reach, at spaces only (unmeasured: the measured Korean reach of the
 *    default table).
 *  Rules without a custom table are shared per language and `enabled`. */
export function resolveWordKinsokuRules(settings: {
  readonly eastAsiaLanguage?: string;
  readonly kinsoku?: boolean;
  readonly noLineBreaksBefore?: readonly WordKinsokuCustomTable[];
  readonly noLineBreaksAfter?: readonly WordKinsokuCustomTable[];
}): KinsokuRules {
  const language = wordKinsokuLanguage(settings.eastAsiaLanguage);
  const applies = (tables: readonly WordKinsokuCustomTable[] | undefined): string | undefined =>
    tables?.find((custom) => custom.lang?.toLowerCase() === language.toLowerCase())?.val;
  const table = WORD_KINSOKU_TABLES[language];
  const customStart = applies(settings.noLineBreaksBefore);
  const customEnd = applies(settings.noLineBreaksAfter);
  const enabled = settings.kinsoku !== false;
  // Only the eight default resolutions are shared; a document's own custom
  // table builds its own (frozen) rules.
  const key = customStart === undefined && customEnd === undefined ? `${language}:${enabled}` : undefined;
  let rules = key === undefined ? undefined : wordRulesCache.get(key);
  if (!rules) {
    const spacedStart = codePointSet(customStart ?? table.start);
    const spacedEnd = codePointSet(customEnd ?? table.end);
    rules = Object.freeze({
      enabled,
      lineStartForbidden: table.perCharacter ? spacedStart : EMPTY_CODE_POINTS,
      lineEndForbidden: table.perCharacter ? spacedEnd : EMPTY_CODE_POINTS,
      spacedLineStartForbidden: spacedStart,
      spacedLineEndForbidden: spacedEnd,
    });
    if (key !== undefined) wordRulesCache.set(key, rules);
  }
  return rules;
}
