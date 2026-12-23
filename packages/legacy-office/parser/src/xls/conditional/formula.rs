//! Conditional-formatting formulas (MS-XLS 2.5.198.6 CFParsedFormulaNoCCE)
//! decompiled to the SpreadsheetML formula text the XLSX model carries
//! (ECMA-376 18.3.1.10 `cfRule/formula`, 18.17 formula grammar).
//!
//! The Rgce (2.5.198.104) is a postfix token stream. Relative references
//! (PtgRefN 2.5.198.88, PtgAreaN 2.5.198.31) are offsets from the cell being
//! evaluated (RgceLocRel 2.5.198.111, RgceAreaRel 2.5.198.106): rows wrap
//! modulo 0x10000 and columns modulo 0x100. The XLSX text writes them for
//! the top-left cell of the rule's range (`refBound`); the Excel-saved .xlsx
//! counterparts in the private corpus agree token for token.
//!
//! Tokens outside the set below reject the rule instead of guessing a text.

use super::super::{f64_at, u16_at, u32_at, unsupported, Record};
use super::ftab;

/// Analysis ToolPak functions that BIFF8 calls through the add-in SupBook
/// (PtgNameX + PtgFuncVar 0x00FF) and that ECMA-376 18.17.7 defines as
/// predefined worksheet functions, so SpreadsheetML writes them by name.
const TOOLPAK: [&str; 91] = [
    "ACCRINT",
    "ACCRINTM",
    "AMORDEGRC",
    "AMORLINC",
    "BESSELI",
    "BESSELJ",
    "BESSELK",
    "BESSELY",
    "BIN2DEC",
    "BIN2HEX",
    "BIN2OCT",
    "COMPLEX",
    "CONVERT",
    "COUPDAYBS",
    "COUPDAYS",
    "COUPDAYSNC",
    "COUPNCD",
    "COUPNUM",
    "COUPPCD",
    "CUMIPMT",
    "CUMPRINC",
    "DEC2BIN",
    "DEC2HEX",
    "DEC2OCT",
    "DELTA",
    "DISC",
    "DOLLARDE",
    "DOLLARFR",
    "DURATION",
    "EDATE",
    "EFFECT",
    "EOMONTH",
    "ERF",
    "ERFC",
    "FACTDOUBLE",
    "FVSCHEDULE",
    "GCD",
    "GESTEP",
    "HEX2BIN",
    "HEX2DEC",
    "HEX2OCT",
    "IMABS",
    "IMAGINARY",
    "IMARGUMENT",
    "IMCONJUGATE",
    "IMCOS",
    "IMDIV",
    "IMEXP",
    "IMLN",
    "IMLOG10",
    "IMLOG2",
    "IMPOWER",
    "IMPRODUCT",
    "IMREAL",
    "IMSIN",
    "IMSQRT",
    "IMSUB",
    "IMSUM",
    "INTRATE",
    "ISEVEN",
    "ISODD",
    "LCM",
    "MDURATION",
    "MROUND",
    "MULTINOMIAL",
    "NETWORKDAYS",
    "NOMINAL",
    "OCT2BIN",
    "OCT2DEC",
    "OCT2HEX",
    "ODDFPRICE",
    "ODDFYIELD",
    "ODDLPRICE",
    "ODDLYIELD",
    "PRICE",
    "PRICEDISC",
    "PRICEMAT",
    "QUOTIENT",
    "RANDBETWEEN",
    "RECEIVED",
    "SERIESSUM",
    "SQRTPI",
    "TBILLEQ",
    "TBILLPRICE",
    "TBILLYIELD",
    "WEEKNUM",
    "WORKDAY",
    "XIRR",
    "XNPV",
    "YEARFRAC",
    "YIELD",
];

/// Functions new in Excel 2007 that BIFF8 stores as `_xlfn.` future
/// functions and that ECMA-376 18.17.7 predefines, so SpreadsheetML writes
/// them by name (observed: `_xlfn.IFERROR` is saved as `IFERROR(...)`).
const ECMA_FUTURE: [&str; 12] = [
    "AVERAGEIF",
    "AVERAGEIFS",
    "COUNTIFS",
    "CUBEKPIMEMBER",
    "CUBEMEMBER",
    "CUBEMEMBERPROPERTY",
    "CUBERANKEDMEMBER",
    "CUBESET",
    "CUBESETCOUNT",
    "CUBEVALUE",
    "IFERROR",
    "SUMIFS",
];

/// Add-in function names reachable through EXTERNSHEET XTIs (2.4.106):
/// for each XTI, the UDF names (AddinUdf 2.5.1) of its SupBook (2.4.271)
/// when that SupBook is the add-in marker (cch 0x3A01).
#[derive(Default)]
pub(in super::super) struct Externs {
    xti_names: Vec<Option<std::rc::Rc<Vec<String>>>>,
    /// Lbl (2.4.150) names in record order, with fProc. A built-in name has
    /// the `_xlnm.` spelling of the model's defined names (see `names`); an
    /// unknown built-in code or an empty name is `None`.
    names: Vec<Option<(String, bool)>>,
    /// Supporting links (SupBook 2.4.271) in record order.
    links: Vec<Book>,
    /// This workbook's sheet names (BoundSheet8 2.4.28).
    own_sheets: SheetNames,
    /// Each XTI (2.5.172): its SupBook index, itabFirst and itabLast. The
    /// prefix a 3-D reference writes is built when one reads it.
    xtis: Vec<(u16, u16, u16)>,
    /// Text the formulas of the workbook expanded to so far (see `charge`).
    expanded: std::cell::Cell<usize>,
}

/// Sheet names held as one string and each name's end, so a list costs a
/// few bytes per name beyond its text, whatever the count.
#[derive(Default)]
struct SheetNames {
    text: String,
    ends: Vec<u32>,
}

impl SheetNames {
    fn push(&mut self, name: &str) {
        self.text.push_str(name);
        self.ends.push(self.text.len() as u32);
    }

    fn get(&self, index: usize) -> Option<&str> {
        let end = *self.ends.get(index)? as usize;
        let start = index.checked_sub(1).map_or(0, |i| self.ends[i] as usize);
        self.text.get(start..end)
    }
}

/// The sheets an XTI (2.5.172) names, as a 3-D reference writes them.
#[derive(Clone, Debug, PartialEq)]
enum Sheets {
    /// The prefix before `!` (quoted when needed): `Data`, `'Two Words'`,
    /// `First:Last`, `[1]Data`.
    Prefix(String),
    /// A sheet that could not be found (itab -1): the reference is `#REF!`,
    /// as a PtgRefErr3d is.
    Missing,
}

/// A SupBook (2.4.271) as XTIs resolve through it.
enum Book {
    /// This workbook (cch 0x0401).
    Own,
    /// An external workbook: its one-based position among the supporting
    /// links SpreadsheetML keeps as external references, and its sheets.
    External(usize, SheetNames),
    /// An add-in (cch 0x3A01), whose ExternName records follow.
    Addin,
    /// A same-sheet or unused link, or one that does not read: no sheets.
    Other,
}

/// A record and its CONTINUE records (2.4.58) read as one: an
/// XLUnicodeString's character array may cross into a CONTINUE record, which
/// then begins with a fresh fHighByte for the rest (2.5.293).
struct Continued<'a> {
    parts: Vec<&'a [u8]>,
    part: usize,
    at: usize,
}

impl<'a> Continued<'a> {
    fn new(parts: Vec<&'a [u8]>) -> Self {
        Self {
            parts,
            part: 0,
            at: 0,
        }
    }

    /// Bytes left in the current part, moving to the next once it is spent.
    fn current(&mut self) -> Option<&'a [u8]> {
        while self.at == self.parts.get(self.part)?.len() {
            self.part += 1;
            self.at = 0;
        }
        Some(&self.parts[self.part][self.at..])
    }

    /// A two-byte field, whose bytes may lie on either side of a boundary.
    fn u16(&mut self) -> Option<u16> {
        let low = self.byte()?;
        Some(u16::from_le_bytes([low, self.byte()?]))
    }

    fn byte(&mut self) -> Option<u8> {
        let byte = *self.current()?.first()?;
        self.at += 1;
        Some(byte)
    }

    /// An XLUnicodeString (2.5.294), or with `count` an XLUnicodeStringNoCch
    /// (2.5.296). A character array that crosses into the next part resumes
    /// after that part's fHighByte.
    fn string(&mut self, count: Option<usize>) -> Option<String> {
        let mut left = match count {
            Some(count) => count,
            None => usize::from(self.u16()?),
        };
        let mut high = self.byte()? & 1 != 0;
        let mut units = Vec::with_capacity(left.min(256));
        loop {
            let data = &self.parts[self.part][self.at..];
            let width = if high { 2 } else { 1 };
            let take = left.min(data.len() / width);
            for index in 0..take {
                units.push(if high {
                    u16::from_le_bytes([data[index * 2], data[index * 2 + 1]])
                } else {
                    u16::from(data[index])
                });
            }
            self.at += take * width;
            left -= take;
            if left == 0 {
                return String::from_utf16(&units).ok();
            }
            // The array continues only at the end of a part.
            if self.at != self.parts[self.part].len() || self.part + 1 >= self.parts.len() {
                return None;
            }
            self.part += 1;
            self.at = 0;
            high = self.byte()? & 1 != 0;
        }
    }
}

/// A SupBook record's kind (2.4.271), read with its CONTINUE records: `cch`
/// 0x0401 is this workbook, 0x3A01 an add-in; otherwise `virtPath` says. A
/// single SPACE is an unused link and a single NUL a same-sheet link. Any
/// other path is an external workbook, DDE or OLE link (2.5.277 VirtualPath;
/// the grammar does not tell them apart, since `%x0003` also separates
/// directories), each kept by SpreadsheetML as an external reference
/// (ECMA-376 18.14), so each takes a position. `rgst` lists an external
/// workbook's `ctab` sheet names; a DDE or OLE link has none, so a list that
/// does not read keeps the names read before it.
///
/// A link that does not read is ignored, as one no reference resolves
/// through, rather than rejecting the workbook: only a 3-D reference needs
/// it, and that reference then has no text.
fn book(parts: Vec<&[u8]>, external: &mut usize) -> Book {
    let mut data = Continued::new(parts);
    let (Some(ctab), Some(cch)) = (data.u16(), data.u16()) else {
        crate::rejection::ignored_value("XLS supporting link that does not read");
        return Book::Other;
    };
    let ctab = usize::from(ctab);
    match cch {
        0x0401 => return Book::Own,
        0x3a01 => return Book::Addin,
        0x0001..=0x00ff => {}
        _ => {
            crate::rejection::ignored_value("XLS supporting link of no known type");
            return Book::Other;
        }
    }
    let Some(path) = data.string(Some(usize::from(cch))) else {
        // A path this long is no unused or same-sheet link: it holds an
        // external reference's position, with no sheets.
        crate::rejection::ignored_value("XLS supporting link path that does not read");
        *external += 1;
        return Book::External(*external, SheetNames::default());
    };
    if path == " " || path == "\0" {
        return Book::Other;
    }
    *external += 1;
    // 2.4.271 holds each name to BoundSheet8's stName (1 to 31 characters),
    // but real external links store longer ones (observed: 36 to 51
    // characters, some with `]` from a repeatedly re-linked path). Names are
    // held to 64 characters: a 3-D reference then writes at most about
    // twice the text this workbook's own sheet names allow, so formula text
    // grows from its tokens by the same order as before. A colon would
    // change what the quoted prefix denotes (`'[1]A:B'` is a span) and
    // U+0003 is a path separator, so a name with either is refused; other
    // characters stay inside the quotes.
    let mut sheets = SheetNames::default();
    for _ in 0..ctab {
        match data.string(None) {
            Some(name)
                if (1..=64).contains(&name.chars().count()) && !name.contains(['\u{3}', ':']) =>
            {
                sheets.push(&name)
            }
            // Read but unusable: it keeps its index, as an empty name that
            // no reference resolves, so later sheets still do.
            Some(_) => {
                crate::rejection::ignored_value("XLS supporting link sheet name that is not one");
                sheets.push("");
            }
            None => {
                crate::rejection::ignored_value(
                    "XLS supporting link sheet name that does not read",
                );
                break;
            }
        }
    }
    Book::External(*external, sheets)
}

impl Externs {
    pub(in super::super) fn parse(records: &[Record<'_>]) -> Result<Self, String> {
        let mut books: Vec<Option<Vec<String>>> = Vec::new();
        let mut xtis = Vec::new();
        let mut defined = Vec::new();
        let mut links = Vec::new();
        let mut external = 0usize;
        let mut sheet_names = SheetNames::default();
        let mut xti_tabs = Vec::new();
        let globals = records
            .iter()
            .position(|r| r.kind == super::super::EOF)
            .map_or(records, |end| &records[..end]);
        for (index, record) in globals.iter().enumerate() {
            match record.kind {
                0x01ae => {
                    let parts = std::iter::once(record.data)
                        .chain(
                            globals[index + 1..]
                                .iter()
                                .take_while(|r| r.kind == 0x003c)
                                .map(|r| r.data),
                        )
                        .collect();
                    // Add-in function names (ExternName) are read only for
                    // an add-in marked in the base record, as before.
                    let addin = u16_at(record.data, 2).is_ok_and(|cch| cch == 0x3a01);
                    books.push(addin.then(Vec::new));
                    links.push(book(parts, &mut external));
                }
                0x0085 => {
                    // BoundSheet8: lbPlyPos, flags, stName (ShortXLUnicodeString).
                    let data = record.data;
                    let count = usize::from(*data.get(6).ok_or_else(truncated)?);
                    let name = match *data.get(7).ok_or_else(truncated)? {
                        0 => data
                            .get(8..8 + count)
                            .ok_or_else(truncated)?
                            .iter()
                            .map(|&byte| char::from(byte))
                            .collect::<String>(),
                        _ => {
                            let bytes = data.get(8..8 + count * 2).ok_or_else(truncated)?;
                            let units: Vec<u16> = bytes
                                .as_chunks::<2>()
                                .0
                                .iter()
                                .map(|pair| u16::from_le_bytes([pair[0], pair[1]]))
                                .collect();
                            String::from_utf16(&units).map_err(|_| truncated())?
                        }
                    };
                    sheet_names.push(&name);
                }
                0x0023 => {
                    // ExternName 2.4.105 of an add-in SupBook: flags (all
                    // zero for a UDF), AddinUdf reserved (4), udfName.
                    let Some(Some(names)) = books.last_mut() else {
                        continue;
                    };
                    let data = record.data;
                    if u16_at(data, 0)? != 0 || u32_at(data, 2)? != 0 {
                        return Err(unsupported("invalid XLS add-in function name"));
                    }
                    let count = usize::from(*data.get(6).ok_or_else(truncated)?);
                    let high = *data.get(7).ok_or_else(truncated)?;
                    let name = match high {
                        0 => data
                            .get(8..8 + count)
                            .ok_or_else(truncated)?
                            .iter()
                            .map(|&byte| char::from(byte))
                            .collect(),
                        1 => {
                            let bytes = data.get(8..8 + count * 2).ok_or_else(truncated)?;
                            let units: Vec<u16> = bytes
                                .as_chunks::<2>()
                                .0
                                .iter()
                                .map(|pair| u16::from_le_bytes([pair[0], pair[1]]))
                                .collect();
                            String::from_utf16(&units).map_err(|_| truncated())?
                        }
                        _ => return Err(unsupported("invalid XLS add-in function name")),
                    };
                    names.push(name);
                }
                0x0017 => {
                    let count = usize::from(u16_at(record.data, 0)?);
                    for index in 0..count {
                        xtis.push(u16_at(record.data, 2 + index * 6)?);
                        xti_tabs.push((
                            u16_at(record.data, 4 + index * 6)?,
                            u16_at(record.data, 6 + index * 6)?,
                        ));
                    }
                }
                0x0018 => {
                    // Lbl: flags (fBuiltin bit 5), chKey, cch, ..., Name at 14
                    // (XLUnicodeStringNoCch).
                    let data = record.data;
                    let builtin = u16_at(data, 0)? & 0x0020 != 0;
                    let count = usize::from(*data.get(3).ok_or_else(truncated)?);
                    let name = match *data.get(14).ok_or_else(truncated)? {
                        0 => data
                            .get(15..15 + count)
                            .ok_or_else(truncated)?
                            .iter()
                            .map(|&byte| char::from(byte))
                            .collect::<String>(),
                        1 => {
                            let bytes = data.get(15..15 + count * 2).ok_or_else(truncated)?;
                            let units: Vec<u16> = bytes
                                .as_chunks::<2>()
                                .0
                                .iter()
                                .map(|pair| u16::from_le_bytes([pair[0], pair[1]]))
                                .collect();
                            String::from_utf16(&units).map_err(|_| truncated())?
                        }
                        _ => return Err(unsupported("invalid XLS defined name")),
                    };
                    // fProc (bit 3): the name calls a procedure, e.g. the
                    // hidden `_xlfn.` future-function names (2.2.2.3).
                    let procedure = u16_at(data, 0)? & 0x0008 != 0;
                    let name = if builtin {
                        super::super::names::builtin(&name, count)
                    } else {
                        (!name.is_empty()).then_some(name)
                    };
                    defined.push(name.map(|name| (name, procedure)));
                }
                _ => {}
            }
        }
        // XTI entries share the admitted SupBook name list. Cloning the list
        // per index creates an XTI × AddinUdf amplification from compact input.
        let books: Vec<_> = books
            .into_iter()
            .map(|names| names.map(std::rc::Rc::new))
            .collect();
        Ok(Self {
            xti_names: xtis
                .iter()
                .map(|book| books.get(usize::from(*book)).cloned().flatten())
                .collect(),
            names: defined,
            xtis: xtis
                .iter()
                .zip(&xti_tabs)
                .map(|(&book, &(first, last))| (book, first, last))
                .collect(),
            links,
            own_sheets: sheet_names,
            expanded: std::cell::Cell::default(),
        })
    }

    /// Counts text that is longer than the token it stands for against one
    /// budget for the workbook, before the text is copied: a name of up to
    /// 255 characters stands behind five bytes.
    fn charge(&self, bytes: usize) -> Result<(), String> {
        let expanded = self.expanded.get().saturating_add(bytes);
        if expanded > super::super::rich::MAX_MODEL_BYTES {
            return Err(crate::rejection::resource(
                "XLS formula text budget exceeded",
            ));
        }
        self.expanded.set(expanded);
        Ok(())
    }

    fn sheet(&self, xti: u16) -> Option<Sheets> {
        let &(book, first, last) = self.xtis.get(usize::from(xti))?;
        match self.links.get(usize::from(book))? {
            Book::Own => sheets(&self.own_sheets, None, first, last),
            Book::External(position, names) => sheets(names, Some(*position), first, last),
            Book::Addin | Book::Other => None,
        }
    }

    fn has_xti(&self, xti: u16) -> bool {
        usize::from(xti) < self.xtis.len()
    }

    /// A one-based Lbl index as the name the model defines it under.
    fn name(&self, index: u32) -> Option<(&str, bool)> {
        let index = usize::try_from(index).ok()?.checked_sub(1)?;
        let (name, procedure) = self.names.get(index)?.as_ref()?;
        Some((name.as_str(), *procedure))
    }

    fn addin(&self, xti: u16, index: u32) -> Option<&str> {
        let names = self.xti_names.get(usize::from(xti))?.as_ref()?;
        let name = names.get(usize::try_from(index).ok()?.checked_sub(1)?)?;
        Some(name.as_str())
    }
}

fn truncated() -> String {
    unsupported("truncated XLS conditional formatting formula")
}

/// What a 3-D reference through an XTI with tabs `first` and `last`
/// (2.5.172) of `names` writes before `!` (ECMA-376 18.17 formula grammar):
/// one sheet (`Data`) or a span (`First:Last`, in the stored order, since XTI
/// does not order its tabs), each prefixed with `[n]` for the n-th external
/// reference. A tab of -1 (a sheet that could not be found) makes the
/// reference `#REF!`. Another negative tab, or one outside `names`, has no
/// text, and is checked before `#REF!` is chosen.
fn sheets(names: &SheetNames, book: Option<usize>, first: u16, last: u16) -> Option<Sheets> {
    let tab = |tab: u16| -> Option<Option<&str>> {
        match tab {
            0xffff => Some(None),
            0x8000.. => None,
            _ => names.get(usize::from(tab)).map(Some),
        }
    };
    let (Some(first_name), Some(last_name)) = (tab(first)?, tab(last)?) else {
        return Some(Sheets::Missing);
    };
    if first_name.is_empty() || last_name.is_empty() {
        return None;
    }
    let book = book.map(|n| format!("[{n}]")).unwrap_or_default();
    let span = if first == last {
        first_name.to_string()
    } else {
        format!("{first_name}:{last_name}")
    };
    // The whole prefix is quoted when any sheet name needs it.
    let quote = needs_quotes(first_name) || needs_quotes(last_name);
    Some(Sheets::Prefix(if quote {
        format!("'{}{}'", book, span.replace('\'', "''"))
    } else {
        format!("{book}{span}")
    }))
}

/// Whether a sheet name is quoted as a formula prefix. Excel's own .xlsx
/// files leave names of letters (including CJK), digits, `_` and `.`
/// unquoted (`Name!$C$4`) and quote names with spaces (`'Two Words'!$C$4`);
/// a name that begins with a digit or reads as an A1 reference is quoted.
fn needs_quotes(name: &str) -> bool {
    let identifier = name
        .chars()
        .next()
        .is_some_and(|first| first.is_alphabetic() || first == '_')
        && name
            .chars()
            .all(|c| c.is_alphanumeric() || c == '_' || c == '.');
    let letters = name.chars().take_while(|c| c.is_ascii_alphabetic()).count();
    let cell_like = (1..=3).contains(&letters)
        && name.len() > letters
        && name[letters..].chars().all(|c| c.is_ascii_digit());
    !identifier || cell_like
}

/// Diagnostics of a well-framed formula this decompiler has no text for: a
/// token, name, reference or function outside its set. Every other failure
/// is a formula that cannot be read (truncated or malformed).
const WITHOUT_TEXT: [&str; 4] = [
    "unsupported XLS conditional formatting formula token",
    "unsupported XLS formula defined name",
    "unsupported XLS 3-D reference",
    "unsupported XLS conditional formatting add-in function",
];

/// Whether `error` is one of this module's "no text for this formula"
/// rejections rather than a framing error.
pub(in super::super) fn without_text(error: &str) -> bool {
    WITHOUT_TEXT
        .iter()
        .any(|site| error == unsupported(*site).as_str())
}

/// Whether `rgce` is a complete BIFF8 token program (MS-XLS 2.5.198.25 Ptg
/// sizes) whose operators find their operands and which leaves one value,
/// whatever it computes. A caller that passes over a formula
/// [`without_text`] first establishes this, so a truncated token or a
/// malformed expression behind the token the decompiler stopped at still
/// rejects. A token of unknown size, or a fixed-arity function outside the
/// function table (its operand count is unknown), or a token whose data
/// lies in the RgbExtra, is not established.
pub(in super::super) fn framed(rgce: &[u8]) -> bool {
    let mut at = 0usize;
    let mut depth = 0usize;
    while at < rgce.len() {
        let token = rgce[at];
        // (size, operands taken, values left)
        let (size, take, leave) = match token {
            0x03..=0x11 => (1, 2, 1),
            0x12..=0x15 => (1, 1, 1),
            0x16 => (1, 0, 1),
            0x17 => {
                let (Some(&count), Some(&high)) = (rgce.get(at + 1), rgce.get(at + 2)) else {
                    return false;
                };
                (
                    3 + usize::from(count) * if high & 1 != 0 { 2 } else { 1 },
                    0,
                    1,
                )
            }
            0x19 => match rgce.get(at + 1) {
                // PtgAttrChoose: a jump table of cOffset + 1 entries.
                Some(0x04) => {
                    let (Some(&low), Some(&high)) = (rgce.get(at + 2), rgce.get(at + 3)) else {
                        return false;
                    };
                    (
                        4 + 2 * (usize::from(u16::from_le_bytes([low, high])) + 1),
                        0,
                        0,
                    )
                }
                // PtgAttrSum.
                Some(0x10) => (4, 1, 1),
                Some(_) => (4, 0, 0),
                None => return false,
            },
            0x1c | 0x1d => (2, 0, 1),
            0x1e => (3, 0, 1),
            0x1f => (9, 0, 1),
            0x20..=0x7f => match token & 0x1f {
                // PtgArray and PtgMemArea take their data from the RgbExtra,
                // which only a complete decompilation reads, and the PtgMem
                // tokens state the size of the expression behind them.
                0x00 | 0x06..=0x09 => return false,
                0x01 => {
                    let (Some(&low), Some(&high)) = (rgce.get(at + 1), rgce.get(at + 2)) else {
                        return false;
                    };
                    match ftab::function(u16::from_le_bytes([low, high])) {
                        Some((_, Some(count))) => (3, usize::from(count), 1),
                        _ => return false,
                    }
                }
                0x02 => match rgce.get(at + 1) {
                    Some(&count) => (4, usize::from(count & 0x7f), 1),
                    None => return false,
                },
                0x03 | 0x04 | 0x0a | 0x0c => (5, 0, 1),
                0x05 | 0x0b | 0x0d => (9, 0, 1),
                0x19 | 0x1a | 0x1c => (7, 0, 1),
                0x1b | 0x1d => (11, 0, 1),
                _ => return false,
            },
            _ => return false,
        };
        if depth < take {
            return false;
        }
        depth = depth - take + leave;
        at += size;
    }
    at == rgce.len() && depth == 1
}

fn reject() -> String {
    unsupported(WITHOUT_TEXT[0])
}

/// Longest formula text of Excel, 8,192 characters, in UTF-8.
const LONG_TEXT: usize = 8_192 * 3;

/// Operator precedence is carried by the token order and explicit PtgParen,
/// so text is built without inserting parentheses.
enum Item {
    Text(String),
    /// A PtgName defined name: an operand, or the target of a call.
    Name(String),
    /// A PtgNameX add-in function name, valid only as a UDF call target.
    Function(String),
    /// A union of references (`A1,B2`), written bare only where a comma
    /// cannot read as an argument separator: as a formula, inside
    /// parentheses, or as an operand of another union. Elsewhere it is
    /// parenthesized, as Excel writes it (ECMA-376 18.17.2.5: the union
    /// operator in a function argument needs parentheses).
    Union(String),
    /// An intersection (`A1:B2 B1:C3`), parenthesized as an operand of a
    /// range, whose colon binds more tightly.
    Isect(String),
}

impl Item {
    fn len(&self) -> usize {
        match self {
            Item::Text(text)
            | Item::Name(text)
            | Item::Function(text)
            | Item::Union(text)
            | Item::Isect(text) => text.len(),
        }
    }

    /// Writes `space` before the item's text.
    fn prefix(&mut self, space: &str) {
        match self {
            Item::Text(text)
            | Item::Name(text)
            | Item::Function(text)
            | Item::Union(text)
            | Item::Isect(text) => text.insert_str(0, space),
        }
    }
}

/// Column letters for a zero-based column (at most 0xFF in BIFF8).
fn column(index: u16) -> String {
    let mut index = u32::from(index) + 1;
    let mut letters = Vec::new();
    while index > 0 {
        let rem = (index - 1) % 26;
        letters.push(char::from(b'A' + rem as u8));
        index = (index - 1) / 26;
    }
    letters.iter().rev().collect()
}

/// One end of a reference. `relative_offsets` selects RgceLocRel semantics.
fn cell(row: u16, col: u16, anchor: (u16, u16), relative_offsets: bool) -> String {
    let row_relative = col & 0x8000 != 0;
    let col_relative = col & 0x4000 != 0;
    let col = col & 0x3fff;
    let (row, col) = if relative_offsets {
        (
            if row_relative {
                anchor.0.wrapping_add(row)
            } else {
                row
            },
            if col_relative {
                (anchor.1.wrapping_add(col)) & 0x00ff
            } else {
                col
            },
        )
    } else {
        (row, col)
    };
    format!(
        "{}{}{}{}",
        if col_relative { "" } else { "$" },
        column(col),
        if row_relative { "" } else { "$" },
        u32::from(row) + 1
    )
}

/// An area as text; an area spanning every BIFF8 column (0..=0xFF) or row
/// (0..=0xFFFF) with absolute bounds is written as a whole-row or
/// whole-column range, as Excel writes it in SpreadsheetML (observed:
/// `$A$3:$IV$3` is saved as `$3:$3` and `$C$1:$C$65536` as `$C:$C`).
fn area_text(
    rows: (u16, u16),
    cols: (u16, u16),
    anchor: (u16, u16),
    relative_offsets: bool,
) -> String {
    let col_absolute = cols.0 & 0x4000 == 0 && cols.1 & 0x4000 == 0;
    let row_absolute = cols.0 & 0x8000 == 0 && cols.1 & 0x8000 == 0;
    if col_absolute && cols.0 & 0x3fff == 0 && cols.1 & 0x3fff == 0xff {
        let row = |row: u16, col: u16| {
            let relative = col & 0x8000 != 0;
            let row = if relative && relative_offsets {
                anchor.0.wrapping_add(row)
            } else {
                row
            };
            format!("{}{}", if relative { "" } else { "$" }, u32::from(row) + 1)
        };
        return format!("{}:{}", row(rows.0, cols.0), row(rows.1, cols.1));
    }
    if row_absolute && rows.0 == 0 && rows.1 == 0xffff {
        let col = |col: u16| {
            let relative = col & 0x4000 != 0;
            let index = if relative && relative_offsets {
                anchor.1.wrapping_add(col & 0x3fff) & 0x00ff
            } else {
                col & 0x3fff
            };
            format!("{}{}", if relative { "" } else { "$" }, column(index))
        };
        return format!("{}:{}", col(cols.0), col(cols.1));
    }
    format!(
        "{}:{}",
        cell(rows.0, cols.0, anchor, relative_offsets),
        cell(rows.1, cols.1, anchor, relative_offsets)
    )
}

/// ECMA-376 18.17.2.x number literal: the shortest round-trip decimal.
fn number(value: f64) -> Result<String, String> {
    if !value.is_finite() {
        return Err(unsupported("invalid XLS conditional formatting number"));
    }
    // Very large or small magnitudes use SpreadsheetML's exponent form
    // (observed: a 9.99E+307 lookup value is saved in that form).
    let magnitude = value.abs();
    if magnitude != 0.0 && !(1e-7..1e21).contains(&magnitude) {
        let text = format!("{value:e}");
        let (mantissa, exponent) = text.split_once('e').expect("exponent form");
        let exponent: i32 = exponent.parse().expect("exponent");
        return Ok(format!(
            "{mantissa}E{}{}",
            if exponent < 0 { '-' } else { '+' },
            exponent.abs()
        ));
    }
    Ok(format!("{value}"))
}

/// Decompile a CFParsedFormulaNoCCE for a rule anchored at `anchor`
/// (zero-based row, column).
pub(in super::super) fn decompile(
    rgce: &[u8],
    anchor: (u16, u16),
    externs: &Externs,
) -> Result<String, String> {
    decompile_with(rgce, &[], anchor, externs, false)
}

/// Decompile a NameParsedFormula (2.5.198.21): its 3-D references are
/// RgceLocRel (2.5.198.85), which SpreadsheetML writes relative to A1;
/// `extra` is the RgbExtra (2.5.198.103) holding array constants.
pub(in super::super) fn decompile_name(
    rgce: &[u8],
    extra: &[u8],
    externs: &Externs,
) -> Result<(String, usize), String> {
    let mut used = 0;
    let text = decompile_inner(rgce, extra, &mut used, (0, 0), externs, true)?;
    Ok((text, used))
}

/// Decompile a parsed formula with its RgbExtra (cell, shared and array
/// formulas), relative to the cell `anchor`.
pub(in super::super) fn decompile_cell(
    rgce: &[u8],
    extra: &[u8],
    anchor: (u16, u16),
    externs: &Externs,
) -> Result<String, String> {
    decompile_with(rgce, extra, anchor, externs, false)
}

fn decompile_with(
    rgce: &[u8],
    extra: &[u8],
    anchor: (u16, u16),
    externs: &Externs,
    name: bool,
) -> Result<String, String> {
    let mut used = 0;
    let text = decompile_inner(rgce, extra, &mut used, anchor, externs, name)?;
    if used != extra.len() {
        // RgbExtra the formula does not use is not part of it.
        return Err(malformed());
    }
    Ok(text)
}

/// PtgExtraArray (2.5.198.59) at `extra[*used..]` as an ECMA-376
/// 18.17.2 array constant: columns separated by `,`, rows by `;`.
fn array(extra: &[u8], used: &mut usize) -> Result<String, String> {
    let mut at = *used;
    let cols = usize::from(*extra.get(at).ok_or_else(truncated)?) + 1;
    let rows = usize::from(u16_at(extra, at + 1)?) + 1;
    at += 3;
    let mut text = String::from("{");
    for row in 0..rows {
        if row > 0 {
            text.push(';');
        }
        for col in 0..cols {
            if col > 0 {
                text.push(',');
            }
            // SerAr (2.5.198.112).
            match *extra.get(at).ok_or_else(truncated)? {
                0x00 => at += 9,
                0x01 => {
                    text.push_str(&number(f64_at(extra, at + 1)?)?);
                    at += 9;
                }
                0x02 => {
                    let count = usize::from(u16_at(extra, at + 1)?);
                    let (value, size) = match *extra.get(at + 3).ok_or_else(truncated)? {
                        0 => (
                            extra
                                .get(at + 4..at + 4 + count)
                                .ok_or_else(truncated)?
                                .iter()
                                .map(|&byte| char::from(byte))
                                .collect::<String>(),
                            count,
                        ),
                        1 => {
                            let bytes = extra
                                .get(at + 4..at + 4 + count * 2)
                                .ok_or_else(truncated)?;
                            let units: Vec<u16> = bytes
                                .as_chunks::<2>()
                                .0
                                .iter()
                                .map(|pair| u16::from_le_bytes([pair[0], pair[1]]))
                                .collect();
                            (
                                String::from_utf16(&units).map_err(|_| truncated())?,
                                count * 2,
                            )
                        }
                        _ => return Err(reject()),
                    };
                    text.push_str(&format!("\"{}\"", value.replace('"', "\"\"")));
                    at += 4 + size;
                }
                0x04 => {
                    text.push_str(if *extra.get(at + 1).ok_or_else(truncated)? != 0 {
                        "TRUE"
                    } else {
                        "FALSE"
                    });
                    at += 9;
                }
                _ => return Err(reject()),
            }
        }
    }
    text.push('}');
    *used = at;
    Ok(text)
}

fn decompile_inner(
    rgce: &[u8],
    extra: &[u8],
    used: &mut usize,
    anchor: (u16, u16),
    externs: &Externs,
    name: bool,
) -> Result<String, String> {
    let mut stack: Vec<Item> = Vec::new();
    let mut space = String::new();
    let mut at = 0;
    let pop = |stack: &mut Vec<Item>| -> Result<String, String> {
        match stack.pop() {
            Some(Item::Text(text) | Item::Name(text) | Item::Isect(text)) => Ok(text),
            Some(Item::Union(text)) => Ok(format!("({text})")),
            Some(Item::Function(_)) => Err(reject()),
            // An operator without its operand is not a formula.
            None => Err(malformed()),
        }
    };
    // An operand where a union is written bare.
    let bare = |stack: &mut Vec<Item>| -> Result<String, String> {
        match stack.pop() {
            Some(Item::Union(text)) => Ok(text),
            other => {
                stack.extend(other);
                pop(stack)
            }
        }
    };
    // An operand of a range: a union or an intersection is parenthesized,
    // and so is a defined name, which before a colon would read as the
    // first sheet of a 3-D span (`Start:Other!A1`).
    let tight = |stack: &mut Vec<Item>| -> Result<String, String> {
        match stack.pop() {
            Some(Item::Isect(text) | Item::Name(text)) => Ok(format!("({text})")),
            other => {
                stack.extend(other);
                pop(stack)
            }
        }
    };
    // Spaces before a mem token, written before the expression it caches
    // once that expression ends: (end offset, stack depth at its start).
    let mut leading: Vec<(usize, usize, String)> = Vec::new();
    let lead = |leading: &mut Vec<(usize, usize, String)>, stack: &mut Vec<Item>, at: usize| {
        while let Some((end, depth, space)) = leading.pop_if(|(end, ..)| *end <= at) {
            // A cce that does not end at a token, or an expression that
            // does not leave one value, keeps no spaces.
            if end == at && stack.len() == depth + 1 {
                if let Some(item) = stack.last_mut() {
                    item.prefix(&space);
                }
            }
        }
    };
    while at < rgce.len() {
        lead(&mut leading, &mut stack, at);
        // Each operator copies its operands. That is charged only for text
        // no formula of Excel reaches, so that a chain of operators over
        // such text ends early and other formulas pay for names alone.
        if let Some(item) = stack.last() {
            externs.charge(item.len().saturating_sub(LONG_TEXT))?;
        }
        let token = rgce[at];
        let pending = std::mem::take(&mut space);
        match token {
            0x03..=0x0e => {
                let right = pop(&mut stack)?;
                let left = pop(&mut stack)?;
                let op = [
                    "+", "-", "*", "/", "^", "&", "<", "<=", "=", ">=", ">", "<>",
                ][usize::from(token - 0x03)];
                stack.push(Item::Text(format!("{left}{pending}{op}{right}")));
                at += 1;
            }
            // PtgIsect, PtgUnion, PtgRange (2.5.198.62, .104, .83): the
            // reference operators, written as a space, a comma and a colon.
            0x0f => {
                let right = pop(&mut stack)?;
                let left = pop(&mut stack)?;
                stack.push(Item::Isect(format!("{left}{pending} {right}")));
                at += 1;
            }
            0x11 => {
                let mut right = tight(&mut stack)?;
                let mut left = tight(&mut stack)?;
                // Beside a sheet-qualified operand, a colon would join the
                // two into one qualified area (`Other!A1:B2`) or a sheet span
                // (`A1:Other!B2`): both operands are then parenthesized.
                if left.contains('!') || right.contains('!') {
                    left = format!("({left})");
                    right = format!("({right})");
                }
                stack.push(Item::Text(format!("{left}{pending}:{right}")));
                at += 1;
            }
            0x10 => {
                let right = bare(&mut stack)?;
                let left = bare(&mut stack)?;
                stack.push(Item::Union(format!("{left}{pending},{right}")));
                at += 1;
            }
            0x12 | 0x13 => {
                let value = pop(&mut stack)?;
                let op = if token == 0x12 { "+" } else { "-" };
                stack.push(Item::Text(format!("{pending}{op}{value}")));
                at += 1;
            }
            0x14 => {
                let value = pop(&mut stack)?;
                stack.push(Item::Text(format!("{value}{pending}%")));
                at += 1;
            }
            0x15 => {
                let value = bare(&mut stack)?;
                stack.push(Item::Text(format!("{pending}({value})")));
                at += 1;
            }
            0x16 => {
                stack.push(Item::Text(pending));
                at += 1;
            }
            0x17 => {
                // PtgStr: ShortXLUnicodeString.
                let count = usize::from(*rgce.get(at + 1).ok_or_else(truncated)?);
                let high = *rgce.get(at + 2).ok_or_else(truncated)?;
                let (text, size) = match high {
                    0 => (
                        rgce.get(at + 3..at + 3 + count)
                            .ok_or_else(truncated)?
                            .iter()
                            .map(|&byte| char::from(byte))
                            .collect::<String>(),
                        count,
                    ),
                    1 => {
                        let bytes = rgce.get(at + 3..at + 3 + count * 2).ok_or_else(truncated)?;
                        let units: Vec<u16> = bytes
                            .as_chunks::<2>()
                            .0
                            .iter()
                            .map(|pair| u16::from_le_bytes([pair[0], pair[1]]))
                            .collect();
                        (
                            String::from_utf16(&units).map_err(|_| truncated())?,
                            count * 2,
                        )
                    }
                    _ => return Err(reject()),
                };
                stack.push(Item::Text(format!(
                    "{pending}\"{}\"",
                    text.replace('"', "\"\"")
                )));
                at += 3 + size;
            }
            0x19 => {
                // PtgAttr family (2.5.198.33ff).
                let kind = *rgce.get(at + 1).ok_or_else(truncated)?;
                match kind {
                    // PtgAttrSemi: volatile marker, no text.
                    0x01 => at += 4,
                    // PtgAttrIf / PtgAttrGoto: evaluation jumps, no text.
                    0x02 | 0x08 => at += 4,
                    // PtgAttrChoose: jump table of cOffset + 1 entries.
                    0x04 => {
                        let count = usize::from(u16_at(rgce, at + 2)?);
                        at += 4 + 2 * (count + 1);
                    }
                    // PtgAttrSum: SUM of the operand on the stack.
                    0x10 => {
                        let value = pop(&mut stack)?;
                        stack.push(Item::Text(format!("{pending}SUM({value})")));
                        at += 4;
                    }
                    // PtgAttrSpace type 0 (spaces before the next token) and
                    // type 2 (spaces before an opening parenthesis); both
                    // precede the next token's own text.
                    0x40 => {
                        let kind = *rgce.get(at + 2).ok_or_else(truncated)?;
                        let count = usize::from(*rgce.get(at + 3).ok_or_else(truncated)?);
                        if !matches!(kind, 0x00 | 0x02) {
                            return Err(reject());
                        }
                        externs.charge(pending.len() + count)?;
                        space = format!("{pending}{}", " ".repeat(count));
                        at += 4;
                    }
                    _ => return Err(reject()),
                }
            }
            0x1c => {
                let error = match *rgce.get(at + 1).ok_or_else(truncated)? {
                    0x00 => "#NULL!",
                    0x07 => "#DIV/0!",
                    0x0f => "#VALUE!",
                    0x17 => "#REF!",
                    0x1d => "#NAME?",
                    0x24 => "#NUM!",
                    0x2a => "#N/A",
                    _ => return Err(reject()),
                };
                stack.push(Item::Text(format!("{pending}{error}")));
                at += 2;
            }
            0x1d => {
                let value = *rgce.get(at + 1).ok_or_else(truncated)?;
                stack.push(Item::Text(format!(
                    "{pending}{}",
                    if value != 0 { "TRUE" } else { "FALSE" }
                )));
                at += 2;
            }
            0x1e => {
                stack.push(Item::Text(format!("{pending}{}", u16_at(rgce, at + 1)?)));
                at += 3;
            }
            0x1f => {
                stack.push(Item::Text(format!(
                    "{pending}{}",
                    number(f64_at(rgce, at + 1)?)?
                )));
                at += 9;
            }
            0x20..=0x7f => match token & 0x1f {
                // PtgFunc: fixed argument count from Ftab.
                0x01 => {
                    let (name, count) = ftab::function(u16_at(rgce, at + 1)?).ok_or_else(reject)?;
                    let count = count.ok_or_else(reject)?;
                    let call = call(&mut stack, name, usize::from(count), &pending)?;
                    stack.push(Item::Text(call));
                    at += 3;
                }
                // PtgFuncVar: explicit count; tab 0x00FF calls the function
                // named by the first argument (a PtgNameX add-in name).
                0x02 => {
                    let count = usize::from(*rgce.get(at + 1).ok_or_else(truncated)? & 0x7f);
                    let tab = u16_at(rgce, at + 2)?;
                    if tab & 0x8000 != 0 {
                        return Err(reject());
                    }
                    let text = if tab == 0x00ff {
                        let arguments =
                            arguments(&mut stack, count.checked_sub(1).ok_or_else(malformed)?)?;
                        // The callee is normally a function name; Excel also
                        // stores a call whose callee is a cell reference (a
                        // function unknown to BIFF8) and writes it as, for
                        // example, `B11(...)` in its .xlsx counterpart. A
                        // defined name is the callee of a user-defined
                        // function (a VBA or XLL function, or one that no
                        // longer exists: Excel then shows `#NAME?` and a
                        // conditional format with it never applies).
                        let name = match stack.pop() {
                            Some(Item::Function(name) | Item::Name(name)) => name,
                            Some(Item::Text(reference)) if is_reference(&reference) => reference,
                            _ => return Err(reject()),
                        };
                        format!("{pending}{name}({})", arguments.join(","))
                    } else {
                        let (name, _) = ftab::function(tab).ok_or_else(reject)?;
                        call(&mut stack, name, count, &pending)?
                    };
                    stack.push(Item::Text(text));
                    at += 4;
                }
                // PtgRef / PtgRefN.
                0x04 | 0x0c => {
                    let text = cell(
                        u16_at(rgce, at + 1)?,
                        u16_at(rgce, at + 3)?,
                        anchor,
                        token & 0x1f == 0x0c,
                    );
                    stack.push(Item::Text(format!("{pending}{text}")));
                    at += 5;
                }
                // PtgArea / PtgAreaN.
                0x05 | 0x0d => {
                    let relative = token & 0x1f == 0x0d;
                    let text = area_text(
                        (u16_at(rgce, at + 1)?, u16_at(rgce, at + 3)?),
                        (u16_at(rgce, at + 5)?, u16_at(rgce, at + 7)?),
                        anchor,
                        relative,
                    );
                    stack.push(Item::Text(format!("{pending}{text}")));
                    at += 9;
                }
                // PtgMemArea, PtgMemErr, PtgMemNoMem and PtgMemFunc
                // (2.5.198.70-73): a mem token caches the result of the
                // binary-reference-expression its cce bytes follow with
                // (2.2.2.1 mem-area-expression). The expression writes the
                // text; the token itself writes none, and a space before it
                // stays with what follows. A PtgMemArea's cached range is the
                // next PtgExtraMem of the RgbExtra (2.5.198.104): count, then
                // count Ref8U.
                0x06..=0x09 => {
                    let size = if token & 0x1f == 0x09 { 3 } else { 7 };
                    let cce = rgce.get(at + size - 2..at + size).ok_or_else(truncated)?;
                    let cce = usize::from(u16::from_le_bytes([cce[0], cce[1]]));
                    if token & 0x1f == 0x06 {
                        let count = usize::from(u16_at(extra, *used)?);
                        let end = *used + 2 + count * 8;
                        extra.get(*used..end).ok_or_else(truncated)?;
                        *used = end;
                    }
                    if !pending.is_empty() {
                        leading.push((at + size + cce, stack.len(), pending));
                    }
                    at += size;
                }
                // PtgArray (2.5.198.32): its values are the next
                // PtgExtraArray of the RgbExtra.
                0x00 => {
                    rgce.get(at + 1..at + 8).ok_or_else(truncated)?;
                    let text = array(extra, used)?;
                    stack.push(Item::Text(format!("{pending}{text}")));
                    at += 8;
                }
                // PtgRef3d / PtgArea3d (2.5.198.85 / 2.5.198.27): sheets of
                // this or an external workbook. A sheet that could not be
                // found reads as #REF!, as a PtgRefErr3d does.
                0x1a | 0x1b => {
                    let size = if token & 0x1f == 0x1a { 7 } else { 11 };
                    rgce.get(at + 1..at + size).ok_or_else(truncated)?;
                    let sheets = externs
                        .sheet(u16_at(rgce, at + 1)?)
                        .ok_or_else(|| unsupported(WITHOUT_TEXT[2]))?;
                    let text = match sheets {
                        Sheets::Missing => "#REF!".to_string(),
                        Sheets::Prefix(prefix) if size == 7 => {
                            externs.charge(prefix.len())?;
                            let text =
                                cell(u16_at(rgce, at + 3)?, u16_at(rgce, at + 5)?, anchor, name);
                            format!("{prefix}!{text}")
                        }
                        Sheets::Prefix(prefix) => {
                            externs.charge(prefix.len())?;
                            let text = area_text(
                                (u16_at(rgce, at + 3)?, u16_at(rgce, at + 5)?),
                                (u16_at(rgce, at + 7)?, u16_at(rgce, at + 9)?),
                                anchor,
                                name,
                            );
                            format!("{prefix}!{text}")
                        }
                    };
                    stack.push(Item::Text(format!("{pending}{text}")));
                    at += size;
                }
                // PtgName (2.5.198.76): a defined name, written by name as
                // in SpreadsheetML (observed with a data-validation list
                // naming a defined range). A built-in name is written as the
                // model defines it (`_xlnm.Print_Area`), so the renderer
                // resolves it.
                0x03 => {
                    let (name, procedure) = externs
                        .name(u32_at(rgce, at + 1)?)
                        .ok_or_else(|| unsupported(WITHOUT_TEXT[1]))?;
                    externs.charge(name.len())?;
                    if procedure {
                        // A future function called through PtgFuncVar 0x00FF
                        // (MS-XLS 2.2.2.3): functions ECMA-376 predefines
                        // are written without the `_xlfn.` prefix, later
                        // ones keep it, as SpreadsheetML does.
                        let function = name
                            .strip_prefix("_xlfn.")
                            .filter(|base| ECMA_FUTURE.contains(base))
                            .unwrap_or(name);
                        if !pending.is_empty() || !name.starts_with("_xlfn.") {
                            return Err(reject());
                        }
                        stack.push(Item::Function(function.to_string()));
                    } else {
                        stack.push(Item::Name(format!("{pending}{name}")));
                    }
                    at += 5;
                }
                // PtgRefErr / PtgAreaErr: #REF!, whose payload MUST be
                // ignored. Observed: CF12 rules whose PtgRefErr keeps a
                // relative (0, -1) payload are printed as a cell reference in
                // Excel's .xlsx counterpart, but Excel's own PDF of the .xls
                // shows those rules never apply, matching #REF!.
                0x0a => {
                    rgce.get(at + 1..at + 5).ok_or_else(truncated)?;
                    stack.push(Item::Text(format!("{pending}#REF!")));
                    at += 5;
                }
                0x0b => {
                    rgce.get(at + 1..at + 9).ok_or_else(truncated)?;
                    stack.push(Item::Text(format!("{pending}#REF!")));
                    at += 9;
                }
                // PtgRefErr3d / PtgAreaErr3d (MS-XLS 2.5.198.87 / 2.5.198.30):
                // #REF! for a deleted or invalid 3-D reference. The value is
                // #REF! whichever sheets ixti names, so it is not resolved;
                // an ixti that is neither an XTI entry nor the 0xFFFF
                // sentinel is ignored rather than rejecting the formula, and
                // the unused coordinate bytes must exist.
                0x1c | 0x1d => {
                    let size = if token & 0x1f == 0x1c { 7 } else { 11 };
                    rgce.get(at + 1..at + size).ok_or_else(truncated)?;
                    let ixti = u16_at(rgce, at + 1)?;
                    if ixti != 0xffff && !externs.has_xti(ixti) {
                        crate::rejection::ignored_value(
                            "XLS 3-D error reference outside ExternSheet",
                        );
                    }
                    stack.push(Item::Text(format!("{pending}#REF!")));
                    at += size;
                }
                // PtgNameX: CFParsedFormulaNoCCE excludes it, yet Excel
                // stores Analysis ToolPak calls in CF formulas this way
                // (sample corpus: EOMONTH, written as EOMONTH(...) in the
                // Excel-saved .xlsx). Only those predefined names resolve.
                0x19 => {
                    let name = externs
                        .addin(u16_at(rgce, at + 1)?, u32_at(rgce, at + 3)?)
                        .filter(|name| TOOLPAK.contains(name))
                        .ok_or_else(|| unsupported(WITHOUT_TEXT[3]))?;
                    if !pending.is_empty() {
                        return Err(reject());
                    }
                    stack.push(Item::Function(name.to_string()));
                    at += 7;
                }
                _ => return Err(reject()),
            },
            _ => return Err(reject()),
        }
    }
    lead(&mut leading, &mut stack, at);
    // The last token must end where the program does: a token whose
    // payload the branch above does not read (an attribute, an error
    // reference) may not run past it.
    if at != rgce.len() {
        return Err(truncated());
    }
    if !space.is_empty() {
        return Err(reject());
    }
    match (stack.pop(), stack.is_empty()) {
        (
            Some(Item::Text(text) | Item::Name(text) | Item::Union(text) | Item::Isect(text)),
            true,
        ) => Ok(text),
        _ => Err(malformed()),
    }
}

/// A token program whose operands and operators do not form one expression.
fn malformed() -> String {
    unsupported("malformed XLS conditional formatting formula")
}

/// A single A1 cell reference as the decompiler writes it.
fn is_reference(text: &str) -> bool {
    let body = text.trim_start_matches('$');
    let letters = body.chars().take_while(|c| c.is_ascii_uppercase()).count();
    let rest = body[letters..].trim_start_matches('$');
    (1..=3).contains(&letters) && !rest.is_empty() && rest.chars().all(|c| c.is_ascii_digit())
}

fn arguments(stack: &mut Vec<Item>, count: usize) -> Result<Vec<String>, String> {
    let start = stack.len().checked_sub(count).ok_or_else(malformed)?;
    stack
        .drain(start..)
        .map(|item| match item {
            Item::Text(text) | Item::Name(text) | Item::Isect(text) => Ok(text),
            Item::Union(text) => Ok(format!("({text})")),
            Item::Function(_) => Err(reject()),
        })
        .collect()
}

fn call(stack: &mut Vec<Item>, name: &str, count: usize, pending: &str) -> Result<String, String> {
    let arguments = arguments(stack, count)?;
    Ok(format!("{pending}{name}({})", arguments.join(",")))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn record(kind: u16, data: &[u8]) -> Record<'_> {
        Record {
            kind,
            offset: 0,
            data,
        }
    }

    /// BoundSheet8 with a compressed name.
    fn boundsheet(name: &str) -> Vec<u8> {
        let mut data = vec![0, 0, 0, 0, 0, 0, name.len() as u8, 0];
        data.extend(name.bytes());
        data
    }

    /// An external-workbook SupBook: ctab, cch, virtPath, rgst.
    fn external(path: &str, sheets: &[&str]) -> Vec<u8> {
        let mut data = (sheets.len() as u16).to_le_bytes().to_vec();
        data.extend((path.len() as u16).to_le_bytes());
        data.push(0);
        data.extend(path.bytes());
        for sheet in sheets {
            data.extend((sheet.len() as u16).to_le_bytes());
            data.push(0);
            data.extend(sheet.bytes());
        }
        data
    }

    fn externsheet(xtis: &[(u16, u16, u16)]) -> Vec<u8> {
        let mut data = (xtis.len() as u16).to_le_bytes().to_vec();
        for (book, first, last) in xtis {
            for value in [book, first, last] {
                data.extend(value.to_le_bytes());
            }
        }
        data
    }

    /// `=Ref3d(xti, C3)` through `xtis` of a workbook with sheets `One`,
    /// `Two Words` and `Three`, an own SupBook, a DDE link and an external
    /// workbook.
    fn three_d(xtis: &[(u16, u16, u16)], xti: u16, area: bool) -> Result<String, String> {
        let sheets = ["One", "Two Words", "Three"].map(boundsheet);
        let own = [3u8, 0, 0x01, 0x04];
        let dde = external("Excel\u{3}Sheet", &[]);
        let book = external("\u{1}Other.xls", &["Data", "A1"]);
        let table = externsheet(xtis);
        let records = [
            record(0x0085, &sheets[0]),
            record(0x0085, &sheets[1]),
            record(0x0085, &sheets[2]),
            record(0x01ae, &own),
            record(0x01ae, &dde),
            record(0x01ae, &book),
            record(0x0017, &table),
        ];
        let externs = Externs::parse(&records)?;
        let mut rgce = vec![if area { 0x3b } else { 0x3a }];
        rgce.extend(xti.to_le_bytes());
        if area {
            rgce.extend([2, 0, 3, 0, 2, 0, 3, 0]);
        } else {
            rgce.extend([2, 0, 2, 0]);
        }
        decompile(&rgce, (0, 0), &externs)
    }

    #[test]
    fn writes_three_d_references_to_spans_external_and_missing_sheets() {
        let xtis = [
            (0, 0, 0),
            (0, 0, 2),
            (0, 1, 2),
            (0, 0xffff, 0xffff),
            (2, 0, 0),
            (2, 0, 1),
            (2, 0xffff, 0xffff),
            (0, 2, 1),
            (0, 0, 3),
            (1, 0, 0),
        ];
        let text = |xti| three_d(&xtis, xti, false);
        assert_eq!(text(0).unwrap(), "One!$C$3");
        assert_eq!(text(1).unwrap(), "One:Three!$C$3");
        assert_eq!(text(2).unwrap(), "'Two Words:Three'!$C$3");
        assert_eq!(text(3).unwrap(), "#REF!");
        // The DDE link before it is the first external reference.
        assert_eq!(text(4).unwrap(), "[2]Data!$C$3");
        assert_eq!(text(5).unwrap(), "'[2]Data:A1'!$C$3");
        assert_eq!(text(6).unwrap(), "#REF!");
        assert_eq!(three_d(&xtis, 1, true).unwrap(), "One:Three!$C$3:$D$4");
        // XTI does not order its tabs: a reversed span keeps its order.
        assert_eq!(text(7).unwrap(), "'Three:Two Words'!$C$3");
        // A tab past the sheets, a DDE link and an XTI past the table have
        // no text.
        for xti in [8, 9, 10] {
            assert_eq!(text(xti).unwrap_err(), unsupported(WITHOUT_TEXT[2]));
        }
        // A negative tab other than -1 is invalid, even beside a missing
        // sheet, and so is a tab past the sheets beside one.
        for tabs in [
            (0x8000, 0x8000),
            (0x8000, 0xffff),
            (0xffff, 0x8000),
            (0xffff, 9),
        ] {
            assert!(
                three_d(&[(0, tabs.0, tabs.1)], 0, false).is_err(),
                "{tabs:?}"
            );
        }
        // A missing sheet needs the whole token.
        let table = externsheet(&[(0, 0xffff, 0xffff)]);
        let records = [record(0x01ae, &[3, 0, 1, 4]), record(0x0017, &table)];
        let externs = Externs::parse(&records).unwrap();
        let cut = [0x3b, 0, 0, 0, 0, 0];
        assert_eq!(decompile(&cut, (0, 0), &externs).unwrap_err(), truncated());
    }

    #[test]
    fn writes_reference_operators() {
        let externs = Externs::default();
        let a1 = [0x44, 0, 0, 0, 0];
        let b2 = [0x44, 1, 0, 1, 0];
        let c3 = [0x44, 2, 0, 2, 0];
        let program = |parts: &[&[u8]]| parts.concat();
        let text = |rgce: Vec<u8>| decompile(&rgce, (0, 0), &externs).unwrap();
        assert_eq!(text(program(&[&a1, &b2, &[0x11]])), "$A$1:$B$2");
        assert_eq!(text(program(&[&a1, &b2, &[0x0f]])), "$A$1 $B$2");
        // A union: bare as the formula, in parentheses and in a union.
        assert_eq!(
            text(program(&[&a1, &b2, &[0x10], &c3, &[0x10]])),
            "$A$1,$B$2,$C$3"
        );
        assert_eq!(text(program(&[&a1, &b2, &[0x10, 0x15]])), "($A$1,$B$2)");
        // As a function argument or an intersect operand it is parenthesized.
        // PtgFuncVar SUM (0x0004), one argument.
        assert_eq!(
            text(program(&[&a1, &b2, &[0x10, 0x42, 1, 4, 0]])),
            "SUM(($A$1,$B$2))"
        );
        assert_eq!(
            text(program(&[&a1, &b2, &[0x10], &c3, &[0x0f]])),
            "($A$1,$B$2) $C$3"
        );
        // An intersection or union as a range operand is parenthesized.
        assert_eq!(
            text(program(&[&a1, &b2, &[0x0f], &c3, &[0x11]])),
            "($A$1 $B$2):$C$3"
        );
        assert_eq!(
            text(program(&[&a1, &b2, &[0x10], &c3, &[0x11]])),
            "($A$1,$B$2):$C$3"
        );
        assert_eq!(
            text(program(&[&a1, &b2, &[0x11], &c3, &[0x0f]])),
            "$A$1:$B$2 $C$3"
        );
        // A defined name as a range operand cannot read as a sheet span.
        let mut named_externs = Externs::default();
        named_externs.names.push(Some(("Start".to_string(), false)));
        let named = [&[0x23, 1, 0, 0, 0][..], &a1, &[0x11]].concat();
        assert_eq!(
            decompile(&named, (0, 0), &named_externs).unwrap(),
            "(Start):$A$1"
        );
        // Nor a range beside a sheet-qualified operand as one area or a span.
        let sheets = Externs {
            links: vec![Book::Own],
            own_sheets: {
                let mut sheets = SheetNames::default();
                sheets.push("Other");
                sheets
            },
            xtis: vec![(0, 0, 0)],
            ..Externs::default()
        };
        let other = [0x3a, 0, 0, 0, 0, 0, 0];
        for (rgce, expected) in [
            ([&other[..], &b2, &[0x11]].concat(), "(Other!$A$1):($B$2)"),
            ([&b2[..], &other, &[0x11]].concat(), "($B$2):(Other!$A$1)"),
        ] {
            assert_eq!(decompile(&rgce, (0, 0), &sheets).unwrap(), expected);
        }
        // Written by Excel: PtgMemFunc around the union, then PtgParen.
        assert_eq!(
            text(program(&[
                &[0x29, 11, 0],
                &a1,
                &b2,
                &[0x10, 0x15, 0x42, 1, 4, 0]
            ])),
            "SUM(($A$1,$B$2))"
        );
    }

    #[test]
    fn mem_tokens_write_only_the_expression_they_cache() {
        let externs = Externs::default();
        // PtgRef $C$3 (absolute).
        let reference = [0x24, 2, 0, 2, 0];
        let wrap = |head: &[u8]| {
            let mut rgce = head.to_vec();
            rgce.extend(reference);
            rgce
        };
        // PtgMemFunc, PtgMemErr, PtgMemNoMem: no RgbExtra.
        for head in [
            &[0x29, 5, 0][..],
            &[0x47, 0x17, 0, 0, 0, 5, 0],
            &[0x28, 0, 0, 0, 0, 5, 0],
        ] {
            assert_eq!(
                decompile(&wrap(head), (0, 0), &externs).unwrap(),
                "$C$3",
                "{head:?}"
            );
        }
        // A space before the token stays with the expression.
        let mut spaced = vec![0x19, 0x40, 0, 1];
        spaced.extend(wrap(&[0x29, 5, 0]));
        assert_eq!(decompile(&spaced, (0, 0), &externs).unwrap(), " $C$3");
        // ... before the whole expression, even one that ends in parentheses.
        let mut grouped = vec![0x19, 0x40, 0, 2, 0x29, 6, 0];
        grouped.extend(reference);
        grouped.push(0x15);
        assert_eq!(decompile(&grouped, (0, 0), &externs).unwrap(), "  ($C$3)");
        // PtgMemArea reads its PtgExtraMem (one Ref8U) from the RgbExtra.
        let area = wrap(&[0x26, 0, 0, 0, 0, 5, 0]);
        let extra = [1, 0, 2, 0, 2, 0, 2, 0, 2, 0];
        assert_eq!(
            decompile_cell(&area, &extra, (0, 0), &externs).unwrap(),
            "$C$3"
        );
        // Without its PtgExtraMem, or cut short, it does not read.
        assert_eq!(
            decompile_cell(&area, &extra[..9], (0, 0), &externs).unwrap_err(),
            truncated()
        );
        assert!(decompile(&area, (0, 0), &externs).is_err());
        assert_eq!(
            decompile(&[0x29, 5], (0, 0), &externs).unwrap_err(),
            truncated()
        );
    }

    #[test]
    fn reads_supbook_fields_split_across_continue_records() {
        let data = external("\u{1}F.xls", &["One", "Data"]);
        // Split inside cch, then inside the second name's length.
        let at_name = 4 + 1 + 6 + 2 + 1 + 3;
        for split in [3, at_name + 1] {
            let (base, rest) = data.split_at(split);
            let mut position = 0;
            let Book::External(1, names) = book(vec![base, rest], &mut position) else {
                panic!("an external workbook, split at {split}");
            };
            assert_eq!(names.get(1), Some("Data"), "split at {split}");
        }
        // A link that does not read is ignored, not rejected.
        let mut position = 0;
        assert!(matches!(
            book(vec![&[1, 0, 0x01]], &mut position),
            Book::Other
        ));
        assert!(matches!(
            book(vec![&[1, 0, 0x34, 0x12]], &mut position),
            Book::Other
        ));
        assert_eq!(position, 0);
    }

    #[test]
    fn holds_external_sheet_names_to_64_characters() {
        let long = "x".repeat(65);
        let edge = "y".repeat(64);
        let data = external("\u{1}E.xls", &[&long, &edge]);
        let mut position = 0;
        let Book::External(1, names) = book(vec![data.as_slice()], &mut position) else {
            panic!("an external workbook");
        };
        assert_eq!(names.get(0), Some(""));
        assert_eq!(names.get(1), Some(edge.as_str()));
    }

    #[test]
    fn reads_external_sheet_names_across_continue_records() {
        // Names "Alpha" (split mid-array, resumed as UTF-16) and "Beta"
        // (starting in the second CONTINUE).
        let mut base = 2u16.to_le_bytes().to_vec();
        base.extend(6u16.to_le_bytes());
        base.push(0);
        base.extend(b"\x01D.xls");
        base.extend(5u16.to_le_bytes());
        base.extend([0, b'A', b'l']);
        let mut first = vec![1];
        for unit in "pha".encode_utf16() {
            first.extend(unit.to_le_bytes());
        }
        let mut second = 4u16.to_le_bytes().to_vec();
        second.extend([0, b'B', b'e', b't', b'a']);
        let table = externsheet(&[(0, 0, 0), (0, 1, 1)]);
        let records = [
            record(0x01ae, &base),
            record(0x003c, &first),
            record(0x003c, &second),
            record(0x0017, &table),
        ];
        let externs = Externs::parse(&records).unwrap();
        let text = |xti: u16| {
            let mut rgce = vec![0x3a];
            rgce.extend(xti.to_le_bytes());
            rgce.extend([0, 0, 0, 0]);
            decompile(&rgce, (0, 0), &externs).unwrap()
        };
        assert_eq!(text(0), "[1]Alpha!$A$1");
        assert_eq!(text(1), "[1]Beta!$A$1");
    }

    #[test]
    fn counts_external_references_and_reads_their_sheet_names() {
        let own = [1u8, 0, 0x01, 0x04];
        let addin = [1u8, 0, 0x01, 0x3a];
        let unused = external(" ", &[" "]);
        let same = external("\0", &[]);
        // UTF-16 names, one with an apostrophe.
        let mut wide = 2u16.to_le_bytes().to_vec();
        wide.extend(6u16.to_le_bytes());
        wide.push(0);
        wide.extend(b"\x01B.xls");
        for name in ["\u{30c7}\u{30fc}\u{30bf}", "Bob's"] {
            let units: Vec<u16> = name.encode_utf16().collect();
            wide.extend((units.len() as u16).to_le_bytes());
            wide.push(1);
            for unit in units {
                wide.extend(unit.to_le_bytes());
            }
        }
        // A list whose second name is not a sheet name (a colon would read
        // as a span): it keeps its index, so the third still resolves.
        let long = external("\u{1}C.xls", &["Kept", "North:South", "Final"]);
        let table = externsheet(&[(4, 0, 0), (4, 1, 1), (5, 0, 0), (5, 1, 1), (5, 2, 2)]);
        let records = [
            record(0x01ae, &own),
            record(0x01ae, &addin),
            record(0x01ae, &unused),
            record(0x01ae, &same),
            record(0x01ae, &wide),
            record(0x01ae, &long),
            record(0x0017, &table),
        ];
        let externs = Externs::parse(&records).unwrap();
        let text = |xti: u16| {
            let mut rgce = vec![0x3a];
            rgce.extend(xti.to_le_bytes());
            rgce.extend([0, 0, 0, 0]);
            decompile(&rgce, (0, 0), &externs)
        };
        // Self, add-in, unused and same-sheet links take no position.
        assert_eq!(text(0).unwrap(), "[1]\u{30c7}\u{30fc}\u{30bf}!$A$1");
        assert_eq!(text(1).unwrap(), "'[1]Bob''s'!$A$1");
        assert_eq!(text(2).unwrap(), "[2]Kept!$A$1");
        assert!(text(3).is_err());
        assert_eq!(text(4).unwrap(), "[2]Final!$A$1");
    }

    #[test]
    fn decompiles_relative_references_operators_and_functions() {
        // MONTH(B5)<>MONTH(C5) anchored at C5: PtgRefN offsets (0,-1), (0,0).
        let rgce = [
            0x4c, 0x00, 0x00, 0xff, 0xff, 0x41, 0x44, 0x00, 0x4c, 0x00, 0x00, 0x00, 0xc0, 0x41,
            0x44, 0x00, 0x0e,
        ];
        assert_eq!(
            decompile(&rgce, (4, 2), &Externs::default()).unwrap(),
            "MONTH(B5)<>MONTH(C5)"
        );
        // AND($C10="x",I$7>=1) with mixed absolute parts.
        let mut rgce = vec![0x4c, 0x00, 0x00, 0x02, 0x80, 0x17, 0x01, 0x00, b'x', 0x0b];
        rgce.extend([0x4c, 0x06, 0x00, 0x00, 0x40, 0x1e, 0x01, 0x00, 0x0c]);
        rgce.extend([0x42, 0x02, 0x24, 0x00]);
        assert_eq!(
            decompile(&rgce, (9, 8), &Externs::default()).unwrap(),
            "AND($C10=\"x\",I$7>=1)"
        );
    }

    #[test]
    fn resolves_toolpak_addins_and_rejects_other_names() {
        let externs = Externs {
            xti_names: vec![Some(std::rc::Rc::new(vec![
                "EOMONTH".into(),
                "MYUDF".into(),
            ]))],
            names: vec![
                Some(("List".into(), false)),
                None,
                Some(("_xlnm.Print_Area".into(), false)),
            ],
            links: vec![Book::Own],
            own_sheets: {
                let mut sheets = SheetNames::default();
                sheets.push("Data");
                sheets
            },
            xtis: vec![(0, 0, 0)],
            ..Externs::default()
        };
        // 'Data'!$B$4:$I$49 through a name's PtgArea3d.
        let area = [0x3b, 0, 0, 3, 0, 48, 0, 1, 0xc0, 8, 0xc0];
        assert_eq!(
            decompile_name(&area, &[], &externs).unwrap().0,
            "Data!B4:I49"
        );
        assert_eq!(
            decompile(&[0x23, 1, 0, 0, 0], (0, 0), &externs).unwrap(),
            "List"
        );
        assert!(decompile(&[0x23, 2, 0, 0, 0], (0, 0), &externs).is_err());
        // ROWS(_xlnm.Print_Area)>=1: a built-in name as the model names it.
        assert_eq!(
            decompile(
                &[0x23, 3, 0, 0, 0, 0x41, 0x4c, 0x00, 0x1e, 1, 0, 0x0c],
                (0, 0),
                &externs
            )
            .unwrap(),
            "ROWS(_xlnm.Print_Area)>=1"
        );
        // List(C3)>1: a call whose callee is a defined name (a user-defined
        // function): PtgName, PtgRefN, PtgFuncVar(2, 0xFF), PtgInt, PtgGt.
        let call = [
            0x23, 1, 0, 0, 0, 0x4c, 0, 0, 0, 0xc0, 0x42, 0x02, 0xff, 0x00, 0x1e, 1, 0, 0x0d,
        ];
        assert_eq!(decompile(&call, (2, 2), &externs).unwrap(), "List(C3)>1");
        // An expression is not a callee.
        let mut expression = vec![0x1e, 1, 0, 0x1e, 2, 0, 0x03];
        expression.extend([0x4c, 0, 0, 0, 0xc0, 0x42, 0x02, 0xff, 0x00]);
        assert!(decompile(&expression, (2, 2), &externs).is_err());
        // EOMONTH($I$7,0): NameX, ref, int, FuncVar(3, 0xFF).
        let rgce = [
            0x39, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x24, 0x06, 0x00, 0x08, 0x00, 0x1e, 0x00,
            0x00, 0x42, 0x03, 0xff, 0x00,
        ];
        assert_eq!(
            decompile(&rgce, (0, 0), &externs).unwrap(),
            "EOMONTH($I$7,0)"
        );
        let mut other = rgce;
        other[3] = 2;
        assert!(decompile(&other, (0, 0), &externs).is_err());
        // Unknown tokens (PtgArray) and dangling operands reject.
        assert!(decompile(&[0x20], (0, 0), &externs).is_err());
        assert!(decompile(&[0x1e, 1, 0, 0x1e, 2, 0], (0, 0), &externs).is_err());
        // PtgRefErr and PtgAreaErr carry (ignored) payloads that must exist.
        assert_eq!(
            decompile(&[0x2a, 0, 0, 0, 0], (0, 0), &externs).unwrap(),
            "#REF!"
        );
        assert!(decompile(&[0x2a], (0, 0), &externs).is_err());
        // A PtgAttrSemi without its payload.
        assert!(decompile(&[0x1e, 1, 0, 0x19, 0x01], (0, 0), &externs).is_err());
        assert!(decompile(&[0x2b, 0, 0, 0, 0], (0, 0), &externs).is_err());
        assert_eq!(number(9.99e307).unwrap(), "9.99E+307");
        assert_eq!(number(1e-10).unwrap(), "1E-10");
        assert_eq!(number(35.3).unwrap(), "35.3");
    }

    /// Each formula adds a name of 765 bytes to itself 800 times, from 4,805
    /// bytes of tokens. One budget covers the formulas of a workbook, and the
    /// copies the chain of operators makes of the long text count as well.
    #[test]
    fn repeated_long_names_end_at_the_workbook_text_budget() {
        let mut data = vec![0u8, 0, 0, 255, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1];
        data.extend(
            "\u{3042}"
                .repeat(255)
                .encode_utf16()
                .flat_map(u16::to_le_bytes),
        );
        let externs = Externs::parse(&[record(0x0018, &data)]).unwrap();
        let name = [0x23u8, 1, 0, 0, 0];
        let mut rgce = name.to_vec();
        for _ in 1..800 {
            rgce.extend(name);
            rgce.push(0x03);
        }
        let mut formulas = 0;
        let error = loop {
            match decompile(&rgce, (0, 0), &externs) {
                Ok(text) => assert_eq!(text.len(), 800 * 765 + 799),
                Err(error) => break error,
            }
            formulas += 1;
            assert!(formulas < 10, "{formulas} formulas without a limit");
        };
        assert!(error.starts_with("LEGACY_RESOURCE_LIMIT:"), "{error}");
        // An ordinary formula of the same names is still within the budget
        // of a workbook of its own.
        let externs = Externs::parse(&[record(0x0018, &data)]).unwrap();
        assert!(decompile(&rgce[..5 + 32 * 6], (0, 0), &externs).is_ok());
    }

    #[test]
    fn decompiles_3d_error_references_and_rejects_invalid_ixti_or_truncation() {
        let empty = Externs::default();
        // An in-range XTI whose sheet was deleted (None) is still valid for
        // PtgRefErr3d and PtgAreaErr3d.
        let with_xti = Externs {
            xtis: vec![(0, 0, 0)],
            ..Externs::default()
        };
        for token in [0x3c, 0x5c, 0x7c] {
            let rgce = [token, 0x00, 0x00, 0xff, 0xff, 0xff, 0xff];
            assert_eq!(decompile(&rgce, (0, 0), &with_xti).unwrap(), "#REF!");
            assert_eq!(
                decompile_name(&rgce, &[], &with_xti).unwrap(),
                ("#REF!".to_string(), 0)
            );
            assert_eq!(
                decompile_cell(&rgce, &[], (0, 0), &with_xti).unwrap(),
                "#REF!"
            );
            // An out-of-range ixti is ignored; truncated operands reject.
            assert_eq!(decompile(&rgce, (0, 0), &empty).unwrap(), "#REF!");
            assert!(decompile(&rgce[..6], (0, 0), &with_xti).is_err());
            // The 0xFFFF invalid XtiIndex sentinel is valid without an XTI table.
            let sentinel = [token, 0xff, 0xff, 0, 0, 0, 0];
            assert_eq!(decompile(&sentinel, (0, 0), &empty).unwrap(), "#REF!");
        }
        for token in [0x3d, 0x5d, 0x7d] {
            let rgce = [token, 0x00, 0x00, 0, 0, 0, 0, 0, 0, 0, 0];
            assert_eq!(decompile(&rgce, (0, 0), &with_xti).unwrap(), "#REF!");
            assert_eq!(
                decompile_name(&rgce, &[], &with_xti).unwrap(),
                ("#REF!".to_string(), 0)
            );
            assert_eq!(
                decompile_cell(&rgce, &[], (0, 0), &with_xti).unwrap(),
                "#REF!"
            );
            assert_eq!(decompile(&rgce, (0, 0), &empty).unwrap(), "#REF!");
            assert!(decompile(&rgce[..10], (0, 0), &with_xti).is_err());
            let sentinel = [token, 0xff, 0xff, 0, 0, 0, 0, 0, 0, 0, 0];
            assert_eq!(decompile(&sentinel, (0, 0), &empty).unwrap(), "#REF!");
        }
        // Inside an expression (PtgRefErr3d + 1) and with leading space.
        let sum = [0x3c, 0, 0, 0, 0, 0, 0, 0x1e, 1, 0, 0x03];
        assert_eq!(decompile(&sum, (0, 0), &with_xti).unwrap(), "#REF!+1");
        let spaced = [0x19, 0x40, 0x00, 0x02, 0x3d, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0];
        assert_eq!(decompile(&spaced, (0, 0), &with_xti).unwrap(), "  #REF!");
    }
}
