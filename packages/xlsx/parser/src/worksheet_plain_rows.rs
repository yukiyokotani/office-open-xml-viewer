//! Narrow reader of the rows a worksheet reference index consumes (#2138).
//!
//! A chart or sparkline needs only the cached value, the style index and the
//! visibility of its source cells. The complete row projector resolves MCE and
//! namespaces per element and builds a node tree per batch, which dominated the
//! time to open a sheet whose charts draw from a large data sheet.
//!
//! This reader accepts only rows in the plain shape spreadsheet producers
//! write: unprefixed SpreadsheetML `row`, `c`, `f`, `v` and single-run `is`
//! elements, double-quoted attributes, no comment, CDATA, PI, MCE or extension
//! markup. It never judges anything else. A row outside that shape stays
//! unconsumed in the [`RowWindow`], and the complete projector reads it, so
//! content rules, limits and XML errors keep their single implementation.

use std::borrow::Cow;
use std::io::{BufRead, Read};

use ooxml_common::bounded_xml::MCE_NS;
use ooxml_common::ns::is_x_ns;
use ooxml_common::xstring::xstring;

use crate::{
    cached_cell_value, parse_cell_ref_checked, resolve_implicit_ordinal, xml_bool_value, Cell,
    CellValue, Row, SpreadsheetOrdinal,
};

/// Small enough that a pull still inflates little beyond the rows it returns.
const WINDOW_READ_BYTES: usize = 8 * 1024;
/// More than `CT_Row` declares (§18.3.1.73) plus one extension attribute.
const MAX_PLAIN_ATTRIBUTES: usize = 16;
/// Consecutive unplain rows after which a part is left to the projector, so a
/// producer that never writes plain rows does not pay for two readers.
const MAX_CONSECUTIVE_MISSES: u32 = 8;

/// A buffered source whose unread bytes can be inspected past one buffer.
/// Nothing is consumed until a reader accepts it.
pub(super) struct RowWindow<R> {
    source: R,
    bytes: Vec<u8>,
    start: usize,
}

impl<R: Read> RowWindow<R> {
    pub(super) fn new(source: R) -> Self {
        Self {
            source,
            bytes: Vec::new(),
            start: 0,
        }
    }

    /// Read more bytes behind the unread ones. `false` at the end of input.
    /// Growing with the unread length keeps rescans of a long row linear.
    fn extend(&mut self) -> std::io::Result<bool> {
        self.bytes.drain(..self.start);
        self.start = 0;
        let unread = self.bytes.len();
        self.bytes.resize(unread + unread.max(WINDOW_READ_BYTES), 0);
        let read = self.source.read(&mut self.bytes[unread..]);
        self.bytes.truncate(unread + *read.as_ref().unwrap_or(&0));
        Ok(read? > 0)
    }
}

impl<R: Read> Read for RowWindow<R> {
    fn read(&mut self, output: &mut [u8]) -> std::io::Result<usize> {
        let count = self.fill_buf()?.read(output)?;
        self.consume(count);
        Ok(count)
    }
}

impl<R: Read> BufRead for RowWindow<R> {
    fn fill_buf(&mut self) -> std::io::Result<&[u8]> {
        if self.start == self.bytes.len() {
            self.extend()?;
        }
        Ok(&self.bytes[self.start..])
    }

    fn consume(&mut self, count: usize) {
        self.start += count;
    }
}

/// Reads plain rows between the children of one `sheetData`.
pub(super) struct PlainRowReader {
    /// Longest row read here. It stays below every projector limit on a token
    /// or a row, so a row that could cross one is always judged there.
    max_row_bytes: usize,
    /// Attribute prefixes in scope whose namespace carries no MCE meaning.
    prefixes: Vec<String>,
    misses: u32,
    date1904: bool,
}

/// Why a row was not read.
enum Stop {
    /// The window ends inside the row.
    Incomplete,
    /// The row is not plain.
    Unplain,
}

impl PlainRowReader {
    /// `None` when unprefixed elements under `bindings` are not SpreadsheetML.
    pub(super) fn new(
        bindings: Vec<(Option<String>, String)>,
        max_row_bytes: usize,
        date1904: bool,
    ) -> Option<Self> {
        if !bindings
            .iter()
            .any(|(prefix, namespace)| prefix.is_none() && is_x_ns(Some(namespace)))
        {
            return None;
        }
        let prefixes = bindings
            .into_iter()
            .filter(|(_, namespace)| namespace != MCE_NS)
            .filter_map(|(prefix, _)| prefix)
            .chain(["xml".to_string()])
            .collect();
        Some(Self {
            max_row_bytes,
            prefixes,
            misses: 0,
            date1904,
        })
    }

    pub(super) fn gives_up(&self) -> bool {
        self.misses >= MAX_CONSECUTIVE_MISSES
    }

    /// The next row if it is plain, and whether each of its cells states its
    /// reference. Otherwise nothing is consumed. Only `index`, `hidden` and
    /// each cell's reference, value and style are set.
    pub(super) fn next_row<R: Read>(
        &mut self,
        window: &mut RowWindow<R>,
        previous_row: &mut u32,
    ) -> std::io::Result<Option<(Row, bool)>> {
        loop {
            let mut scan = Scan {
                bytes: &window.bytes[window.start..],
                at: 0,
                prefixes: &self.prefixes,
                attributes: [(b"", ""); MAX_PLAIN_ATTRIBUTES],
                attribute_count: 0,
                explicit_cells: true,
                date1904: self.date1904,
            };
            let mut row_anchor = *previous_row;
            match scan.row(&mut row_anchor) {
                Ok(row) if scan.at <= self.max_row_bytes => {
                    let (consumed, explicit_cells) = (scan.at, scan.explicit_cells);
                    *previous_row = row_anchor;
                    self.misses = 0;
                    window.consume(consumed);
                    return Ok(Some((row, explicit_cells)));
                }
                Err(Stop::Incomplete)
                    if window.bytes.len() - window.start <= self.max_row_bytes
                        && window.extend()? => {}
                _ => {
                    self.misses += 1;
                    return Ok(None);
                }
            }
        }
    }
}

struct Scan<'a> {
    bytes: &'a [u8],
    at: usize,
    prefixes: &'a [String],
    /// Attributes of the start tag read last.
    attributes: [(&'a [u8], &'a str); MAX_PLAIN_ATTRIBUTES],
    attribute_count: usize,
    explicit_cells: bool,
    date1904: bool,
}

impl<'a> Scan<'a> {
    fn peek(&self) -> Result<u8, Stop> {
        self.bytes.get(self.at).copied().ok_or(Stop::Incomplete)
    }

    /// Whether the input continues with `literal`; consumes it if so.
    fn literal(&mut self, literal: &[u8]) -> Result<bool, Stop> {
        let Some(next) = self.bytes.get(self.at..self.at + literal.len()) else {
            return Err(Stop::Incomplete);
        };
        let found = next == literal;
        if found {
            self.at += literal.len();
        }
        Ok(found)
    }

    fn expect(&mut self, literal: &[u8]) -> Result<(), Stop> {
        self.literal(literal)?.then_some(()).ok_or(Stop::Unplain)
    }

    fn space(&mut self) -> Result<bool, Stop> {
        let start = self.at;
        while matches!(self.peek()?, b' ' | b'\t' | b'\r' | b'\n') {
            self.at += 1;
        }
        Ok(self.at > start)
    }

    /// The rest of a start tag after its name. Returns whether it is an
    /// empty-element tag. Values that XML would decode or normalize, and
    /// names it would reject, are not plain.
    fn start_tag(&mut self) -> Result<bool, Stop> {
        self.attribute_count = 0;
        let mut prefixed = false;
        loop {
            let spaced = self.space()?;
            match self.peek()? {
                b'>' => {
                    self.at += 1;
                    return Ok(false);
                }
                b'/' => {
                    self.expect(b"/>")?;
                    return Ok(true);
                }
                byte if spaced && byte.is_ascii_alphabetic() => {}
                _ => return Err(Stop::Unplain),
            }
            let start = self.at;
            while self.peek()?.is_ascii_alphanumeric() {
                self.at += 1;
            }
            if self.peek()? == b':' {
                // Two prefixes may name one namespace, so a second prefixed
                // attribute could duplicate the first one.
                let prefix = &self.bytes[start..self.at];
                if prefixed || !self.prefixes.iter().any(|name| name.as_bytes() == prefix) {
                    return Err(Stop::Unplain);
                }
                prefixed = true;
                self.at += 1;
                if !self.peek()?.is_ascii_alphabetic() {
                    return Err(Stop::Unplain);
                }
                while self.peek()?.is_ascii_alphanumeric() {
                    self.at += 1;
                }
            }
            let name = &self.bytes[start..self.at];
            if name == b"xmlns"
                || self.attribute_count == MAX_PLAIN_ATTRIBUTES
                || self.attribute(name).is_some()
            {
                return Err(Stop::Unplain);
            }
            self.expect(b"=\"")?;
            let start = self.at;
            while matches!(self.peek()?, b' '..=b'~') && !matches!(self.peek()?, b'"' | b'<' | b'&')
            {
                self.at += 1;
            }
            let value =
                std::str::from_utf8(&self.bytes[start..self.at]).map_err(|_| Stop::Unplain)?;
            self.expect(b"\"")?;
            self.attributes[self.attribute_count] = (name, value);
            self.attribute_count += 1;
        }
    }

    fn attribute(&self, name: &[u8]) -> Option<&'a str> {
        self.attributes[..self.attribute_count]
            .iter()
            .find_map(|(candidate, value)| (*candidate == name).then_some(*value))
    }

    /// Character data up to the next markup, with predefined entities decoded.
    fn text(&mut self) -> Result<Cow<'a, str>, Stop> {
        let start = self.at;
        let mut encoded = false;
        let mut unusual = false;
        loop {
            match self.peek()? {
                b'<' => break,
                b'&' => encoded = true,
                // `]]>`, a line end to normalize, a character outside `Char`.
                b'>' | 0..=8 | 11..=31 | 0xEF => unusual = true,
                _ => {}
            }
            self.at += 1;
        }
        let text = std::str::from_utf8(&self.bytes[start..self.at]).map_err(|_| Stop::Unplain)?;
        if unusual
            && (text.contains("]]>")
                || text.contains(|character: char| {
                    (character < ' ' && !matches!(character, '\t' | '\n'))
                        || matches!(character, '\u{FFFE}' | '\u{FFFF}')
                }))
            || encoded && text.contains("&#")
        {
            return Err(Stop::Unplain);
        }
        if encoded {
            return quick_xml::escape::unescape(text).map_err(|_| Stop::Unplain);
        }
        Ok(Cow::Borrowed(text))
    }

    /// The text of an element whose start tag name was just read.
    fn text_element(&mut self, end_tag: &[u8]) -> Result<Cow<'a, str>, Stop> {
        if self.start_tag()? {
            return Ok(Cow::Borrowed(""));
        }
        let text = self.text()?;
        self.expect(end_tag)?;
        Ok(text)
    }

    fn row(&mut self, previous_row: &mut u32) -> Result<Row, Stop> {
        self.space()?;
        self.expect(b"<row")?;
        let empty = self.start_tag()?;
        let hidden = self.attribute(b"hidden").is_some_and(xml_bool_value);
        let explicit = self
            .attribute(b"r")
            .map(str::parse::<u32>)
            .transpose()
            .map_err(|_| Stop::Unplain)?;
        let index = resolve_implicit_ordinal(explicit, previous_row, SpreadsheetOrdinal::Row)
            .map_err(|_| Stop::Unplain)?;
        let mut cells = Vec::new();
        let mut previous_col = 0;
        loop {
            if empty {
                break;
            }
            self.space()?;
            if self.literal(b"</row>")? {
                break;
            }
            self.expect(b"<c")?;
            cells.push(self.cell(index, &mut previous_col)?);
        }
        Ok(Row {
            index,
            height: None,
            custom_height: false,
            cells,
            outline_level: 0,
            collapsed: false,
            hidden,
        })
    }

    fn cell(&mut self, row_index: u32, previous_col: &mut u32) -> Result<Cell, Stop> {
        let empty = self.start_tag()?;
        let reference = self.attribute(b"r");
        let cell_type = self.attribute(b"t").unwrap_or("");
        let style_index = self.attribute(b"s").and_then(|value| value.parse().ok());
        let mut formula = false;
        let mut value = None;
        let mut inline = None;
        loop {
            if empty {
                break;
            }
            self.space()?;
            if self.literal(b"</c>")? {
                break;
            }
            // Same first-child rules as the row projector, which reads a cell
            // that repeats one of these.
            if !formula && self.literal(b"<f")? {
                self.text_element(b"</f>")?;
                formula = true;
            } else if value.is_none() && self.literal(b"<v")? {
                value = Some(self.text_element(b"</v>")?);
            } else if inline.is_none() && self.literal(b"<is>")? {
                self.expect(b"<t")?;
                inline = Some(self.text_element(b"</t>")?);
                self.expect(b"</is>")?;
            } else {
                return Err(Stop::Unplain);
            }
        }
        let (col, row) = match reference {
            Some(reference) => {
                let (col, row) = parse_cell_ref_checked(reference).map_err(|_| Stop::Unplain)?;
                (
                    Some(col),
                    resolve_implicit_ordinal(Some(row), &mut 0, SpreadsheetOrdinal::Row)
                        .map_err(|_| Stop::Unplain)?,
                )
            }
            None => {
                self.explicit_cells = false;
                (None, row_index)
            }
        };
        let col = resolve_implicit_ordinal(col, previous_col, SpreadsheetOrdinal::Column)
            .map_err(|_| Stop::Unplain)?;
        let value = if cell_type == "inlineStr" {
            inline.map_or(CellValue::Empty, |text| CellValue::Text {
                text: xstring(&text),
                runs: None,
                phonetic_runs: Vec::new(),
                phonetic_pr: None,
                explicit_breaks: false,
            })
        } else {
            cached_cell_value(cell_type, value.as_deref(), self.date1904)
        };
        Ok(Cell {
            col,
            row,
            value,
            style_index,
            formula: None,
            show_phonetic: false,
        })
    }
}
