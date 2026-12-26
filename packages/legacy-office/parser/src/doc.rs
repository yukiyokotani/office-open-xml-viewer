//! Word Binary File (`.doc`) compatibility subset, projected directly into the
//! DOCX renderer model (`direct_model`).
//!
//! The reader accepts Word 97-2003 FIB/CLX piece tables and projects main-story
//! text, paragraphs, tabs, line breaks, page breaks and displayed field
//! results, section geometry, character and paragraph formatting, tables,
//! numbering, header/footer and note stories, and passive pictures and drawing
//! shapes. Anything outside the supported subset fails closed rather than
//! being inferred. See [MS-DOC] 2.5.1 (FIB), 2.8.35 (Clx), and 2.9.177
//! (PlcPcd). Unsupported/encrypted inputs fail closed.

use crate::cfb::CompoundFile;
mod border;
mod character;
mod colorref;
pub(crate) mod direct_cursor;
mod direct_model;
mod fib;
mod fkp;
mod floating;
mod formatting;
mod header_fields;
mod headers;
mod html_blocks;
mod notes;
mod number_format;
mod numbering;
mod paragraph;
mod picture_bullets;
mod pictures;
mod sections;
mod settings;
mod sprm;
mod sprm_catalog;
mod table;
// Logical table/row/cell indexing for the direct model's style resolution.
mod table_context;
mod table_structure;
mod table_style_condition;
mod tabs;

const FIB_IDENT: u16 = 0xa5ec;
const FIB_WORD_97: u16 = 0x00c1;
const FIB_FLAGS_OFFSET: usize = 0x0a;
const CCP_TEXT_OFFSET: usize = 0x4c;
const FC_CLX_OFFSET: usize = 0x01a2;
const LCB_CLX_OFFSET: usize = 0x01a6;
// Reader work/retention policies, not MS-DOC 2.8.35/2.9.38 count limits.
const MAX_PIECES: usize = 1_000_000;
// Prm1's 15-bit index (MS-DOC 2.9.216) can address this many Prc entries;
// bounding even unreferenced entries is this reader's retention policy.
const MAX_CLX_PROPERTY_RECORDS: usize = 32_768;
/// Implementation resource policy for each retained source stream, not an
/// MS-DOC format limit.
const MAX_DOC_STREAM_BYTES: usize = 256 * 1024 * 1024;
const MAX_MAIN_STORY_UNITS: usize = 64 * 1024 * 1024;
const MAX_STORY_CONTROLS: usize = 1_000_000;

/// Borrowed, typed facts acquired from the DOC streams before any output
/// representation is chosen. The callback scope keeps the backing stream
/// vectors alive without self-references, clones, or duplicate decoding.
struct AcquiredDoc<'a> {
    document_settings: Option<settings::Properties>,
    story: Story<'a>,
    note_stories: Vec<Option<notes::Notes<'a>>>,
    sections: Vec<sections::Section>,
    headers: Option<headers::Headers<'a>>,
    formatting: formatting::Formatting<'a>,
    /// MS-DOC 2.8.25 PlcfFldMom, consumed by the direct model's field
    /// evaluation.
    main_fields: Result<header_fields::Table, String>,
    /// PlcfFldFtn (0x12A) and PlcfFldEdn (0x21A), consumed only by the direct
    /// model; CPs are relative to each note document.
    note_fields: [Result<header_fields::Table, String>; 2],
    /// MS-DOC 2.5.15 effective nFib, which scopes DOP versus section note
    /// properties (MS-DOC 2.7.2).
    effective_nfib: u16,
    note_references: notes::References,
    pictures: pictures::Store<'a>,
    floating: floating::Store<'a>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
enum Token {
    Text(String),
    Tab,
    /// Native U+001F: an authored discretionary break whose conditional glyph
    /// retains this character's own CP and character-formatting owner.
    OptionalHyphen,
    LineBreak,
    PageBreak,
    ColumnBreak,
    Picture,
    FloatingPicture,
    NoteMarker,
    NoteReference(notes::Reference),
    /// A field Word evaluates for display, projected by the direct model only.
    EvaluatedField(std::rc::Rc<direct_model::fields::Evaluated>),
    /// An automatic note-number character inside note text (the DOCX
    /// `footnoteRef`/`endnoteRef`), projected by the direct model only.
    NoteNumber(notes::Kind),
    /// The number of a note the reader numbers itself, as its text, inside
    /// the note. Projected by the direct model only.
    NoteMark(String),
    /// A displayed token inside a hyperlink or `\h` field result, projected
    /// by the direct model only.
    Linked(Box<direct_model::fields::Linked>),
}

pub(crate) fn direct_model(
    cfb: &CompoundFile<'_>,
    max_model_bytes: usize,
) -> Result<direct_model::DirectDocResult, String> {
    let mut result = with_acquired_doc(cfb, |facts| direct_model::build(facts, max_model_bytes))?;
    if result.structural_deletion {
        // Both models count against the one budget. As in the DOCX parser, the
        // final view never keeps a document from opening: without it, both
        // views show the blocks of the markup view.
        let room = result.unused_model_bytes;
        let final_view = with_acquired_doc(cfb, |mut facts| {
            facts.formatting.final_view = true;
            facts.formatting.names_sources = true;
            direct_model::build(facts, room)
        });
        if let Ok(final_view) = final_view {
            // Whether a document has such a deletion is known only once it has
            // been read, and only then does its model name its sources.
            result = with_acquired_doc(cfb, |mut facts| {
                facts.formatting.names_sources = true;
                direct_model::build(facts, max_model_bytes)
            })?;
            result.final_view = Some(Box::new(final_view.document));
        }
    }
    Ok(result)
}

/// GitHub-flavoured Markdown projection of a direct DOC source, through the
/// shared `docx_model` Markdown renderer so a legacy DOC reads exactly like
/// the equivalent DOCX. Projects from the source bytes on every call (see
/// `doc_wasm::MarkdownSource`). The projection shares the DOCX Markdown hard
/// ceiling; crossing it is a resource-limit rejection, not a truncated
/// document.
pub(crate) fn direct_markdown(data: &[u8], max_model_bytes: usize) -> Result<String, String> {
    let cfb = CompoundFile::open(data).map_err(unsupported)?;
    let result = direct_model(&cfb, max_model_bytes)?;
    let limit = ooxml_common::resource::HARD_MAX_DOCX_MARKDOWN_BYTES;
    let document = result.final_view.as_deref().unwrap_or(&result.document);
    let output = docx_model::markdown::render_document_with_limit(document, limit);
    if output.exceeded() {
        return Err(crate::rejection::resource(
            "DOC markdown projection exceeds its hard ceiling",
        ));
    }
    Ok(output.into_string())
}

fn with_acquired_doc<T>(
    cfb: &CompoundFile<'_>,
    visit: impl FnOnce(AcquiredDoc<'_>) -> Result<T, String>,
) -> Result<T, String> {
    // MS-DOC 2.1: the WordDocument, table and Data streams are children of
    // the root storage. Resolving them through the validated hierarchy keeps
    // a same-named stream inside an embedded storage (ObjectPool, for
    // example) or an unreachable directory entry from standing in for them.
    let streams = cfb.scoped_streams().map_err(unsupported)?;
    let word = streams
        .stream(&["WordDocument"], MAX_DOC_STREAM_BYTES)
        .map_err(unsupported)?;
    if word.len() < LCB_CLX_OFFSET + 4 {
        return Err(unsupported("truncated Word FIB"));
    }
    if u16_at(&word, 0)? != FIB_IDENT {
        return Err(unsupported(
            "only Word 97-2003 binary documents are supported",
        ));
    }
    fib::validate_fixed_prefix(&word)?;
    let fib_schema = fib::known_schema(&word)?;
    let effective_nfib = fib_schema.effective_version();
    if effective_nfib < FIB_WORD_97 {
        return Err(crate::rejection::out_of_scope_version(
            "only Word 97-2003 binary documents are supported",
        ));
    }
    let flags = u16_at(&word, FIB_FLAGS_OFFSET)?;
    if (flags & 0x0100) != 0 || (flags & 0x8000) != 0 {
        return Err(crate::rejection::encryption(
            "encrypted Word binary documents are not supported",
        ));
    }
    let table_name = if (flags & 0x0200) != 0 {
        "1Table"
    } else {
        "0Table"
    };
    let table = streams
        .stream(&[table_name], MAX_DOC_STREAM_BYTES)
        .map_err(unsupported)?;
    let document_settings = settings::read(&word, &table, fib_schema)?;
    let ccp_text = usize::try_from(u32_at(&word, CCP_TEXT_OFFSET)?)
        .map_err(|_| unsupported("Word main story is too large"))?;
    let fc_clx = usize::try_from(u32_at(&word, FC_CLX_OFFSET)?)
        .map_err(|_| unsupported("Word CLX offset is too large"))?;
    let lcb_clx = usize::try_from(u32_at(&word, LCB_CLX_OFFSET)?)
        .map_err(|_| unsupported("Word CLX size is too large"))?;
    let clx_end = fc_clx
        .checked_add(lcb_clx)
        .ok_or_else(|| unsupported("Word CLX range overflow"))?;
    let clx = table
        .get(fc_clx..clx_end)
        .ok_or_else(|| unsupported("Word CLX lies outside its table stream"))?;
    let story = read_story(&word, clx, ccp_text)?;
    let note_stories = notes::read_all(&word, &table, clx)?;
    let mut sections = sections::read(&word, &table, ccp_text)?;
    let headers = headers::read(&word, &table, clx, sections.len())?;
    if let Some(headers) = &headers {
        headers.attach_references(&mut sections)?;
    }
    let data = streams
        .optional_stream(&["Data"], MAX_DOC_STREAM_BYTES)
        .map_err(unsupported)?
        .unwrap_or_default();
    let mut formatting = formatting::Formatting::read(&word, &table, &data)?;
    formatting.configure_table_styles(effective_nfib, true);
    formatting.space_of_same_style_in_tables = document_settings
        .as_ref()
        .is_some_and(|settings| settings.space_of_same_style_in_tables);
    formatting.no_numbering_tab_at_indent = document_settings
        .as_ref()
        .is_some_and(|settings| settings.no_numbering_tab_at_indent);
    let note_references = notes::References::read(&note_stories, &story, &mut formatting)?;
    let mut pictures = pictures::Store::new(&data);
    // Read-only, lazy-failing acquisition of the hidden Bullet Pictures
    // document; only an enabled picture bullet resolves it.
    pictures.set_bullet_document(picture_bullets::Document::read(&word, &table, &story));
    let floating = floating::Store::read_stories(&word, &table, clx, ccp_text)?;
    let main_fields = header_fields::Table::read_at(&word, &table, 0x11a, ccp_text);
    let note_fields = [(0x12a, 0x50), (0x21a, 0x60)].map(|(fib_offset, length_offset)| {
        let length = u32_at(&word, length_offset)? as usize;
        header_fields::Table::read_at(&word, &table, fib_offset, length)
    });
    visit(AcquiredDoc {
        document_settings,
        story,
        note_stories,
        sections,
        headers,
        formatting,
        main_fields,
        note_fields,
        effective_nfib,
        note_references,
        pictures,
        floating,
    })
}

struct Piece {
    start: usize,
    end: usize,
    fc: usize,
    width: usize,
    prm: u16,
}

struct Story<'a> {
    text: String,
    pieces: Vec<Piece>,
    prcs: Vec<&'a [u8]>,
}

impl Story<'_> {
    fn position(&self, cp: usize) -> Option<(usize, usize, &Piece)> {
        let i = self
            .pieces
            .partition_point(|piece| piece.start <= cp)
            .checked_sub(1)?;
        let piece = &self.pieces[i];
        if cp >= piece.end {
            return None;
        }
        Some((i, piece.fc + (cp - piece.start) * piece.width, piece))
    }
}

#[cfg(test)]
fn decode_piece_table(word: &[u8], clx: &[u8], ccp_text: usize) -> Result<String, String> {
    Ok(read_story(word, clx, ccp_text)?.text)
}

fn read_story<'a>(word: &[u8], clx: &'a [u8], ccp_text: usize) -> Result<Story<'a>, String> {
    read_story_range(word, clx, 0, ccp_text)
}

// Decode one aggregate story, preserving its physical formatting locations.
// Header CPs are relative to the header document, not the main/footnote text.
fn read_story_range<'a>(
    word: &[u8],
    clx: &'a [u8],
    start: usize,
    length: usize,
) -> Result<Story<'a>, String> {
    // Logical pieces may repeatedly reference the same physical bytes. Bound
    // decoded main-story work before copying, independently of input ZIP/CFB size.
    if length > MAX_MAIN_STORY_UNITS {
        return Err(crate::rejection::resource(
            "Word main story character budget exceeded",
        ));
    }
    let ccp_text = start
        .checked_add(length)
        .filter(|n| *n <= i32::MAX as usize)
        .ok_or_else(|| unsupported("Word story character range overflow"))?;
    let mut offset = 0usize;
    let mut prcs = Vec::new();
    while clx.get(offset) == Some(&0x01) {
        let size = u16_at(clx, offset + 1)? as usize;
        if size > i16::MAX as usize {
            return Err(unsupported("invalid Word CLX property record size"));
        }
        if prcs.len() >= MAX_CLX_PROPERTY_RECORDS {
            return Err(crate::rejection::resource(
                "Word CLX property record count budget exceeded",
            ));
        }
        prcs.push(
            clx.get(offset + 3..offset + 3 + size)
                .ok_or_else(|| unsupported("truncated Word CLX property record"))?,
        );
        offset = offset
            .checked_add(3 + size)
            .ok_or_else(|| unsupported("Word CLX record overflow"))?;
        if offset > clx.len() {
            return Err(unsupported("truncated Word CLX property record"));
        }
    }
    if clx.get(offset) != Some(&0x02) {
        return Err(unsupported("missing Word piece table"));
    }
    let plc_size = usize::try_from(u32_at(clx, offset + 1)?)
        .map_err(|_| unsupported("Word piece table is too large"))?;
    let plc_start = offset + 5;
    let plc_end = plc_start
        .checked_add(plc_size)
        .ok_or_else(|| unsupported("Word piece table range overflow"))?;
    let plc = clx
        .get(plc_start..plc_end)
        .ok_or_else(|| unsupported("truncated Word piece table"))?;
    if plc_size < 4 || (plc_size - 4) % 12 != 0 {
        return Err(unsupported("invalid Word piece table size"));
    }
    let piece_count = (plc_size - 4) / 12;
    if piece_count == 0 {
        return Err(unsupported("invalid Word piece count"));
    }
    if piece_count > MAX_PIECES {
        return Err(crate::rejection::resource(
            "Word piece count budget exceeded",
        ));
    }
    let cp_bytes = (piece_count + 1) * 4;
    let pcd_start = cp_bytes;
    let mut output = String::with_capacity(length.min(1024 * 1024));
    let mut pieces = Vec::new();
    let mut expected_cp = 0usize;
    for index in 0..piece_count {
        let cp_start = usize::try_from(u32_at(plc, index * 4)?)
            .map_err(|_| unsupported("Word character position is too large"))?;
        let cp_end = usize::try_from(u32_at(plc, (index + 1) * 4)?)
            .map_err(|_| unsupported("Word character position is too large"))?;
        if cp_start > cp_end || cp_start != expected_cp {
            return Err(unsupported("non-contiguous Word piece table"));
        }
        expected_cp = cp_end;
        if cp_start >= ccp_text {
            break;
        }
        if cp_end <= start {
            continue;
        }
        let selected_start = cp_start.max(start);
        let chars = cp_end.min(ccp_text) - selected_start;
        let pcd = pcd_start + index * 8;
        let raw_fc = u32_at(plc, pcd + 2)?;
        let compressed = (raw_fc & 0x4000_0000) != 0;
        let raw_offset = usize::try_from(raw_fc & 0x3fff_ffff)
            .map_err(|_| unsupported("Word piece offset is too large"))?;
        let width = if compressed { 1 } else { 2 };
        let file_offset = (if compressed {
            raw_offset / 2
        } else {
            raw_offset
        })
        .checked_add(
            (selected_start - cp_start)
                .checked_mul(width)
                .ok_or_else(|| unsupported("Word piece offset overflow"))?,
        )
        .ok_or_else(|| unsupported("Word piece offset overflow"))?;
        let prm = u16_at(plc, pcd + 6)?;
        if prm & 1 != 0 && (prm >> 1) as usize >= prcs.len() {
            return Err(unsupported("Word piece property index outside CLX"));
        }
        pieces.push(Piece {
            start: selected_start - start,
            end: cp_end.min(ccp_text) - start,
            fc: file_offset,
            width,
            prm,
        });
        if compressed {
            let end = file_offset
                .checked_add(chars)
                .ok_or_else(|| unsupported("Word text piece range overflow"))?;
            let bytes = word
                .get(file_offset..end)
                .ok_or_else(|| unsupported("Word text piece lies outside WordDocument"))?;
            for byte in bytes {
                output.push(decode_windows_1252(*byte));
            }
        } else {
            let byte_count = chars
                .checked_mul(2)
                .ok_or_else(|| unsupported("Word text piece size overflow"))?;
            let end = file_offset
                .checked_add(byte_count)
                .ok_or_else(|| unsupported("Word Unicode piece range overflow"))?;
            let bytes = word
                .get(file_offset..end)
                .ok_or_else(|| unsupported("Word Unicode piece lies outside WordDocument"))?;
            let units = bytes
                .as_chunks::<2>()
                .0
                .iter()
                .map(|chunk| u16::from_le_bytes(*chunk));
            output.extend(char::decode_utf16(units).map(|value| value.unwrap_or('\u{fffd}')));
        }
    }
    if expected_cp < ccp_text {
        return Err(unsupported(
            "Word piece table does not cover the main story",
        ));
    }
    Ok(Story {
        text: output,
        pieces,
        prcs,
    })
}

#[cfg(test)]
fn tokenize_story(text: &str) -> Vec<Vec<Token>> {
    tokenize_with_fields(text, &mut Fields::default(), 0, true)
        .into_iter()
        .map(|p| p.tokens.into_iter().map(|(token, _)| token).collect())
        .collect()
}

#[derive(Default)]
struct Fields {
    results: Vec<bool>,
    hidden: usize,
}

struct Paragraph {
    tokens: Vec<(Token, usize)>,
    end_cp: usize,
    mark: char,
    /// In the final view, properties that are not those of `end_cp`.
    borrowed: Option<direct_model::final_view::Borrowed>,
    /// In the final view, of a row's end: the ordinal of its table. The
    /// paragraph that stood between two tables may be gone.
    table: usize,
}

fn tokenize_with_fields(
    text: &str,
    fields: &mut Fields,
    base_cp: usize,
    trim_final: bool,
) -> Vec<Paragraph> {
    let mut paragraphs = vec![Paragraph {
        tokens: Vec::new(),
        end_cp: base_cp,
        mark: '\0',
        borrowed: None,
        table: 0,
    }];
    let mut buffered = String::new();
    let mut buffer_cp = base_cp;
    let mut cp = base_cp;
    let flush = |paragraph: &mut Paragraph, buffered: &mut String, start| {
        if !buffered.is_empty() {
            paragraph
                .tokens
                .push((Token::Text(std::mem::take(buffered)), start));
        }
    };
    for character in text.chars() {
        let paragraph = paragraphs.last_mut().expect("opening paragraph");
        paragraph.end_cp = cp;
        // A field instruction creates a gap in CPs. Flush even when it creates
        // no visible output, so subsequent text retains its physical mapping.
        if character < ' ' {
            flush(paragraph, &mut buffered, buffer_cp);
        }
        match character {
            '\u{13}' => {
                fields.results.push(false);
                fields.hidden += 1;
            }
            '\u{14}' => {
                if let Some(result) = fields.results.last_mut() {
                    if !*result {
                        fields.hidden -= 1;
                        *result = true;
                    }
                }
            }
            '\u{15}' => {
                if fields.results.pop() == Some(false) {
                    fields.hidden -= 1;
                }
            }
            _ if fields.hidden != 0 => {}
            '\r' | '\u{7}' => {
                paragraph.mark = character;
                paragraphs.push(Paragraph {
                    tokens: Vec::new(),
                    end_cp: cp + 1,
                    mark: '\0',
                    borrowed: None,
                    table: 0,
                });
            }
            '\t' => paragraph.tokens.push((Token::Tab, cp)),
            '\u{1f}' => paragraph.tokens.push((Token::OptionalHyphen, cp)),
            '\u{0b}' => paragraph.tokens.push((Token::LineBreak, cp)),
            '\u{0c}' => paragraph.tokens.push((Token::PageBreak, cp)),
            '\u{0e}' => paragraph.tokens.push((Token::ColumnBreak, cp)),
            '\u{1}' => paragraph.tokens.push((Token::Picture, cp)),
            '\u{2}' => paragraph.tokens.push((Token::NoteMarker, cp)),
            '\u{8}' => paragraph.tokens.push((Token::FloatingPicture, cp)),
            '\u{20}'..='\u{10ffff}' => {
                if buffered.is_empty() {
                    buffer_cp = cp;
                }
                buffered.push(character);
            }
            _ => {}
        }
        cp += character.len_utf16();
    }
    flush(
        paragraphs.last_mut().expect("opening paragraph"),
        &mut buffered,
        buffer_cp,
    );
    if trim_final && paragraphs.len() > 1 && paragraphs.last().is_some_and(|p| p.tokens.is_empty())
    {
        paragraphs.pop();
    }
    paragraphs
}

/// Visit consecutive physical character-format ranges. MS-DOC CLX/PCD and
/// CHPX ownership, including UTF-16 positions, is resolved here once for
/// every direct-model run producer. Resolve once per range, retain one
/// result, and move it to the sink without cloning model fields. Stop
/// immediately on a sink error.
fn visit_text_runs<T>(
    text: &str,
    mut cp: usize,
    story: &Story<'_>,
    formatting: &mut Option<&mut formatting::Formatting<'_>>,
    mut resolve: impl FnMut(&mut formatting::Formatting<'_>, usize, u16) -> Result<T, String>,
    mut emit: impl FnMut(&str, Option<T>) -> Result<(), String>,
) -> Result<(), String> {
    let mut start = 0;
    let mut key = None;
    let mut properties = None;
    for (byte, character) in text.char_indices() {
        if let Some(f) = formatting.as_deref_mut() {
            let (piece_index, fc, piece) = story
                .position(cp)
                .ok_or_else(|| unsupported("Word visible character outside piece table"))?;
            let next_key = Some((piece_index, f.characters.at(fc).map(|(id, _)| id)));
            if key != next_key {
                if byte > start {
                    emit(&text[start..byte], properties.take())?;
                }
                properties = Some(resolve(f, fc, piece.prm)?);
                key = next_key;
                start = byte;
            }
        }
        cp += character.len_utf16();
    }
    if start < text.len() {
        emit(&text[start..], properties)?;
    }
    Ok(())
}

fn decode_windows_1252(byte: u8) -> char {
    const SPECIAL: [char; 32] = [
        '\u{20ac}', '\u{0081}', '\u{201a}', '\u{0192}', '\u{201e}', '\u{2026}', '\u{2020}',
        '\u{2021}', '\u{02c6}', '\u{2030}', '\u{0160}', '\u{2039}', '\u{0152}', '\u{008d}',
        '\u{017d}', '\u{008f}', '\u{0090}', '\u{2018}', '\u{2019}', '\u{201c}', '\u{201d}',
        '\u{2022}', '\u{2013}', '\u{2014}', '\u{02dc}', '\u{2122}', '\u{0161}', '\u{203a}',
        '\u{0153}', '\u{009d}', '\u{017e}', '\u{0178}',
    ];
    if (0x80..=0x9f).contains(&byte) {
        SPECIAL[(byte - 0x80) as usize]
    } else {
        char::from(byte)
    }
}

fn unsupported(message: impl Into<String>) -> String {
    crate::rejection::unsupported(message)
}

fn u16_at(bytes: &[u8], offset: usize) -> Result<u16, String> {
    let raw = bytes
        .get(offset..offset + 2)
        .ok_or_else(|| unsupported("truncated Word integer"))?;
    Ok(u16::from_le_bytes([raw[0], raw[1]]))
}

fn u32_at(bytes: &[u8], offset: usize) -> Result<u32, String> {
    let raw = bytes
        .get(offset..offset + 4)
        .ok_or_else(|| unsupported("truncated Word integer"))?;
    Ok(u32::from_le_bytes(raw.try_into().expect("four-byte slice")))
}

#[cfg(test)]
pub(crate) fn write_minimal_word97_test_header(word: &mut [u8]) {
    fib::write_minimal_word97_header(word);
}

#[cfg(test)]
mod tests {
    use super::{decode_piece_table, tokenize_story, Token};
    use crate::cfb::{test_support::build_scoped_cfb, CompoundFile};

    fn acquisition_error(word: Vec<u8>) -> String {
        let bytes = build_scoped_cfb(&[("WordDocument", word)]);
        let cfb = CompoundFile::open(&bytes).unwrap();
        super::with_acquired_doc(&cfb, |_| Ok(())).unwrap_err()
    }

    /// A Word 97 document with one Unicode piece, as root streams.
    fn minimal_streams() -> (Vec<u8>, Vec<u8>) {
        let units: Vec<u16> = "Root body".encode_utf16().collect();
        let text_offset = 0x400usize;
        let mut word = vec![0u8; text_offset + units.len() * 2];
        super::write_minimal_word97_test_header(&mut word);
        word[0x4c..0x50].copy_from_slice(&(units.len() as u32).to_le_bytes());
        word[0x1a2..0x1a6].copy_from_slice(&0u32.to_le_bytes());
        word[0x1a6..0x1aa].copy_from_slice(&21u32.to_le_bytes());
        for (index, unit) in units.iter().enumerate() {
            word[text_offset + index * 2..text_offset + index * 2 + 2]
                .copy_from_slice(&unit.to_le_bytes());
        }
        let mut table = vec![0x02];
        table.extend_from_slice(&16u32.to_le_bytes());
        table.extend_from_slice(&0u32.to_le_bytes());
        table.extend_from_slice(&(units.len() as u32).to_le_bytes());
        table.extend_from_slice(&0u16.to_le_bytes());
        table.extend_from_slice(&(text_offset as u32).to_le_bytes());
        table.extend_from_slice(&0u16.to_le_bytes());
        (word, table)
    }

    /// Set a directory entry's left (68), right (72) or child (76) link.
    fn link(bytes: &mut [u8], id: usize, field: usize, target: u32) {
        let sector = u32::from_le_bytes(bytes[48..52].try_into().unwrap()) as usize;
        let offset = 512 + sector * 512 + id * 128 + field;
        bytes[offset..offset + 4].copy_from_slice(&target.to_le_bytes());
    }

    fn make_storage(bytes: &mut [u8], id: usize) {
        let sector = u32::from_le_bytes(bytes[48..52].try_into().unwrap()) as usize;
        let offset = 512 + sector * 512 + id * 128;
        bytes[offset + 66] = 1;
        bytes[offset + 116..offset + 120].copy_from_slice(&0xffff_fffeu32.to_le_bytes());
        bytes[offset + 120..offset + 128].fill(0);
    }

    fn acquire(bytes: &[u8]) -> Result<usize, String> {
        let cfb = CompoundFile::open(bytes).unwrap();
        super::with_acquired_doc(&cfb, |facts| Ok(facts.story.text.len()))
    }

    #[test]
    fn doc_streams_resolve_from_the_root_storage_only() {
        let (word, table) = minimal_streams();
        let body = acquire(&build_scoped_cfb(&[
            ("WordDocument", word.clone()),
            ("0Table", table.clone()),
        ]))
        .unwrap();
        // An embedded storage holding same-named streams (ObjectPool, an
        // embedded document) cannot stand in for, or collide with, the
        // root streams.
        let mut bytes = build_scoped_cfb(&[
            ("WordDocument", word.clone()),
            ("0Table", table.clone()),
            ("ObjectPool", Vec::new()),
            ("WordDocument", vec![0xff; 64]),
            ("0Table", vec![0xff; 64]),
        ]);
        make_storage(&mut bytes, 3);
        link(&mut bytes, 3, 72, u32::MAX);
        link(&mut bytes, 3, 76, 4);
        assert_eq!(acquire(&bytes), Ok(body));
        // The same streams only inside the embedded storage are missing.
        let mut nested = build_scoped_cfb(&[
            ("ObjectPool", Vec::new()),
            ("WordDocument", word.clone()),
            ("0Table", table.clone()),
        ]);
        make_storage(&mut nested, 1);
        link(&mut nested, 1, 72, u32::MAX);
        link(&mut nested, 1, 76, 2);
        let error = acquire(&nested).unwrap_err();
        assert!(
            error.contains("missing CFB path entry: WordDocument"),
            "{error}"
        );
    }

    #[test]
    fn doc_streams_reject_unreachable_entries_and_duplicate_names() {
        let (word, table) = minimal_streams();
        let mut unreachable = build_scoped_cfb(&[
            ("WordDocument", word.clone()),
            ("0Table", table.clone()),
            ("Data", vec![0; 16]),
        ]);
        link(&mut unreachable, 2, 72, u32::MAX);
        let error = acquire(&unreachable).unwrap_err();
        assert!(
            error.starts_with("UNSUPPORTED:") && error.contains("CFB"),
            "{error}"
        );
        let duplicate = build_scoped_cfb(&[
            ("WordDocument", word.clone()),
            ("0Table", table),
            ("WordDocument", word),
        ]);
        let error = acquire(&duplicate).unwrap_err();
        assert!(error.contains("duplicate ASCII CFB child name"), "{error}");
    }

    #[test]
    fn native_acquisition_rejects_shifted_and_short_fib_prefixes() {
        for (offset, value) in [(32, 15u16), (62, 23), (152, 0x005c)] {
            let mut word = vec![0; 900];
            super::write_minimal_word97_test_header(&mut word);
            word[offset..offset + 2].copy_from_slice(&value.to_le_bytes());
            assert!(acquisition_error(word).contains("Word FIB"));
        }
    }

    fn formatted_fixture(
        pieces: &[(&str, usize, bool)],
        ranges: &[u32],
        properties: &[&[u8]],
    ) -> serde_json::Value {
        formatted_fixture_kind(pieces, ranges, properties, false)
    }

    /// The fixture story projected by the direct model, as body JSON.
    fn formatted_fixture_kind(
        pieces: &[(&str, usize, bool)],
        ranges: &[u32],
        properties: &[&[u8]],
        paragraph: bool,
    ) -> serde_json::Value {
        with_formatted_fixture(pieces, ranges, properties, paragraph, |story, f| {
            serde_json::to_value(super::direct_model::project_story_for_test(story, f).unwrap())
                .unwrap()
        })
    }

    /// (text, bold, font size in points) of each paragraph's text runs.
    fn text_runs(body: &serde_json::Value) -> Vec<Vec<(String, bool, f64)>> {
        body.as_array()
            .unwrap()
            .iter()
            .filter(|element| element["type"] == "paragraph")
            .map(|paragraph| {
                paragraph["runs"]
                    .as_array()
                    .unwrap()
                    .iter()
                    .map(|run| {
                        (
                            run["text"].as_str().unwrap().to_owned(),
                            run["bold"].as_bool().unwrap(),
                            run["fontSize"].as_f64().unwrap(),
                        )
                    })
                    .collect()
            })
            .collect()
    }

    fn with_formatted_fixture<T>(
        pieces: &[(&str, usize, bool)],
        ranges: &[u32],
        properties: &[&[u8]],
        paragraph: bool,
        visit: impl FnOnce(&super::Story<'_>, &mut super::formatting::Formatting<'_>) -> T,
    ) -> T {
        let mut word = vec![0; 4096];
        let mut clx = vec![2];
        clx.extend(((pieces.len() * 12 + 4) as u32).to_le_bytes());
        let mut cp = 0u32;
        clx.extend(cp.to_le_bytes());
        for (text, _, _) in pieces {
            cp += text.encode_utf16().count() as u32;
            clx.extend(cp.to_le_bytes());
        }
        for (text, fc, compressed) in pieces {
            clx.extend([0, 0]);
            clx.extend(
                (if *compressed {
                    (*fc as u32 * 2) | 0x4000_0000
                } else {
                    *fc as u32
                })
                .to_le_bytes(),
            );
            clx.extend([0, 0]);
            if *compressed {
                word[*fc..*fc + text.len()].copy_from_slice(text.as_bytes());
            } else {
                for (i, unit) in text.encode_utf16().enumerate() {
                    word[*fc + i * 2..*fc + i * 2 + 2].copy_from_slice(&unit.to_le_bytes());
                }
            }
        }
        let mut table = Vec::new();
        table.extend(ranges[0].to_le_bytes());
        table.extend(ranges.last().unwrap().to_le_bytes());
        table.extend(1u32.to_le_bytes());
        let field = if paragraph { 0x106 } else { 0xfe };
        word[field..field + 4].copy_from_slice(&12u32.to_le_bytes());
        let page = &mut word[512..1024];
        for (i, fc) in ranges.iter().enumerate() {
            page[i * 4..i * 4 + 4].copy_from_slice(&fc.to_le_bytes());
        }
        let mut offset = 128;
        for (i, bytes) in properties.iter().enumerate() {
            if bytes.is_empty() {
                continue;
            }
            page[ranges.len() * 4 + i * if paragraph { 13 } else { 1 }] = (offset / 2) as u8;
            let header = if paragraph && bytes.len() % 2 == 0 {
                page[offset + 1] = (bytes.len() / 2) as u8;
                2
            } else {
                page[offset] = if paragraph {
                    bytes.len().div_ceil(2)
                } else {
                    bytes.len()
                } as u8;
                1
            };
            page[offset + header..offset + header + bytes.len()].copy_from_slice(bytes);
            offset += (bytes.len() + header + 1) & !1;
        }
        page[511] = properties.len() as u8;
        let story = super::read_story(&word, &clx, cp as usize).unwrap();
        let mut f = super::formatting::Formatting::read(&word, &table, &[]).unwrap();
        visit(&story, &mut f)
    }

    #[test]
    fn rule_control_formatting_uses_its_character_range_and_piece_reset() {
        with_formatted_fixture(
            &[("\u{3}\u{4}", 2048, false)],
            &[2048, 2050, 2052],
            &[
                &[0x55, 0x08, 1, 0x43, 0x4a, 24, 0],
                &[0x55, 0x08, 0, 0x43, 0x4a, 48, 0],
            ],
            false,
            |story, formatting| {
                let (_, first_fc, _) = story.position(0).unwrap();
                let (_, second_fc, _) = story.position(1).unwrap();
                let first = formatting.direct_rule_control(0, first_fc, 0, &[]).unwrap();
                assert!(first.picture.passive_special());
                assert_eq!(first.run.unwrap().font_size, 12.0);
                let second = formatting
                    .direct_rule_control(0, second_fc, 0, &[])
                    .unwrap();
                assert!(!second.picture.special);
                assert_eq!(second.run.unwrap().font_size, 24.0);
                // PRM1 follows CHPX: an explicit reset removes special meaning,
                // while style-relative inverse uses the style's false default.
                let reset = formatting
                    .direct_rule_control(0, first_fc, 1, &[&[0x55, 0x08, 0]])
                    .unwrap();
                assert!(!reset.picture.special);
                let inverse = formatting
                    .direct_rule_control(0, second_fc, 1, &[&[0x55, 0x08, 0x81]])
                    .unwrap();
                assert!(inverse.picture.special);
            },
        );
    }

    #[test]
    fn text_span_visitor_preserves_piece_and_character_range_boundaries_without_xml() {
        with_formatted_fixture(
            &[("😀A", 1600, false), ("BC", 1500, true)],
            &[1500, 1501, 1502, 1600, 1606],
            &[&[], &[], &[], &[]],
            false,
            |story, f| {
                let mut spans = Vec::new();
                super::visit_text_runs(
                    &story.text,
                    0,
                    story,
                    &mut Some(f),
                    |_, fc, prm| Ok((fc, prm)),
                    |text, fact| {
                        spans.push((text.to_owned(), fact));
                        Ok(())
                    },
                )
                .unwrap();
                assert_eq!(
                    spans,
                    vec![
                        ("😀A".into(), Some((1600, 0))),
                        ("B".into(), Some((1500, 0))),
                        ("C".into(), Some((1501, 0))),
                    ]
                );
            },
        );
    }

    #[test]
    fn text_span_visitor_stops_before_resolving_the_next_span_after_sink_failure() {
        with_formatted_fixture(
            &[("AB", 1500, true)],
            &[1500, 1501, 1502],
            &[&[], &[]],
            false,
            |story, f| {
                let mut resolved = Vec::new();
                let result = super::visit_text_runs(
                    &story.text,
                    0,
                    story,
                    &mut Some(f),
                    |_, fc, _| {
                        resolved.push(fc);
                        Ok(())
                    },
                    |_, _| Err("sink budget exhausted".to_owned()),
                );
                assert_eq!(result.unwrap_err(), "sink budget exhausted");
                assert_eq!(resolved, [1500]);
            },
        );
    }

    #[test]
    fn text_span_visitor_borrows_unformatted_text_and_emits_nothing_for_empty_input() {
        let story = super::Story {
            text: "A😀B".into(),
            pieces: vec![],
            prcs: vec![],
        };
        let mut calls = 0;
        for text in ["", story.text.as_str()] {
            super::visit_text_runs::<()>(
                text,
                0,
                &story,
                &mut None,
                |_, _, _| panic!("no formatting must not resolve properties"),
                |span, fact| {
                    calls += 1;
                    assert_eq!(span, story.text);
                    assert_eq!(span.as_ptr(), story.text.as_ptr());
                    assert!(fact.is_none());
                    Ok(())
                },
            )
            .unwrap();
        }
        assert_eq!(calls, 1);
    }

    #[test]
    fn restores_table_using_the_row_marks_physical_papx() {
        let body = formatted_fixture_kind(
            &[("A\u{7}B\u{7}\u{7}\r", 1500, true)],
            &[1500, 1502, 1504, 1505, 1506],
            &[
                &[0, 0, 0x16, 0x24, 1],
                &[0, 0, 0x16, 0x24, 1],
                &[
                    0, 0, 0x16, 0x24, 1, 0x17, 0x24, 1, 0x21, 0x76, 0, 2, 0xe8, 3,
                ],
                &[],
            ],
            true,
        );
        let body = body.as_array().unwrap();
        assert_eq!(body.len(), 2);
        let table = &body[0];
        assert_eq!(table["type"], "table");
        assert_eq!(table["colWidths"], serde_json::json!([50.0, 50.0]));
        let rows = table["rows"].as_array().unwrap();
        assert_eq!(rows.len(), 1);
        let cells = rows[0]["cells"].as_array().unwrap();
        let texts: Vec<_> = cells
            .iter()
            .map(|cell| text_runs(&cell["content"]))
            .collect();
        assert_eq!(
            texts,
            [
                vec![vec![("A".to_owned(), false, 10.0)]],
                vec![vec![("B".to_owned(), false, 10.0)]]
            ]
        );
        assert_eq!(body[1]["type"], "paragraph");
        assert_eq!(body[1]["runs"], serde_json::json!([]));
    }

    #[test]
    fn formats_reordered_unicode_and_compressed_pieces_by_physical_offsets() {
        let body = formatted_fixture(
            &[("A\r", 1600, false), ("B\r", 1500, true)],
            &[1500, 1502, 1600, 1604],
            &[&[0x35, 8, 1], &[], &[0x43, 0x4a, 40, 0]],
        );
        assert_eq!(
            text_runs(&body),
            [
                vec![("A".to_owned(), false, 20.0)],
                vec![("B".to_owned(), true, 10.0)]
            ]
        );
    }

    #[test]
    fn field_gaps_and_surrogate_pairs_do_not_shift_character_properties() {
        let text = "😀\u{13}HIDDEN\u{14}B\u{15}C\r";
        let end = 1500 + text.encode_utf16().count() as u32 * 2;
        let body = formatted_fixture(
            &[(text, 1500, false)],
            &[1500, 1520, 1522, end],
            &[&[], &[0x35, 8, 1], &[]],
        );
        assert_eq!(
            text_runs(&body),
            [vec![
                ("😀".to_owned(), false, 10.0),
                ("B".to_owned(), true, 10.0),
                ("C".to_owned(), false, 10.0)
            ]]
        );
    }

    #[test]
    fn empty_paragraphs_keep_the_marks_font_size_without_inventing_text() {
        let body = formatted_fixture(
            &[("\r", 1500, false)],
            &[1500, 1502],
            &[&[0x43, 0x4a, 36, 0]],
        );
        assert_eq!(body.as_array().unwrap().len(), 1);
        assert_eq!(body[0]["runs"], serde_json::json!([]));
        assert_eq!(body[0]["paragraphMarkFontFacts"]["fontSize"], 18.0);
        assert_eq!(body[0]["defaultFontSize"], 18.0);
    }

    #[test]
    fn piece_counts_distinguish_syntax_from_resource_limits() {
        for count in [0, 1_000_000, 1_000_001] {
            let size = 4 + count * 12;
            let mut clx = vec![0; 5 + size];
            clx[0] = 2;
            clx[1..5].copy_from_slice(&(size as u32).to_le_bytes());
            for cp in 0..=count {
                clx[5 + cp * 4..9 + cp * 4].copy_from_slice(&(cp as u32).to_le_bytes());
            }
            // A zero-length selected story checks admission without decoding
            // or retaining the million unused pieces.
            let result = super::read_story(&[], &clx, 0);
            match count {
                1_000_000 => assert!(result.is_ok()),
                1_000_001 => assert!(result.err().unwrap().starts_with("LEGACY_RESOURCE_LIMIT:")),
                0 => assert!(result.err().unwrap().starts_with("UNSUPPORTED:")),
                _ => unreachable!(),
            }
        }
    }

    #[test]
    fn clx_counts_distinguish_syntax_from_resource_limits() {
        let (_, one_piece) = minimal_streams();
        for count in [32_768, 32_769] {
            let mut clx = [1, 0, 0].repeat(count);
            clx.extend_from_slice(&one_piece);
            let result = super::read_story(&[], &clx, 0);
            if count == 32_768 {
                assert!(result.is_ok());
            } else {
                assert!(result.err().unwrap().starts_with("LEGACY_RESOURCE_LIMIT:"));
            }
        }
        let mut clx = vec![1, 0, 0x80]; // Negative signed cbGrpprl.
        clx.extend_from_slice(&one_piece);
        assert!(super::read_story(&[], &clx, 0)
            .err()
            .unwrap()
            .starts_with("UNSUPPORTED:"));
    }

    #[test]
    fn limits_the_main_story_character_count_before_decoding() {
        assert!(super::read_story(&[], &[], super::MAX_MAIN_STORY_UNITS + 1)
            .err()
            .unwrap()
            .contains("character budget"));
    }

    #[test]
    fn nested_fields_do_not_rescan_the_entire_stack_per_character() {
        let text = format!(
            "{}hidden{}shown",
            "\u{13}".repeat(20_000),
            "\u{15}".repeat(20_000)
        );
        assert_eq!(
            tokenize_story(&text),
            vec![vec![Token::Text("shown".into())]]
        );
    }

    #[test]
    fn decodes_a_unicode_piece_table() {
        let source = "Hello 日本語\rSecond";
        let units: Vec<u16> = source.encode_utf16().collect();
        let mut word = vec![0u8; 128];
        for (index, unit) in units.iter().enumerate() {
            word[32 + index * 2..34 + index * 2].copy_from_slice(&unit.to_le_bytes());
        }
        let chars = units.len() as u32;
        let mut clx = vec![0x02];
        clx.extend_from_slice(&16u32.to_le_bytes());
        clx.extend_from_slice(&0u32.to_le_bytes());
        clx.extend_from_slice(&chars.to_le_bytes());
        clx.extend_from_slice(&0u16.to_le_bytes());
        clx.extend_from_slice(&32u32.to_le_bytes());
        clx.extend_from_slice(&0u16.to_le_bytes());
        assert_eq!(
            decode_piece_table(&word, &clx, units.len()).unwrap(),
            source
        );
        let range = super::read_story_range(&word, &clx, 6, 3).unwrap();
        assert_eq!(range.text, "日本語");
        assert_eq!(range.position(0).unwrap().1, 44);
        assert_eq!(range.position(2).unwrap().1, 48);
        assert!(range.position(3).is_none());
        assert!(super::read_story_range(&word, &clx, units.len(), 1).is_err());
        assert!(super::read_story_range(&word, &clx, usize::MAX, 1).is_err());
        assert!(super::read_story_range(&word, &clx, 0, super::MAX_MAIN_STORY_UNITS + 1).is_err());
    }

    #[test]
    fn keeps_only_displayed_field_results() {
        let paragraphs = tokenize_story("A\u{13} HYPERLINK hidden\u{14}visible\u{15}\tB\rC");
        assert_eq!(
            paragraphs,
            vec![
                vec![
                    Token::Text("A".into()),
                    Token::Text("visible".into()),
                    Token::Tab,
                    Token::Text("B".into())
                ],
                vec![Token::Text("C".into())],
            ]
        );
    }
}
