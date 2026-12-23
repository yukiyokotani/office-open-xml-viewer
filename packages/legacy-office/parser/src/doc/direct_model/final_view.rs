//! The final view of tracked deletions that remove a paragraph mark or a row.
//!
//! The rules are the DOCX parser's (`final_view.rs` there, measured on Word's
//! PDF exports): a paragraph whose mark is deleted joins the next one, which
//! gives the paragraph properties; a deleted row is gone. Word's PDFs of the
//! same documents saved as DOC show the same.
//!
//! The rule is applied to the paragraphs of a story before any property is
//! resolved. A run finds its direct formatting by its own character position,
//! so a moved run keeps it and takes the style of the paragraph it joins.
//! The boundary cases take the properties of another paragraph (`Borrowed`):
//! - Kept text before a table stays outside it, with the properties of the
//!   table's first paragraph, without its number and space after.
//! - Kept text before a paragraph that starts a page stays on the page before
//!   it, with that paragraph's properties, without its number.
//! - Two tables stay two, each with its own properties and grid, when nothing
//!   is left between them (`Paragraph::table`).
//! - A cell keeps its last paragraph, with the formatting of its own mark. In
//!   a row's last cell it has the document defaults, in another one the
//!   properties of the next cell's first paragraph, without its number.
//! - At the end of a story kept text has the default style without its space
//!   after; paragraphs that show nothing leave nothing. A story and the last
//!   section never become empty.
//!
//! Deletions of a dropped paragraph or row move to the paragraph that follows
//! (at the end of a story, the one before), so that a revision can be located.
//! They show nothing there, and of their text one character stays.

use crate::doc::{formatting::Formatting, unsupported, visit_text_runs, Paragraph, Story, Token};

/// Where a paragraph takes its properties from, if not from its own mark.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(in crate::doc) struct Borrowed {
    /// The mark whose paragraph properties apply; without one, the defaults.
    pub(in crate::doc) from: Option<usize>,
    pub(in crate::doc) place: Place,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(in crate::doc) enum Place {
    BeforeTable,
    BeforePageBreak,
    CellEnd,
    StoryEnd,
}

/// Which story the paragraphs are, for what its end and its pages do.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum Kind {
    Main,
    Page,
    Note,
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum End {
    Paragraph,
    Cell,
    Row,
}

struct Facts {
    depth: usize,
    end: End,
    deleted: bool,
}

/// Paragraphs with a deleted mark, waiting for the paragraph they join.
#[derive(Default)]
struct Pending {
    tokens: Vec<(Token, usize)>,
    shown: bool,
    /// The last such paragraph's mark.
    mark: Option<usize>,
}

/// An open table, or a run of adjacent ones.
struct Level {
    ordinal: usize,
    /// The text before the table, until a row that stays tells its place.
    before: Pending,
    /// Indices of the first paragraph of the table, the row and the cell.
    table: usize,
    row: usize,
    cell: usize,
    has_row: bool,
    /// The row's cells: their first paragraph, and their last one where its
    /// mark is deleted.
    cells: Vec<(usize, Option<usize>)>,
    pending: Pending,
}

struct Resolver<'r, 's, 'f> {
    story: &'r Story<'s>,
    formatting: &'r mut Formatting<'f>,
    kind: Kind,
    out: Vec<Paragraph>,
    levels: Vec<Level>,
    /// Those opened so far.
    tables: usize,
    /// Outside tables.
    pending: Pending,
}

/// `paragraphs` as the view without markup shows them.
pub(super) fn resolve(
    story: &Story<'_>,
    formatting: &mut Formatting<'_>,
    paragraphs: Vec<Paragraph>,
    kind: Kind,
) -> Result<Vec<Paragraph>, String> {
    let mut facts = Vec::with_capacity(paragraphs.len());
    for paragraph in &paragraphs {
        let (_, fc, piece) = story
            .position(paragraph.end_cp)
            .ok_or_else(|| unsupported("Word paragraph mark outside piece table"))?;
        let table = formatting.table_properties_native(fc, piece.prm, &story.prcs)?;
        let depth = table.depth()?;
        let end = match (depth, paragraph.mark) {
            (0, _) => End::Paragraph,
            (1, '\u{7}') if table.row_end => End::Row,
            (1, '\u{7}') => End::Cell,
            (2.., '\r') if table.inner_row => End::Row,
            (2.., '\r') if table.inner_cell => End::Cell,
            _ => End::Paragraph,
        };
        facts.push(Facts {
            depth,
            end,
            deleted: is_deleted(story, formatting, paragraph.end_cp)?,
        });
    }
    if !facts.iter().any(|facts| facts.deleted) {
        return Ok(paragraphs);
    }
    let mut resolver = Resolver {
        story,
        formatting,
        kind,
        out: Vec::with_capacity(paragraphs.len()),
        levels: Vec::new(),
        tables: 0,
        pending: Pending::default(),
    };
    for (paragraph, facts) in paragraphs.into_iter().zip(facts) {
        resolver.paragraph(paragraph, &facts)?;
    }
    resolver.finish()
}

fn is_deleted(
    story: &Story<'_>,
    formatting: &mut Formatting<'_>,
    cp: usize,
) -> Result<bool, String> {
    let (_, fc, piece) = story
        .position(cp)
        .ok_or_else(|| unsupported("Word character outside piece table"))?;
    let revision = formatting.direct_revision(0, None, fc, piece.prm, &story.prcs)?;
    Ok(revision.is_some_and(|revision| revision.kind == "deletion"))
}

impl Resolver<'_, '_, '_> {
    fn paragraph(&mut self, mut paragraph: Paragraph, facts: &Facts) -> Result<(), String> {
        while self.levels.len() > facts.depth {
            self.close_table();
        }
        while self.levels.len() < facts.depth {
            let first = self.out.len();
            let before = std::mem::take(self.pending());
            self.levels.push(Level {
                ordinal: self.tables,
                before,
                table: first,
                row: first,
                cell: first,
                has_row: false,
                cells: Vec::new(),
                pending: Pending::default(),
            });
            self.tables += 1;
        }
        if facts.end == End::Row {
            return self.row_end(paragraph, facts.deleted);
        }
        if facts.end == End::Paragraph && facts.deleted {
            let tokens = std::mem::take(&mut paragraph.tokens);
            let (tokens, shown) = self.places(tokens, true)?;
            let pending = self.pending();
            pending.tokens.extend(tokens);
            pending.shown |= shown;
            pending.mark = Some(paragraph.end_cp);
            return Ok(());
        }
        let pending = std::mem::take(self.pending());
        let mut tokens = pending.tokens;
        if let Some(mark) = pending.mark.filter(|_| pending.shown) {
            if facts.depth == 0 && self.kind == Kind::Main && self.starts_page(paragraph.end_cp)? {
                self.out.push(Paragraph {
                    tokens: std::mem::take(&mut tokens),
                    end_cp: mark,
                    mark: '\r',
                    table: 0,
                    borrowed: Some(Borrowed {
                        from: Some(paragraph.end_cp),
                        place: Place::BeforePageBreak,
                    }),
                });
            }
        }
        tokens.append(&mut paragraph.tokens);
        paragraph.tokens = tokens;
        self.out.push(paragraph);
        if facts.end == End::Cell {
            let last = self.out.len() - 1;
            let level = self.levels.last_mut().expect("a cell is in a table");
            level
                .cells
                .push((level.cell, facts.deleted.then_some(last)));
            level.cell = last + 1;
        }
        Ok(())
    }

    fn row_end(&mut self, mut paragraph: Paragraph, deleted: bool) -> Result<(), String> {
        let level = self.levels.last_mut().expect("a row is in a table");
        let cells = std::mem::take(&mut level.cells);
        if deleted {
            let row = level.row;
            let mut dropped = std::mem::take(&mut level.pending).tokens;
            for paragraph in self.out.split_off(row) {
                dropped.extend(self.places(paragraph.tokens, false)?.0);
            }
            let level = self.levels.last_mut().expect("a row is in a table");
            level.cell = row;
            // Wherever the text before the table ends, this shows nothing.
            level.before.tokens.extend(dropped);
            return Ok(());
        }
        // From the last cell on: the end of a cell reads the next one.
        let mut next = None;
        for (first, last) in cells.into_iter().rev() {
            if let Some(last) = last {
                self.out[last].borrowed = Some(Borrowed {
                    from: next,
                    place: Place::CellEnd,
                });
            }
            next = self.out.get(first).and_then(properties_of);
        }
        let level = self.levels.last_mut().expect("a row is in a table");
        paragraph.table = level.ordinal;
        self.out.push(paragraph);
        if !std::mem::replace(&mut level.has_row, true) {
            if let Some(mark) = level.before.mark.filter(|_| level.before.shown) {
                let before = std::mem::take(&mut level.before);
                let kept = Paragraph {
                    tokens: before.tokens,
                    end_cp: mark,
                    mark: '\r',
                    table: 0,
                    borrowed: Some(Borrowed {
                        from: next,
                        place: Place::BeforeTable,
                    }),
                };
                self.out.insert(level.table, kept);
            }
        }
        level.row = self.out.len();
        level.cell = level.row;
        Ok(())
    }

    /// The table's rows are over. What shows nothing waits for the paragraph
    /// after it, as text before a table without a remaining row does.
    fn close_table(&mut self) {
        let level = self.levels.pop().expect("an open table");
        let mut before = level.before;
        if level.has_row {
            before.mark = None;
        }
        *self.pending() = before;
    }

    /// Of the paragraphs in the innermost open cell, or outside tables.
    fn pending(&mut self) -> &mut Pending {
        match self.levels.last_mut() {
            Some(level) => &mut level.pending,
            None => &mut self.pending,
        }
    }

    fn finish(mut self) -> Result<Vec<Paragraph>, String> {
        while !self.levels.is_empty() {
            self.close_table();
        }
        let pending = std::mem::take(&mut self.pending);
        match pending.mark {
            Some(end_cp) if pending.shown || self.out.is_empty() => {
                let borrowed = (self.kind != Kind::Note).then_some(Borrowed {
                    from: None,
                    place: Place::StoryEnd,
                });
                self.out.push(Paragraph {
                    tokens: pending.tokens,
                    end_cp,
                    mark: '\r',
                    table: 0,
                    borrowed,
                });
            }
            // The last paragraph; a table ends with the mark of its row.
            _ => {
                let last =
                    self.out.iter_mut().rev().find(|paragraph| {
                        paragraph.mark != '\u{7}' || !paragraph.tokens.is_empty()
                    });
                if let Some(last) = last {
                    last.tokens.extend(pending.tokens);
                }
            }
        }
        Ok(self.out)
    }

    fn starts_page(&mut self, mark: usize) -> Result<bool, String> {
        let (_, fc, piece) = self
            .story
            .position(mark)
            .ok_or_else(|| unsupported("Word paragraph mark outside piece table"))?;
        let style = self.formatting.paragraph_style(fc)?;
        self.formatting
            .page_break_before(style, fc, piece.prm, &self.story.prcs)
    }

    /// Tokens for another paragraph, and whether the view shows any of them.
    /// Of deleted text the first character stays; without `kept` nothing else
    /// does.
    fn places(
        &mut self,
        tokens: Vec<(Token, usize)>,
        kept: bool,
    ) -> Result<(Vec<(Token, usize)>, bool), String> {
        let mut out = Vec::with_capacity(tokens.len());
        let mut shown = false;
        for (token, cp) in tokens {
            let Token::Text(text) = token else {
                let deleted = is_deleted(self.story, self.formatting, cp)?;
                shown |= !deleted;
                if kept || deleted {
                    out.push((token, cp));
                }
                continue;
            };
            let story = self.story;
            let mut at = cp;
            visit_text_runs(
                &text,
                cp,
                story,
                &mut Some(&mut *self.formatting),
                |formatting, fc, prm| formatting.direct_revision(0, None, fc, prm, &story.prcs),
                |part, revision| {
                    let deleted = revision
                        .flatten()
                        .is_some_and(|revision| revision.kind == "deletion");
                    shown |= !deleted;
                    if deleted {
                        out.push((Token::Text(part.chars().take(1).collect()), at));
                    } else if kept {
                        out.push((Token::Text(part.to_string()), at));
                    }
                    at += part.encode_utf16().count();
                    Ok(())
                },
            )?;
        }
        Ok((out, shown))
    }
}

/// The mark that gives `paragraph` its properties, if one does.
fn properties_of(paragraph: &Paragraph) -> Option<usize> {
    match paragraph.borrowed {
        Some(borrowed) => borrowed.from,
        None => Some(paragraph.end_cp),
    }
}
