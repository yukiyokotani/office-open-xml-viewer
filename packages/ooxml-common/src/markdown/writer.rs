//! The bounded sink every Markdown projection writes to, and the constructs
//! the DOCX, PPTX and XLSX projections build in the same way.

use super::{escape_inline, escape_text, split_lines, TextContext};
use std::cell::Cell;
use std::fmt;
use std::rc::Rc;

/// Section that collects review comments behind the projected content.
pub const REVIEW_COMMENTS_HEADING: &str = "\n## Review comments\n\n";

struct Budget {
    limit: u64,
    observed: Cell<u64>,
    exceeded: Cell<bool>,
}

/// UTF-8 Markdown sink that stops retaining bytes at a ceiling. Public
/// conversion paths report the crossing through the package's resource
/// governor; this writer keeps an oversized projection from being materialized
/// before that report.
pub struct MarkdownWriter {
    value: String,
    budget: Rc<Budget>,
}

impl MarkdownWriter {
    pub fn new(limit: u64) -> Self {
        Self {
            value: String::new(),
            budget: Rc::new(Budget {
                limit,
                observed: Cell::new(0),
                exceeded: Cell::new(false),
            }),
        }
    }

    /// An empty writer charged to the same ceiling, for a section that is
    /// collected beside the running text and appended to it at the end.
    pub fn sharing_budget(&self) -> Self {
        Self {
            value: String::new(),
            budget: Rc::clone(&self.budget),
        }
    }

    /// Bytes offered so far to all writers of this budget, up to and including
    /// the write that crossed the ceiling.
    pub fn observed(&self) -> u64 {
        self.budget.observed.get()
    }

    /// Whether the ceiling was crossed. Nothing is retained from the crossing
    /// write on, so long loops stop here.
    pub fn exceeded(&self) -> bool {
        self.budget.exceeded.get()
    }

    pub fn into_string(self) -> String {
        self.value
    }

    pub fn push_str(&mut self, value: &str) {
        if self.exceeded() {
            return;
        }
        let observed = self
            .observed()
            .saturating_add(u64::try_from(value.len()).unwrap_or(u64::MAX));
        self.budget.observed.set(observed);
        if observed > self.budget.limit {
            self.budget.exceeded.set(true);
            return;
        }
        self.value.push_str(value);
    }

    pub fn push(&mut self, value: char) {
        let mut encoded = [0; 4];
        self.push_str(value.encode_utf8(&mut encoded));
    }

    /// Write one GFM table row. `cells` are projected Markdown already
    /// ([`TextContext::TableCell`]); they are drawn one at a time, and no more
    /// of them once the ceiling is crossed, so a wide row of long cells is
    /// never assembled beyond the budget.
    pub fn table_row<C: AsRef<str>>(&mut self, cells: impl IntoIterator<Item = C>) {
        if self.exceeded() {
            return;
        }
        self.push_str("| ");
        for (index, cell) in cells.into_iter().enumerate() {
            if index > 0 {
                self.push_str(" | ");
            }
            self.push_str(cell.as_ref());
            if self.exceeded() {
                return;
            }
        }
        self.push_str(" |\n");
    }

    /// Write the GFM delimiter row that follows a table's header row.
    pub fn table_delimiter(&mut self, columns: usize) {
        self.table_row(std::iter::repeat_n("---", columns));
    }

    /// Write one review comment as a block quote nested `depth` deep: the
    /// author in bold with the converter's own `status` behind it, an empty
    /// line, then the text line by line.
    pub fn quoted_comment(&mut self, depth: usize, author: &str, text: &str, status: &str) {
        self.quote_prefix(depth);
        self.push_str(" **");
        self.push_str(&escape_inline(&author.replace(['\r', '\n'], " ")));
        self.push_str("**");
        self.push_str(status);
        self.push('\n');
        self.quote_prefix(depth);
        self.push('\n');
        if text.is_empty() {
            self.quote_prefix(depth);
            self.push('\n');
            return;
        }
        for line in split_lines(text) {
            if self.exceeded() {
                return;
            }
            self.quote_prefix(depth);
            self.push(' ');
            self.push_str(&escape_text(line, TextContext::Inline));
            self.push('\n');
        }
    }

    fn quote_prefix(&mut self, depth: usize) {
        for _ in 0..depth {
            self.push('>');
            if self.exceeded() {
                return;
            }
        }
    }
}

impl fmt::Write for MarkdownWriter {
    fn write_str(&mut self, value: &str) -> fmt::Result {
        self.push_str(value);
        if self.exceeded() {
            Err(fmt::Error)
        } else {
            Ok(())
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn writer_counts_utf8_bytes_and_stops_at_the_first_crossing() {
        let mut output = MarkdownWriter::new(3);
        output.push_str("é");
        assert!(!output.exceeded());
        output.push_str("é");
        output.push_str("ignored after crossing");

        assert_eq!(output.observed(), 4);
        assert!(output.exceeded());
        assert_eq!(output.into_string(), "é");
    }

    #[test]
    fn writers_sharing_a_budget_enforce_one_combined_ceiling() {
        let mut body = MarkdownWriter::new(6);
        let mut comments = body.sharing_budget();
        body.push_str("body");
        comments.push_str("ok");
        comments.push_str("x");
        body.push_str("ignored");

        assert_eq!(body.observed(), 7);
        assert_eq!(body.into_string(), "body");
        assert_eq!(comments.into_string(), "ok");
    }

    #[test]
    fn a_row_past_the_ceiling_draws_no_further_cells() {
        let drawn = Cell::new(0);
        let mut out = MarkdownWriter::new(1 << 20);
        out.table_row((0..16_384).map(|_| {
            drawn.set(drawn.get() + 1);
            "c".repeat(32_767)
        }));
        assert!(out.exceeded());
        // The 32nd cell of 32,767 bytes crosses 1 MiB.
        assert_eq!(drawn.get(), 32);
        // Nor does a later row draw its first cell.
        out.table_row(std::iter::once_with(|| {
            drawn.set(drawn.get() + 1);
            "c"
        }));
        assert_eq!(drawn.get(), 32);
        assert!(out.into_string().len() <= 1 << 20);
    }
}
