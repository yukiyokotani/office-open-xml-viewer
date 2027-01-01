//! Representation-independent MS-DOC table grammar and grid planning.
//!
//! [MS-DOC] 2.4.3 encodes cells and rows with paragraph marks. This module is
//! the single owner of that nesting grammar and of the union-grid construction
//! used by the direct model producer.

use std::borrow::Borrow;

use super::{
    table::{
        continues_horizontal_merge, starts_horizontal_merge, Cell, PreferredIndent, Properties, Row,
    },
    unsupported,
};

pub(super) trait Payload: Default {
    fn append<A: FnMut(usize) -> Result<(), String>>(
        &mut self,
        other: Self,
        admit: &mut A,
    ) -> Result<(), String>;
    fn is_empty(&self) -> bool;
}

struct Pending<P, R> {
    rows: Vec<RawRow<P, R>>,
    cells: Vec<P>,
    cell: P,
    /// Frame key of the current row's first cell's first paragraph at this
    /// depth, once that paragraph has been seen.
    first: Option<FirstParagraph>,
}

impl<P: Default, R> Default for Pending<P, R> {
    fn default() -> Self {
        Self {
            rows: Vec::new(),
            cells: Vec::new(),
            cell: P::default(),
            first: None,
        }
    }
}

/// [MS-DOC] 2.4.3 row-identity operands of the first paragraph of a row's
/// first cell: the effective values of sprmPPc, sprmPDxaAbs, sprmPDyaAbs,
/// sprmPDxaWidth, sprmPWHeightAbs, sprmPDcs, sprmPWr, sprmPDxaFromText,
/// sprmPDyaFromText, sprmPFLocked, sprmPFNoAllowOverlap and
/// sprmPFrameTextFlow after the paragraph's complete cascade. The paragraph
/// frame owner normalizes ignored operand bits; equality is value equality,
/// independent of which cascade layer supplied a value.
///
/// `anchors` keeps sprmPPc absence distinct: MS-DOC 2.6.2 gives sprmPPc no
/// default, so an absent anchor cannot be equated with any authored one.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub(super) struct FrameKey {
    pub(super) anchors: Option<u8>,
    pub(super) x: i16,
    pub(super) y: i16,
    pub(super) width: u16,
    pub(super) height: u16,
    pub(super) drop_cap: u16,
    pub(super) wrap: u8,
    pub(super) horizontal_space: u16,
    pub(super) vertical_space: u16,
    pub(super) locked: bool,
    pub(super) no_overlap: bool,
    pub(super) text_flow: u16,
}

impl FrameKey {
    /// Whether two adjacent rows' first-paragraph frames continue one table.
    /// Rows differing only by sprmPPc presence have no specified outcome and
    /// fail closed instead of guessing an anchor default.
    fn continues(&self, other: &Self) -> Result<bool, String> {
        if self.anchors.is_some() != other.anchors.is_some()
            && (Self {
                anchors: None,
                ..*self
            }) == (Self {
                anchors: None,
                ..*other
            })
        {
            return Err(unsupported(
                "Word table rows differ only by an unspecified frame anchor",
            ));
        }
        Ok(self == other)
    }
}

/// The row's first-cell first paragraph: its frame key and, when the caller
/// supplied one, its story paragraph ordinal.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub(super) struct FirstParagraph {
    pub(super) paragraph: Option<usize>,
    pub(super) frame: FrameKey,
}

pub(super) struct Assembler<P, R = Row> {
    stack: Vec<Pending<P, R>>,
    body: P,
    rows: usize,
}

#[cfg(test)]
pub(super) struct Event<P>(pub(super) Vec<LogicalTable<P>>);

/// Grammar-complete logical tables before union-grid planning and merge
/// projection. Ownership lets a raw consumer avoid geometry planning entirely;
/// planned consumers move the same rows onward without cloning them.
pub(super) struct RawEvent<P, R = Row>(pub(super) Vec<RawTable<P, R>>);

pub(super) struct RawTable<P, R = Row> {
    /// Exact nesting depth owned by the table grammar, not row formatting.
    pub(super) depth: usize,
    pub(super) rows: Vec<RawRow<P, R>>,
}

pub(super) struct RawRow<P, R = Row> {
    pub(super) source: R,
    pub(super) cells: Vec<P>,
    #[allow(dead_code)] // Consumed by the subsequent table-context indexing slice.
    pub(super) ttp_id: Option<usize>,
    pub(super) first: FirstParagraph,
}

pub(super) struct LogicalTable<P> {
    pub(super) depth: usize,
    pub(super) grid: Vec<i32>,
    pub(super) origin: i32,
    pub(super) rows: Vec<PlannedRow<P>>,
}

pub(super) struct PlannedRow<P> {
    pub(super) source: Row,
    pub(super) grid_before: usize,
    pub(super) width_before: i32,
    pub(super) grid_after: usize,
    pub(super) width_after: i32,
    pub(super) is_header: bool,
    pub(super) source_cell_count: usize,
    pub(super) cells: Vec<PlannedCell<P>>,
}

pub(super) struct PlannedCell<P> {
    pub(super) source: Cell,
    pub(super) source_index: usize,
    pub(super) source_end: usize,
    /// Merged physical width, asserted by the grid-planning tests.
    #[cfg(test)]
    pub(super) width: i32,
    pub(super) grid_span: usize,
    pub(super) vertical: u16,
    pub(super) content: P,
}

impl<P: Payload, R: Borrow<Row>> Assembler<P, R> {
    pub(super) fn new() -> Self {
        Self {
            stack: Vec::new(),
            body: P::default(),
            rows: 0,
        }
    }

    /// `frame` is called once per row, for the first paragraph at the row's
    /// depth in its first cell ([MS-DOC] 2.4.3), including an empty
    /// cell-mark-only paragraph; paragraphs of tables nested before it are
    /// not that cell's paragraphs.
    #[allow(clippy::too_many_arguments)]
    pub(super) fn push_raw<E, F, A>(
        &mut self,
        props: Properties<R>,
        mark: char,
        paragraph: P,
        // The TTP mark retains it as the row source; the first paragraph of
        // the first cell retains it as the row's frame source.
        source_id: Option<usize>,
        frame: &mut F,
        mut emit: E,
        admit: &mut A,
    ) -> Result<bool, String>
    where
        E: FnMut(RawEvent<P, R>, &mut A) -> Result<P, String>,
        F: FnMut() -> Result<FrameKey, String>,
        A: FnMut(usize) -> Result<(), String>,
    {
        let depth = props.depth()?;
        while self.stack.len() > depth {
            self.close(&mut emit, admit)?;
        }
        while self.stack.len() < depth {
            reserve_one(&mut self.stack, admit)?;
            self.stack.push(Pending::default());
        }
        if depth == 0 {
            self.body.append(paragraph, admit)?;
            return Ok(true);
        }
        let row_end = if depth == 1 {
            mark == '\u{7}' && props.row_end
        } else {
            mark == '\r' && props.inner_row
        };
        let cell_end = if depth == 1 {
            mark == '\u{7}'
        } else {
            mark == '\r' && props.inner_cell
        };
        let current = self.stack.last_mut().expect("open table");
        if row_end {
            self.rows = self.rows.checked_add(1).ok_or("OUTPUT_TOO_LARGE")?;
            if self.rows > 100_000 {
                return Err(crate::rejection::resource("Word table row budget exceeded"));
            }
            if !current.cell.is_empty()
                || current.cells.len() != props.row.borrow().cells.len()
                || current.cells.is_empty()
            {
                return Err(unsupported("Word row definition does not match cell marks"));
            }
            let first = current
                .first
                .take()
                .ok_or_else(|| unsupported("Word table row lacks a first cell paragraph"))?;
            reserve_one(&mut current.rows, admit)?;
            current.rows.push(RawRow {
                source: props.row,
                cells: std::mem::take(&mut current.cells),
                ttp_id: source_id,
                first,
            });
        } else {
            if current.first.is_none() {
                current.first = Some(FirstParagraph {
                    paragraph: source_id,
                    frame: frame()?,
                });
            }
            current.cell.append(paragraph, admit)?;
            if cell_end {
                if current.cells.len() >= 63 {
                    return Err(crate::rejection::resource("too many Word table cell marks"));
                }
                reserve_one(&mut current.cells, admit)?;
                current.cells.push(std::mem::take(&mut current.cell));
            }
        }
        Ok(!row_end)
    }

    fn close<E, A>(&mut self, emit: &mut E, admit: &mut A) -> Result<(), String>
    where
        E: FnMut(RawEvent<P, R>, &mut A) -> Result<P, String>,
        A: FnMut(usize) -> Result<(), String>,
    {
        let depth = self.stack.len();
        let pending = self.stack.pop().expect("open table");
        if !pending.cell.is_empty() || !pending.cells.is_empty() || pending.first.is_some() {
            return Err(unsupported("unterminated Word table row"));
        }
        let mut tables = Vec::new();
        let mut rows = pending.rows.into_iter().peekable();
        while let Some(first) = rows.next() {
            let mut group = Vec::new();
            reserve_one(&mut group, admit)?;
            group.push(first);
            while let Some(row) = rows.peek() {
                if !same_table(group.last().expect("open group"), row)? {
                    break;
                }
                reserve_one(&mut group, admit)?;
                group.push(rows.next().expect("peeked row"));
            }
            reserve_one(&mut tables, admit)?;
            tables.push(RawTable { depth, rows: group });
        }
        let payload = emit(RawEvent(tables), admit)?;
        if let Some(parent) = self.stack.last_mut() {
            parent.cell.append(payload, admit)?;
        } else {
            self.body.append(payload, admit)?;
        }
        Ok(())
    }

    pub(super) fn finish_raw<E, A>(mut self, mut emit: E, admit: &mut A) -> Result<P, String>
    where
        E: FnMut(RawEvent<P, R>, &mut A) -> Result<P, String>,
        A: FnMut(usize) -> Result<(), String>,
    {
        while !self.stack.is_empty() {
            self.close(&mut emit, admit)?;
        }
        Ok(self.body)
    }
}

#[cfg(test)]
impl<P: Payload> Assembler<P> {
    pub(super) fn push<F, K, A>(
        &mut self,
        props: Properties,
        mark: char,
        paragraph: P,
        frame: &mut K,
        mut emit: F,
        admit: &mut A,
    ) -> Result<bool, String>
    where
        F: FnMut(Event<P>) -> Result<P, String>,
        K: FnMut() -> Result<FrameKey, String>,
        A: FnMut(usize) -> Result<(), String>,
    {
        self.push_raw(
            props,
            mark,
            paragraph,
            None,
            frame,
            |raw, admit| emit(plan_event(raw, admit)?),
            admit,
        )
    }

    pub(super) fn finish<F, A>(self, mut emit: F, admit: &mut A) -> Result<P, String>
    where
        F: FnMut(Event<P>) -> Result<P, String>,
        A: FnMut(usize) -> Result<(), String>,
    {
        self.finish_raw(|raw, admit| emit(plan_event(raw, admit)?), admit)
    }
}

/// [MS-DOC] 2.4.3: two adjacent rows of one depth continue a table unless
/// their sprmTIpgp, sprmTIstd, directionality or table position/wrapping
/// operands differ (the row identity), or, when neither row specifies
/// nondefault position/wrapping, their first-cell first paragraphs differ in
/// a frame property. A positioned row's own placement is authoritative.
/// Range-level sdttPara protection bookmarks are not acquired by this
/// producer; their grouping rule is not implemented.
fn same_table<P, R: Borrow<Row>>(
    previous: &RawRow<P, R>,
    next: &RawRow<P, R>,
) -> Result<bool, String> {
    let (a, b) = (previous.source.borrow(), next.source.borrow());
    if a.bidi != b.bidi || a.identity != b.identity {
        return Ok(false);
    }
    if a.position.specifies_nondefault_placement() || b.position.specifies_nondefault_placement() {
        return Ok(true);
    }
    previous.first.frame.continues(&next.first.frame)
}

#[cfg(test)]
fn plan_event<P: Default, A: FnMut(usize) -> Result<(), String>>(
    RawEvent(raw_tables): RawEvent<P>,
    admit: &mut A,
) -> Result<Event<P>, String> {
    let mut tables = Vec::new();
    reserve_exact(&mut tables, raw_tables.len(), admit)?;
    for raw in raw_tables {
        tables.push(plan(raw, admit)?);
    }
    Ok(Event(tables))
}

pub(super) fn plan<P: Default, A: FnMut(usize) -> Result<(), String>>(
    raw: RawTable<P>,
    admit: &mut A,
) -> Result<LogicalTable<P>, String> {
    let depth = raw.depth;
    let rows = raw.rows;
    let (boundaries, _) = grid_boundaries(&rows, admit)?;
    let grid_len = boundaries.iter().try_fold(0usize, |sum, (_, count)| {
        sum.checked_add(*count).ok_or("OUTPUT_TOO_LARGE")
    })?;
    if grid_len > 65_536 {
        return Err(crate::rejection::resource(
            "Word table grid budget exceeded",
        ));
    }
    let mut grid = Vec::new();
    reserve_exact(&mut grid, grid_len, admit)?;
    for (edge, count) in boundaries {
        grid.extend(std::iter::repeat_n(edge, count));
    }
    if grid.len() < 2 {
        return Err(unsupported("Word table has no cell boundaries"));
    }
    let origin = grid[0];
    // The table extent is validated for overflow even though no consumer
    // reads it.
    grid[grid.len() - 1]
        .checked_sub(origin)
        .ok_or("OUTPUT_TOO_LARGE")?;
    let mut header_prefix = true;
    let mut planned_rows = Vec::new();
    reserve_exact(&mut planned_rows, rows.len(), admit)?;
    for RawRow {
        source: mut row,
        cells: contents,
        ttp_id: _,
        first: _,
    } in rows
    {
        // MS-DOC 2.9.102 permits the cell-width sum for the Dxa bound.
        // This direct geometry profile uses the final per-row sum, not the
        // union grid (which also contains other rows' offsets).
        // Validate after the complete cascade and width mutations, while all
        // source cells, including merged continuations, are still retained.
        if let Some(indent @ PreferredIndent::Dxa(_)) = row.preferred_indent {
            let width = row.cells.iter().try_fold(0i32, |sum, cell| {
                sum.checked_add(cell.width).ok_or("OUTPUT_TOO_LARGE")
            })?;
            indent.check_row_width(width)?;
        }
        let edge = row.origin();
        let before = grid.partition_point(|value| *value < edge);
        let mut cell_grid = Vec::new();
        reserve_exact(
            &mut cell_grid,
            row.cells.len().checked_add(1).ok_or("OUTPUT_TOO_LARGE")?,
            admit,
        )?;
        cell_grid.push(before);
        let mut endpoint = edge;
        for cell in &row.cells {
            endpoint = endpoint.checked_add(cell.width).ok_or("OUTPUT_TOO_LARGE")?;
            let next = if cell.width == 0 {
                cell_grid
                    .last()
                    .copied()
                    .unwrap()
                    .checked_add(1)
                    .ok_or("OUTPUT_TOO_LARGE")?
            } else {
                grid.partition_point(|value| *value < endpoint)
            };
            cell_grid.push(next);
        }
        let after = grid.len() - 1 - cell_grid.last().copied().unwrap();
        header_prefix &= row.header;
        let source_cells = std::mem::take(&mut row.cells);
        let source_cell_count = source_cells.len();
        let mut cells = Vec::new();
        reserve_exact(&mut cells, source_cells.len(), admit)?;
        let mut entries = source_cells
            .into_iter()
            .zip(contents)
            .enumerate()
            .peekable();
        while let Some((i, (mut source, content))) = entries.next() {
            let mut end = i + 1;
            let mut width = source.width;
            if starts_horizontal_merge(source.flags) {
                while entries
                    .peek()
                    .is_some_and(|(_, (cell, _))| continues_horizontal_merge(cell.flags))
                {
                    let (_, (mut continued, _discarded_content)) =
                        entries.next().expect("peeked cell");
                    // The merged cell ends at the right edge of its last cell:
                    // fdo68967 and tdf106799 store the outer right border
                    // there and zero in the first cell.
                    source.borders[3] = continued.borders[3].take();
                    width = width
                        .checked_add(continued.width)
                        .ok_or("OUTPUT_TOO_LARGE")?;
                    end += 1;
                }
            }
            // The merged width is always validated for overflow.
            #[cfg(not(test))]
            let _ = width;
            let vertical = (source.flags >> 5) & 3;
            cells.push(PlannedCell {
                source,
                source_index: i,
                source_end: end,
                #[cfg(test)]
                width,
                grid_span: cell_grid[end] - cell_grid[i],
                vertical,
                content,
            });
        }
        planned_rows.push(PlannedRow {
            grid_before: before,
            width_before: edge.checked_sub(origin).ok_or("OUTPUT_TOO_LARGE")?,
            grid_after: after,
            width_after: grid[grid.len() - 1]
                .checked_sub(endpoint)
                .ok_or("OUTPUT_TOO_LARGE")?,
            is_header: header_prefix,
            source_cell_count,
            source: row,
            cells,
        });
    }
    Ok(LogicalTable {
        depth,
        grid,
        origin,
        rows: planned_rows,
    })
}

/// Collect every row edge into one pre-admitted scratch vector, sort once, then
/// coalesce `(edge,row)` groups to the maximum duplicate multiplicity observed
/// in any row. Work is O(edges log edges); retained union size remains capped.
fn grid_boundaries<P, A: FnMut(usize) -> Result<(), String>>(
    rows: &[RawRow<P>],
    admit: &mut A,
) -> Result<(Vec<(i32, usize)>, usize), String> {
    let edge_count = rows.iter().try_fold(0usize, |sum, raw| {
        sum.checked_add(
            raw.source
                .cells
                .len()
                .checked_add(1)
                .ok_or("OUTPUT_TOO_LARGE")?,
        )
        .ok_or("OUTPUT_TOO_LARGE")
    })?;
    let mut boundaries = Vec::<(i32, usize)>::new();
    reserve_exact(&mut boundaries, edge_count, admit)?;
    for (row_index, raw) in rows.iter().enumerate() {
        let row = &raw.source;
        let mut edge = row.origin();
        boundaries.push((edge, row_index));
        for cell in &row.cells {
            edge = edge.checked_add(cell.width).ok_or("OUTPUT_TOO_LARGE")?;
            boundaries.push((edge, row_index));
        }
    }
    #[cfg(test)]
    let comparisons = std::cell::Cell::new(0usize);
    boundaries.sort_unstable_by(|left, right| {
        #[cfg(test)]
        comparisons.set(comparisons.get().saturating_add(1));
        left.cmp(right)
    });
    let mut read = 0;
    let mut write = 0;
    while read < boundaries.len() {
        let edge = boundaries[read].0;
        let mut maximum = 0;
        while read < boundaries.len() && boundaries[read].0 == edge {
            let row = boundaries[read].1;
            let start = read;
            while read < boundaries.len() && boundaries[read] == (edge, row) {
                read += 1;
            }
            maximum = maximum.max(read - start);
        }
        boundaries[write] = (edge, maximum);
        write += 1;
        if write > 65_536 {
            return Err(crate::rejection::resource(
                "Word table grid budget exceeded",
            ));
        }
    }
    boundaries.truncate(write);
    #[cfg(test)]
    let comparison_count = comparisons.get();
    #[cfg(not(test))]
    let comparison_count = 0;
    Ok((boundaries, comparison_count))
}

fn reserve_one<T, A: FnMut(usize) -> Result<(), String>>(
    values: &mut Vec<T>,
    admit: &mut A,
) -> Result<(), String> {
    if values.len() == values.capacity() {
        let old = values.capacity();
        let growth = old.max(1);
        admit(
            growth
                .checked_mul(std::mem::size_of::<T>())
                .ok_or("OUTPUT_TOO_LARGE")?,
        )?;
        values
            .try_reserve_exact(growth)
            .map_err(|_| "OUTPUT_TOO_LARGE".to_string())?;
        let expected = old.checked_add(growth).ok_or("OUTPUT_TOO_LARGE")?;
        admit(
            values
                .capacity()
                .saturating_sub(expected)
                .checked_mul(std::mem::size_of::<T>())
                .ok_or("OUTPUT_TOO_LARGE")?,
        )?;
    }
    Ok(())
}

fn reserve_exact<T, A: FnMut(usize) -> Result<(), String>>(
    values: &mut Vec<T>,
    count: usize,
    admit: &mut A,
) -> Result<(), String> {
    admit(
        count
            .checked_mul(std::mem::size_of::<T>())
            .ok_or("OUTPUT_TOO_LARGE")?,
    )?;
    values
        .try_reserve_exact(count)
        .map_err(|_| "OUTPUT_TOO_LARGE".to_string())?;
    admit(
        values
            .capacity()
            .saturating_sub(count)
            .checked_mul(std::mem::size_of::<T>())
            .ok_or("OUTPUT_TOO_LARGE")?,
    )
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::doc::table::{HORZ_MERGE_CONTINUED, HORZ_MERGE_FIRST};

    impl Payload for Vec<usize> {
        fn append<A: FnMut(usize) -> Result<(), String>>(
            &mut self,
            mut other: Self,
            admit: &mut A,
        ) -> Result<(), String> {
            reserve_exact(self, other.len(), admit)?;
            self.append(&mut other);
            Ok(())
        }

        fn is_empty(&self) -> bool {
            Vec::is_empty(self)
        }
    }

    fn cell(width: i32) -> Cell {
        Cell {
            width,
            ..Cell::default()
        }
    }

    fn raw<P>(source: Row, cells: Vec<P>) -> RawRow<P> {
        RawRow {
            source,
            cells,
            ttp_id: None,
            first: FirstParagraph::default(),
        }
    }

    fn unframed() -> Result<FrameKey, String> {
        Ok(FrameKey::default())
    }

    fn properties(depth: u32, row_end: bool, cells: Vec<Cell>) -> Properties {
        let mut value = Properties::default();
        value.apply(0x6649, &depth.to_le_bytes()).unwrap();
        value.row_end = row_end;
        value.row.cells = cells;
        value
    }

    #[test]
    fn raw_event_retains_continuation_payload_and_ttp_identifier() {
        let mut assembler = Assembler::<Vec<usize>>::new();
        fn admit(_: usize) -> Result<(), String> {
            Ok(())
        }
        for id in [10, 11] {
            assembler
                .push_raw(
                    properties(1, false, vec![]),
                    '\u{7}',
                    vec![id],
                    None,
                    &mut unframed,
                    |_, _| unreachable!(),
                    &mut admit,
                )
                .unwrap();
        }
        let mut first = cell(10);
        first.flags = HORZ_MERGE_FIRST;
        let mut continuation = cell(10);
        continuation.flags = HORZ_MERGE_CONTINUED;
        assembler
            .push_raw(
                properties(1, true, vec![first, continuation]),
                '\u{7}',
                vec![],
                Some(99),
                &mut unframed,
                |_, _| unreachable!(),
                &mut admit,
            )
            .unwrap();
        let mut observed = None;
        let body = assembler
            .finish_raw(
                |RawEvent(mut tables), _| {
                    assert_eq!(tables.len(), 1);
                    let row = &tables[0].rows[0];
                    observed = Some((row.cells.clone(), row.ttp_id));
                    Ok(tables
                        .pop()
                        .unwrap()
                        .rows
                        .into_iter()
                        .flat_map(|row| row.cells.into_iter().flatten())
                        .collect())
                },
                &mut admit,
            )
            .unwrap();
        assert_eq!(observed, Some((vec![vec![10], vec![11]], Some(99))));
        assert_eq!(body, vec![10, 11]);
    }

    #[test]
    fn raw_nested_events_return_inner_payload_to_outer_owner() {
        let mut assembler = Assembler::<Vec<usize>>::new();
        fn admit(_: usize) -> Result<(), String> {
            Ok(())
        }
        assembler
            .push_raw(
                properties(1, false, vec![]),
                '\r',
                vec![1],
                None,
                &mut unframed,
                |_, _| unreachable!(),
                &mut admit,
            )
            .unwrap();
        let mut inner_cell_end = properties(2, false, vec![]);
        inner_cell_end.inner_cell = true;
        assembler
            .push_raw(
                inner_cell_end,
                '\r',
                vec![2],
                None,
                &mut unframed,
                |_, _| unreachable!(),
                &mut admit,
            )
            .unwrap();
        assembler
            .push_raw(
                properties(2, false, vec![]),
                '\r',
                vec![],
                None,
                &mut unframed,
                |_, _| unreachable!(),
                &mut admit,
            )
            .unwrap();
        let mut inner_end = properties(2, false, vec![cell(10)]);
        inner_end.inner_row = true;
        assembler
            .push_raw(
                inner_end,
                '\r',
                vec![],
                Some(20),
                &mut unframed,
                |_, _| unreachable!(),
                &mut admit,
            )
            .unwrap();
        let mut seen = Vec::new();
        assembler
            .push_raw(
                properties(1, false, vec![]),
                '\u{7}',
                vec![],
                None,
                &mut unframed,
                |RawEvent(tables), _| {
                    let ids: Vec<_> = tables[0].rows[0].cells.iter().flatten().copied().collect();
                    seen.push((ids.clone(), tables[0].rows[0].ttp_id));
                    Ok(ids)
                },
                &mut admit,
            )
            .unwrap();
        assembler
            .push_raw(
                properties(1, true, vec![cell(10)]),
                '\u{7}',
                vec![],
                Some(10),
                &mut unframed,
                |_, _| unreachable!(),
                &mut admit,
            )
            .unwrap();
        let body = assembler
            .finish_raw(
                |RawEvent(tables), _| {
                    let ids: Vec<_> = tables[0].rows[0].cells.iter().flatten().copied().collect();
                    seen.push((ids.clone(), tables[0].rows[0].ttp_id));
                    Ok(ids)
                },
                &mut admit,
            )
            .unwrap();
        assert_eq!(seen, vec![(vec![2], Some(20)), (vec![1, 2], Some(10))]);
        assert_eq!(body, vec![1, 2]);
    }

    #[test]
    fn raw_event_preserves_logical_table_splits() {
        let mut assembler = Assembler::<Vec<usize>>::new();
        fn admit(_: usize) -> Result<(), String> {
            Ok(())
        }
        for (id, identity) in [(1, 7), (2, 8)] {
            assembler
                .push_raw(
                    properties(1, false, vec![]),
                    '\u{7}',
                    vec![id],
                    None,
                    &mut unframed,
                    |_, _| unreachable!(),
                    &mut admit,
                )
                .unwrap();
            let mut end = properties(1, true, vec![cell(10)]);
            end.row
                .identity
                .insert(0x563a, (identity as u16).to_le_bytes().to_vec());
            assembler
                .push_raw(
                    end,
                    '\u{7}',
                    vec![],
                    Some(id),
                    &mut unframed,
                    |_, _| unreachable!(),
                    &mut admit,
                )
                .unwrap();
        }
        assembler
            .finish_raw(
                |RawEvent(tables), _| {
                    assert_eq!(tables.len(), 2);
                    assert_eq!(tables[0].rows[0].ttp_id, Some(1));
                    assert_eq!(tables[1].rows[0].ttp_id, Some(2));
                    Ok(vec![])
                },
                &mut admit,
            )
            .unwrap();
    }

    #[test]
    fn raw_grouping_treats_explicit_overlap_false_as_omitted_default() {
        let mut assembler = Assembler::<Vec<usize>>::new();
        fn admit(_: usize) -> Result<(), String> {
            Ok(())
        }
        for (id, overlap, cant_split) in [
            (1, None, false),
            (2, Some(false), true),
            (3, Some(true), false),
        ] {
            assembler
                .push_raw(
                    properties(1, false, vec![]),
                    '\u{7}',
                    vec![id],
                    None,
                    &mut unframed,
                    |_, _| unreachable!(),
                    &mut admit,
                )
                .unwrap();
            let mut end = properties(1, true, vec![cell(10)]);
            if let Some(value) = overlap {
                end.row.apply(0x3465, &[u8::from(value)]).unwrap();
            }
            if cant_split {
                end.row.apply(0x3466, &[1]).unwrap();
            }
            assembler
                .push_raw(
                    end,
                    '\u{7}',
                    vec![],
                    Some(id),
                    &mut unframed,
                    |_, _| unreachable!(),
                    &mut admit,
                )
                .unwrap();
        }
        assembler
            .finish_raw(
                |RawEvent(tables), _| {
                    assert_eq!(tables.len(), 2);
                    assert_eq!(tables[0].rows.len(), 2);
                    assert_eq!(tables[0].rows[0].ttp_id, Some(1));
                    assert_eq!(tables[0].rows[1].ttp_id, Some(2));
                    assert_eq!(tables[1].rows.len(), 1);
                    assert_eq!(tables[1].rows[0].ttp_id, Some(3));
                    Ok(vec![])
                },
                &mut admit,
            )
            .unwrap();
    }

    #[test]
    fn raw_grouping_distinguishes_true_no_overlap_for_identically_positioned_rows() {
        fn grouped_ttp_ids(middle_no_overlap: Option<bool>) -> Vec<Vec<usize>> {
            let mut assembler = Assembler::<Vec<usize>>::new();
            let mut grouped = Vec::new();
            fn admit(_: usize) -> Result<(), String> {
                Ok(())
            }
            for id in 1..=3 {
                assembler
                    .push_raw(
                        properties(1, false, vec![]),
                        '\u{7}',
                        vec![id],
                        None,
                        &mut unframed,
                        |_, _| unreachable!(),
                        &mut admit,
                    )
                    .unwrap();
                let mut end = properties(1, true, vec![cell(10)]);
                // MS-DOC 2.4.3 makes table position/wrapping part of adjacent
                // row identity. Matched native DOC96 controls give every row
                // the same active text/page anchors and +720-twip X/Y
                // coordinates; only the middle row varies
                // sprmTFNoAllowOverlap authorship.
                end.row.apply(0x360d, &[0x10]).unwrap();
                end.row.apply(0x940e, &721i16.to_le_bytes()).unwrap();
                end.row.apply(0x940f, &721i16.to_le_bytes()).unwrap();
                if id == 2 {
                    if let Some(value) = middle_no_overlap {
                        end.row.apply(0x3465, &[u8::from(value)]).unwrap();
                    }
                }
                assembler
                    .push_raw(
                        end,
                        '\u{7}',
                        vec![],
                        Some(id),
                        &mut unframed,
                        |_, _| unreachable!(),
                        &mut admit,
                    )
                    .unwrap();
            }
            assembler
                .finish_raw(
                    |RawEvent(tables), _| {
                        grouped = tables
                            .into_iter()
                            .map(|table| {
                                table
                                    .rows
                                    .into_iter()
                                    .map(|row| row.ttp_id.unwrap())
                                    .collect()
                            })
                            .collect();
                        Ok(vec![])
                    },
                    &mut admit,
                )
                .unwrap();
            grouped
        }

        assert_eq!(grouped_ttp_ids(None), vec![vec![1, 2, 3]]);
        assert_eq!(grouped_ttp_ids(Some(false)), vec![vec![1, 2, 3]]);
        assert_eq!(grouped_ttp_ids(Some(true)), vec![vec![1], vec![2], vec![3]]);
    }

    #[test]
    fn frame_keys_are_acquired_once_per_row_and_anchor_absence_fails_closed() {
        fn admit(_: usize) -> Result<(), String> {
            Ok(())
        }
        fn group(keys: [FrameKey; 2]) -> Result<(Vec<usize>, Vec<usize>), String> {
            let mut assembler = Assembler::<Vec<usize>>::new();
            let mut sizes = Vec::new();
            let mut requested = Vec::new();
            // Two rows of two cells, each first cell with two paragraphs.
            let mut id = 0;
            for key in keys {
                for (mark, row_end) in [
                    ('\r', false),
                    ('\u{7}', false),
                    ('\u{7}', false),
                    ('\u{7}', true),
                ] {
                    let current = id;
                    assembler.push_raw(
                        properties(
                            1,
                            row_end,
                            if row_end {
                                vec![cell(1), cell(1)]
                            } else {
                                vec![]
                            },
                        ),
                        mark,
                        vec![current],
                        Some(current),
                        &mut || {
                            requested.push(current);
                            Ok(key)
                        },
                        |_, _| unreachable!(),
                        &mut admit,
                    )?;
                    id += 1;
                }
            }
            assembler.finish_raw(
                |RawEvent(tables), _| {
                    sizes.extend(tables.iter().map(|table| table.rows.len()));
                    Ok(vec![])
                },
                &mut admit,
            )?;
            Ok((sizes, requested))
        }
        let anchored = FrameKey {
            anchors: Some(0x20),
            ..FrameKey::default()
        };
        // Only each row's first paragraph (0 and 4) is requested.
        assert_eq!(group([anchored, anchored]), Ok((vec![2], vec![0, 4])));
        let wider = FrameKey {
            width: 1440,
            ..anchored
        };
        assert_eq!(group([anchored, wider]).unwrap().0, vec![1, 1]);
        // An absent sprmPPc has no default; differing only by its presence
        // is not decidable and fails closed.
        assert!(group([FrameKey::default(), anchored])
            .unwrap_err()
            .contains("unspecified frame anchor"));
        assert_eq!(group([FrameKey::default(), wider]).unwrap().0, vec![1, 1]);
    }

    #[test]
    fn raw_path_preserves_row_grammar_errors() {
        let mut assembler = Assembler::<Vec<usize>>::new();
        let error = assembler
            .push_raw(
                properties(1, true, vec![cell(10)]),
                '\u{7}',
                vec![],
                Some(1),
                &mut unframed,
                |_, _| unreachable!(),
                &mut |_| Ok(()),
            )
            .unwrap_err();
        assert_eq!(
            error,
            "UNSUPPORTED:Word row definition does not match cell marks"
        );
    }

    #[test]
    fn raw_event_metadata_is_admitted_before_emission() {
        fn seed() -> Assembler<Vec<usize>> {
            let mut assembler = Assembler::new();
            assembler
                .push_raw(
                    properties(1, false, vec![]),
                    '\u{7}',
                    vec![1],
                    None,
                    &mut unframed,
                    |_, _| unreachable!(),
                    &mut |_| Ok(()),
                )
                .unwrap();
            assembler
                .push_raw(
                    properties(1, true, vec![cell(10)]),
                    '\u{7}',
                    vec![],
                    Some(2),
                    &mut unframed,
                    |_, _| unreachable!(),
                    &mut |_| Ok(()),
                )
                .unwrap();
            assembler
        }

        let mut admissions = Vec::new();
        let emitted = std::cell::Cell::new(false);
        seed()
            .finish_raw(
                |_, _| {
                    emitted.set(true);
                    Ok(vec![])
                },
                &mut |bytes| {
                    if !emitted.get() {
                        admissions.push(bytes);
                    }
                    Ok(())
                },
            )
            .unwrap();
        assert!(!admissions.is_empty());
        for denied in 0..admissions.len() {
            let mut call = 0;
            let mut emitted = false;
            let error = seed()
                .finish_raw(
                    |_, _| {
                        emitted = true;
                        Ok(vec![])
                    },
                    &mut |_| {
                        let current = call;
                        call += 1;
                        if current == denied {
                            Err("denied".into())
                        } else {
                            Ok(())
                        }
                    },
                )
                .unwrap_err();
            assert_eq!(error, "denied");
            assert!(!emitted, "callback ran before admission {denied}");
        }
    }

    #[test]
    fn raw_callback_error_propagates_without_returning_partial_body() {
        let mut assembler = Assembler::<Vec<usize>>::new();
        assembler
            .push_raw(
                properties(1, false, vec![]),
                '\u{7}',
                vec![1],
                None,
                &mut unframed,
                |_, _| unreachable!(),
                &mut |_| Ok(()),
            )
            .unwrap();
        assembler
            .push_raw(
                properties(1, true, vec![cell(10)]),
                '\u{7}',
                vec![],
                Some(2),
                &mut unframed,
                |_, _| unreachable!(),
                &mut |_| Ok(()),
            )
            .unwrap();
        assert_eq!(
            assembler
                .finish_raw(|_, _| Err("callback".into()), &mut |_| Ok(()))
                .unwrap_err(),
            "callback"
        );
    }

    #[test]
    fn raw_path_skips_union_grid_planning_but_planned_wrapper_does_not() {
        fn feed(mut assembler: Assembler<Vec<usize>>, raw: bool) -> Result<Vec<usize>, String> {
            fn admit(_: usize) -> Result<(), String> {
                Ok(())
            }
            for row_index in 0..1025 {
                for _ in 0..63 {
                    if raw {
                        assembler.push_raw(
                            properties(1, false, vec![]),
                            '\u{7}',
                            vec![],
                            None,
                            &mut unframed,
                            |_, _| unreachable!(),
                            &mut admit,
                        )?;
                    } else {
                        assembler.push(
                            properties(1, false, vec![]),
                            '\u{7}',
                            vec![],
                            &mut unframed,
                            |Event(tables)| {
                                drop(tables);
                                Ok(vec![])
                            },
                            &mut admit,
                        )?;
                    }
                }
                let mut end = properties(1, true, vec![cell(0); 63]);
                end.row.left = row_index;
                if raw {
                    assembler.push_raw(
                        end,
                        '\u{7}',
                        vec![],
                        Some(row_index as usize),
                        &mut unframed,
                        |_, _| unreachable!(),
                        &mut admit,
                    )?;
                } else {
                    assembler.push(
                        end,
                        '\u{7}',
                        vec![],
                        &mut unframed,
                        |Event(tables)| {
                            drop(tables);
                            Ok(vec![])
                        },
                        &mut admit,
                    )?;
                }
            }
            if raw {
                assembler.finish_raw(
                    |RawEvent(tables), _| {
                        assert_eq!(tables.len(), 1);
                        assert_eq!(tables[0].rows.len(), 1025);
                        assert!(tables[0].rows.iter().all(|row| row.cells.len() == 63));
                        Ok(vec![])
                    },
                    &mut admit,
                )
            } else {
                assembler.finish(
                    |Event(tables)| {
                        drop(tables);
                        Ok(vec![])
                    },
                    &mut admit,
                )
            }
        }

        assert!(feed(Assembler::new(), true).is_ok());
        assert_eq!(
            feed(Assembler::new(), false).unwrap_err(),
            "LEGACY_RESOURCE_LIMIT:Word table grid budget exceeded"
        );
    }

    #[test]
    fn reverse_ordered_distinct_edges_sort_once_with_bounded_comparisons() {
        let row_count = 32_768usize;
        let mut rows = Vec::<RawRow<()>>::with_capacity(row_count);
        for index in 0..row_count {
            let mut row = Row::default();
            row.left = i32::try_from((row_count - index) * 2).unwrap();
            row.cells.push(cell(1));
            rows.push(raw(row, Vec::new()));
        }
        let mut admitted = 0usize;
        let (boundaries, comparisons) = grid_boundaries(&rows, &mut |bytes| {
            admitted = admitted.checked_add(bytes).ok_or("OUTPUT_TOO_LARGE")?;
            Ok(())
        })
        .unwrap();
        assert_eq!(boundaries.len(), 65_536);
        assert_eq!(boundaries.first(), Some(&(2, 1)));
        assert_eq!(boundaries.last(), Some(&(65_537, 1)));
        assert!(boundaries.windows(2).all(|pair| pair[0].0 < pair[1].0));
        let edges = row_count * 2;
        // This deterministic bound is twice log2(N) comparisons per entry;
        // repeated sorted insertion exceeds it by orders of magnitude.
        assert!(comparisons < edges * 32);
        assert!(admitted >= edges * std::mem::size_of::<(i32, usize)>());
    }

    #[test]
    fn duplicate_edge_multiplicity_is_the_max_per_row_not_the_total() {
        let mut first = Row::default();
        first.cells = vec![cell(0), cell(0), cell(10)];
        let mut second = Row::default();
        second.cells = vec![cell(0), cell(10)];
        let mut admitted = 0usize;
        let (boundaries, _) = grid_boundaries(
            &[raw(first, Vec::<()>::new()), raw(second, Vec::new())],
            &mut |bytes| {
                admitted += bytes;
                Ok(())
            },
        )
        .unwrap();
        assert_eq!(boundaries, vec![(0, 3), (10, 1)]);
        assert!(admitted > 0);
    }

    #[test]
    fn sole_tdef_unequal_regions_project_exact_horizontal_source_spans() {
        // Native DOC163-v3 controls: the complete row property chain contains
        // no TInsert, TDelete, TDxaCol, or D635 competitor. TDefTable defines
        // the three source regions 1500/4500/3000, with nil TC80 preferences.
        let mut definition = vec![70, 0, 3];
        for edge in [0i16, 1500, 6000, 9000] {
            definition.extend(edge.to_le_bytes());
        }
        definition.resize(71, 0);

        for (merge, expected) in [([0, 2], [6000, 3000]), ([1, 3], [1500, 7500])] {
            let mut row = Row::default();
            row.apply(0xd608, &definition).unwrap();
            row.apply(0x3615, &[0]).unwrap();
            row.apply(0x5624, &merge).unwrap();

            let table = plan(
                RawTable {
                    depth: 1,
                    rows: vec![raw(row, vec![(), (), ()])],
                },
                &mut |_| Ok(()),
            )
            .unwrap();
            assert_eq!(table.grid, vec![0, 1500, 6000, 9000]);
            assert_eq!(
                table.rows[0]
                    .cells
                    .iter()
                    .map(|cell| cell.width)
                    .collect::<Vec<_>>(),
                expected
            );
        }
    }

    #[test]
    fn horizontal_merges_keep_the_text_of_each_first_cell() {
        // (stored flags, then sprmTMerge range) -> (source cells, vertical merge).
        for (flags, merge, expected) in [
            (vec![1, 2, 1, 2], None, vec![(0, 2, 0), (2, 4, 0)]),
            (
                vec![0, 0, 1, 2],
                None,
                vec![(0, 1, 0), (1, 2, 0), (2, 4, 0)],
            ),
            // Value 3 is a first cell too.
            (vec![3, 2, 2, 0], None, vec![(0, 3, 0), (3, 4, 0)]),
            // The definition merges the first pair, sprmTMerge the second.
            (vec![1, 2, 0, 0], Some([2, 4]), vec![(0, 2, 0), (2, 4, 0)]),
            // The first cell of the row is merged vertically as well.
            (
                vec![1 | 3 << 5, 2, 1 << 5, 0],
                None,
                vec![(0, 2, 3), (2, 3, 1), (3, 4, 0)],
            ),
        ] {
            let mut row = Row::default();
            row.cells = flags
                .iter()
                .map(|flags| Cell {
                    flags: *flags,
                    ..cell(10)
                })
                .collect();
            if let Some(range) = merge {
                row.apply(0x5624, &range).unwrap();
            }
            let table = plan(
                RawTable {
                    depth: 1,
                    rows: vec![raw(row, vec![0, 1, 2, 3])],
                },
                &mut |_| Ok(()),
            )
            .unwrap();
            let cells = &table.rows[0].cells;
            assert_eq!(
                cells
                    .iter()
                    .map(|cell| (cell.source_index, cell.source_end, cell.vertical))
                    .collect::<Vec<_>>(),
                expected,
                "{flags:?}"
            );
            assert!(cells.iter().all(|cell| cell.content == cell.source_index));
        }
    }

    #[test]
    fn a_horizontal_merge_takes_the_right_border_of_its_last_cell() {
        // Row of fdo68967: the first cell stores top, left and bottom, the
        // last one top, bottom and the outer right border. The cell between
        // them has another right border.
        let mut definition = vec![68, 0, 3, 0, 0, 0xe8, 3, 0xd0, 7, 0xb8, 0xb];
        let line = [6, 1, 0, 0];
        for (flags, edges) in [
            (1u8, [line, line, line, [0; 4]]),
            (2, [line, [0; 4], line, [24, 1, 0, 0]]),
            (2, [line, [0; 4], line, line]),
        ] {
            definition.extend([flags, 0, 0, 0]);
            definition.extend(edges.concat());
        }
        let mut row = Row::default();
        row.apply(0xd608, &definition).unwrap();
        let table = plan(
            RawTable {
                depth: 1,
                rows: vec![raw(row, vec![(), (), ()])],
            },
            &mut |_| Ok(()),
        )
        .unwrap();
        let cells = &table.rows[0].cells;
        assert_eq!(cells.len(), 1);
        assert!(cells[0].source.borders[..4].iter().all(Option::is_some));
        let right = cells[0].source.borders[3].as_ref().unwrap();
        assert_eq!(right.direct_spec().width, 0.75);
    }

    #[test]
    fn expanded_duplicate_grid_still_obeys_the_65536_budget() {
        let mut row = Row::default();
        row.cells = (0..65_536).map(|_| cell(0)).collect();
        assert_eq!(
            plan(
                RawTable {
                    depth: 1,
                    rows: vec![raw(row, vec![(); 65_536])],
                },
                &mut |_| Ok(()),
            )
            .err()
            .as_deref(),
            Some("LEGACY_RESOURCE_LIMIT:Word table grid budget exceeded")
        );
    }

    #[test]
    fn scratch_is_admitted_before_allocation_or_population() {
        let mut row = Row::default();
        row.cells = vec![cell(10), cell(20)];
        let expected = 3 * std::mem::size_of::<(i32, usize)>();
        let mut calls = Vec::new();
        let error = grid_boundaries(&[raw(row, Vec::<()>::new())], &mut |bytes| {
            calls.push(bytes);
            Err("denied".into())
        })
        .unwrap_err();
        assert_eq!(error, "denied");
        assert_eq!(calls, vec![expected]);
    }
}
