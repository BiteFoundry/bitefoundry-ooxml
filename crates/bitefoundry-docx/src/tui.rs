//! Reusable scrollable Ratatui 0.30 document viewer widget (`feature = "tui"`).

use crate::table_ops::resolve_table_footprints;
use crate::types::{
    BodyBlock, ChartSummary, CommentItem, InlineSegment, NoteItem, NoteKind, PageFieldKind,
    ParagraphData, TableCellData, TableData, TableRowData,
};
use crate::DocxDocument;
use bitefoundry_theme::ThemeTokens;
use ratatui::buffer::Buffer;
use ratatui::layout::Rect;
use ratatui::style::{Modifier, Style};
use ratatui::widgets::StatefulWidget;
use std::iter::repeat_n;
use std::mem;
use unicode_width::UnicodeWidthChar;

/// Mouse hit target recorded during the last [`DocViewer`] render pass.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum DocHit {
    BlockPath(String),
    Comment(String),
    /// A tracked change shown as markup: the revision id of an inserted or deleted span, or the
    /// path of a deleted table row (the `path` of its `RevisionItem`).
    Revision(String),
    /// A footnote or endnote: its reference mark in the text, or its entry in the notes appendix.
    Note {
        kind: NoteKind,
        id: i32,
    },
    /// Text inside a hyperlink, with the link's URL or `#bookmark` anchor.
    Hyperlink(String),
}

/// Which side of the tracked changes [`DocViewer`] shows.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub enum RevisionViewMode {
    /// Insertions and deletions as `[+author: text]` / `[-author: text]`, deleted rows struck.
    #[default]
    AllMarkup,
    /// The document as if every change were accepted.
    Final,
    /// The document as if every change were rejected.
    Original,
}

/// Scroll, heading-line mapping, search, and hit-test state for [`DocViewer`].
#[derive(Debug, Clone, Default)]
pub struct DocViewState {
    pub scroll: usize,
    pub search_query: String,
    pub last_viewport_height: usize,
    pub total_lines: usize,
    /// `(heading_path, wrapped_line_index)` populated on every render for accurate heading jumps.
    pub heading_lines: Vec<(String, usize)>,
    /// `(block_path, wrapped_line_index)` populated on every render for jumping to any paragraph/table/comment anchor.
    pub block_lines: Vec<(String, usize)>,
    /// Wrapped line indices containing `search_query` populated on every render.
    pub search_match_lines: Vec<usize>,
    /// The match the search cursor is on, counted from 0 in document order; `None` until a jump.
    pub active_match: Option<usize>,
    /// Number of `search_query` occurrences found on the last render pass.
    pub total_matches: usize,
    pub(crate) hit_rects: Vec<(Rect, DocHit)>,
    match_runs: Vec<MatchRun>,
    match_paths: Vec<String>,
    /// The query `active_match` counts in; a different `search_query` resets the cursor.
    matched_query: String,
    reveal: bool,
    reveal_match: bool,
}

impl DocViewState {
    pub fn new() -> Self {
        Self::default()
    }

    pub fn scroll_down(&mut self, lines: usize) {
        let max_scroll = self
            .total_lines
            .saturating_sub(self.last_viewport_height.max(1));
        self.scroll = self.scroll.saturating_add(lines).min(max_scroll);
    }

    pub fn scroll_up(&mut self, lines: usize) {
        self.scroll = self.scroll.saturating_sub(lines);
    }

    pub fn page_down(&mut self) {
        self.scroll_down(self.last_viewport_height.saturating_sub(1).max(1));
    }

    pub fn page_up(&mut self) {
        self.scroll_up(self.last_viewport_height.saturating_sub(1).max(1));
    }

    /// Makes the next render scroll just far enough to show the viewer's `selected_path`: the
    /// whole block when it fits the viewport, otherwise its first line at the top.
    pub fn reveal_selected(&mut self) {
        self.reveal = true;
    }

    pub fn set_search_query(&mut self, query: impl Into<String>) {
        self.search_query = query.into();
    }

    /// Jumps scroll to the `idx`-th heading recorded on the last render pass.
    pub fn jump_to_heading(&mut self, idx: usize) -> bool {
        if let Some((_, line)) = self.heading_lines.get(idx) {
            self.scroll = *line;
            true
        } else {
            false
        }
    }

    /// Jumps scroll to any block or heading matching `path` recorded on the last render pass.
    pub fn jump_to_path(&mut self, path: &str) -> bool {
        if let Some((_, line)) = self
            .block_lines
            .iter()
            .find(|(p, _)| p == path)
            .or_else(|| self.heading_lines.iter().find(|(p, _)| p == path))
        {
            self.scroll = *line;
            true
        } else {
            false
        }
    }

    /// Moves the search cursor to the next occurrence of `search_query`, wrapping from the last to
    /// the first, and scrolls only when that occurrence is off screen. The first jump lands on
    /// the first occurrence at or below the top of the view.
    pub fn jump_to_next_match(&mut self) -> bool {
        self.step_match(true)
    }

    /// Moves the search cursor to the previous occurrence of `search_query`, wrapping from the
    /// first to the last. The first jump lands on the last occurrence above the top of the view.
    pub fn jump_to_prev_match(&mut self) -> bool {
        self.step_match(false)
    }

    fn step_match(&mut self, forward: bool) -> bool {
        let Some(n) = self.match_runs.last().map(|r| r.end) else {
            return false;
        };
        // Table cells are searched in document order, even when their lines overlap.
        let runs = self.match_runs.iter();
        let i = match (self.active_match.filter(|&i| i < n), forward) {
            (Some(i), true) => (i + 1) % n,
            (Some(i), false) => (i + n - 1) % n,
            (None, true) => {
                runs.take_while(|r| r.line < self.scroll)
                    .last()
                    .map_or(0, |r| r.end)
                    % n
            }
            (None, false) => {
                runs.rev()
                    .find(|r| r.line < self.scroll)
                    .map_or(n, |r| r.end)
                    - 1
            }
        };
        self.active_match = Some(i);
        // The next render reveals it again, in case the layout changes before then.
        self.reveal_match = true;
        self.show_line(self.active_match_line().unwrap());
        true
    }

    /// Scrolls so `line` is on screen; the last page stays full.
    fn show_line(&mut self, line: usize) {
        let height = self.last_viewport_height.max(1);
        if line < self.scroll || line >= self.scroll.saturating_add(height) {
            self.scroll = line.min(self.total_lines.saturating_sub(height));
        }
    }

    fn active_run(&self) -> Option<&MatchRun> {
        let i = self.active_match?;
        self.match_runs
            .get(self.match_runs.partition_point(|r| r.end <= i))
    }

    /// Wrapped line of the active match's first character on the last render pass.
    pub fn active_match_line(&self) -> Option<usize> {
        Some(self.active_run()?.line)
    }

    /// Path of the paragraph the active match is in (a table cell's paragraph for a match in a
    /// cell), which tells apart matches on one line in different cells.
    pub fn active_match_path(&self) -> Option<&str> {
        Some(&self.match_paths[self.active_run()?.para_idx?])
    }

    pub fn hit_test(&self, x: u16, y: u16) -> Option<&DocHit> {
        self.hit_rects.iter().rev().find_map(|(r, h)| {
            if x >= r.x && x < r.x + r.width && y >= r.y && y < r.y + r.height {
                Some(h)
            } else {
                None
            }
        })
    }
}

/// Scrollable rich document canvas widget styled with [`ThemeTokens`].
pub struct DocViewer<'a> {
    pub blocks: &'a [BodyBlock],
    pub comments: &'a [CommentItem],
    pub charts: &'a [ChartSummary],
    pub notes: &'a [NoteItem],
    pub revision_mode: RevisionViewMode,
    pub theme: &'a ThemeTokens,
    pub selected: Option<&'a str>,
}

impl<'a> DocViewer<'a> {
    pub fn new(blocks: &'a [BodyBlock], theme: &'a ThemeTokens) -> Self {
        Self {
            blocks,
            comments: &[],
            charts: &[],
            notes: &[],
            revision_mode: RevisionViewMode::default(),
            theme,
            selected: None,
        }
    }

    /// A viewer of `doc`'s body with its comments, charts and notes.
    pub fn from_document(doc: &'a DocxDocument, theme: &'a ThemeTokens) -> Self {
        Self::new(doc.blocks(), theme)
            .comments(doc.comments())
            .charts(doc.charts())
            .notes(doc.notes())
    }

    /// Footnotes and endnotes, listed after the body.
    pub fn notes(mut self, notes: &'a [NoteItem]) -> Self {
        self.notes = notes;
        self
    }

    pub fn revision_mode(mut self, mode: RevisionViewMode) -> Self {
        self.revision_mode = mode;
        self
    }

    /// The block (paragraph, table or table cell) drawn in the theme's selection style.
    pub fn selected_path(mut self, path: Option<&'a str>) -> Self {
        self.selected = path;
        self
    }

    /// The document's charts; each is shown as one line after its paragraph.
    pub fn charts(mut self, charts: &'a [ChartSummary]) -> Self {
        self.charts = charts;
        self
    }

    /// The document's comments: a paragraph's badge shows `[✓#id]` once its comment is resolved
    /// and `(+N)` for N replies.
    pub fn comments(mut self, comments: &'a [CommentItem]) -> Self {
        self.comments = comments;
        self
    }
}

impl StatefulWidget for DocViewer<'_> {
    type State = DocViewState;

    fn render(self, area: Rect, buf: &mut Buffer, state: &mut Self::State) {
        state.hit_rects.clear();
        state.last_viewport_height = usize::from(area.height);
        if area.is_empty() {
            return;
        }
        let width = usize::from(area.width);
        let mut visible = self.visible_rows(width, state);
        let mark = self.theme.accent_style().add_modifier(Modifier::REVERSED);
        let cursor = Style::default()
            .fg(self.theme.warning)
            .add_modifier(Modifier::REVERSED | Modifier::BOLD | Modifier::UNDERLINED);
        let selected =
            |h: &DocHit| matches!(h, DocHit::BlockPath(p) if Some(p.as_str()) == self.selected);

        for pos in area.positions() {
            buf[pos].reset();
        }
        buf.set_style(area, self.theme.canvas_style());
        for (y, row) in (area.y..).zip(&mut visible) {
            for c in &mut row.cells {
                let Some(m) = c.match_idx else { continue };
                let on = state.active_match == Some(m);
                c.style = c.style.patch(if on { cursor } else { mark });
            }
            let mut x = area.x;
            for run in row.cells.chunk_by(|a, b| a.style == b.style) {
                let text: String = run.iter().map(|c| c.ch).collect();
                let room = usize::from(area.right() - x);
                x = buf.set_stringn(x, y, text, room, run[0].style).0;
            }
            for (hx, hw, hit) in &row.hits {
                if *hx < width {
                    let w = (*hw).min(width - hx) as u16;
                    let rect = Rect::new(area.x + *hx as u16, y, w, 1);
                    if selected(hit) {
                        buf.set_style(rect, self.theme.selection_style());
                    }
                    state.hit_rects.push((rect, hit.clone()));
                }
            }
        }
    }
}

/// One display character with its style.
#[derive(Clone)]
struct Cell {
    ch: char,
    style: Style,
    /// Index of the inline hit target (badge, redline, note mark, link) in its paragraph's list.
    hit: Option<usize>,
    /// Ordinal of the search match this character is part of.
    match_idx: Option<usize>,
}

/// One wrapped screen line plus `(x, width, hit)` regions relative to the layout's left edge.
#[derive(Default)]
struct Row {
    cells: Vec<Cell>,
    hits: Vec<(usize, usize, DocHit)>,
}

/// The previous run's exclusive end (or zero) is this run's first match ordinal.
#[derive(Debug, Clone)]
struct MatchRun {
    end: usize,
    line: usize,
    para_idx: Option<usize>,
}

#[derive(Default)]
struct Index {
    blocks: Vec<(String, usize)>,
    headings: Vec<(String, usize)>,
    selected: Option<(usize, usize)>,
    runs: Vec<MatchRun>,
    paths: Vec<String>,
    lines: Vec<usize>,
}

impl Index {
    fn select(&mut self, first: usize, last: usize) {
        let (lo, hi) = self.selected.get_or_insert((first, last));
        *lo = (*lo).min(first);
        *hi = (*hi).max(last);
    }

    fn append_cell(&mut self, cell: Self, at: usize) {
        self.blocks
            .extend(cell.blocks.into_iter().map(|(p, i)| (p, at + i)));
        self.headings
            .extend(cell.headings.into_iter().map(|(p, i)| (p, at + i)));
        if let Some((first, last)) = cell.selected {
            self.select(at + first, at + last);
        }
        self.lines.extend(cell.lines.into_iter().map(|i| at + i));
        for mut run in cell.runs {
            run.line = run.line.saturating_add(at);
            run.para_idx = run.para_idx.map(|i| self.paths.len() + i);
            self.runs.push(run);
        }
        self.paths.extend(cell.paths);
    }
}

/// A full line count with only the rows in [win_start, win_end) materialized.
#[derive(Default)]
struct Layout<'q> {
    /// Case-folded search query; empty when there is no search.
    query: &'q [char],
    /// Matches numbered so far, across the whole document.
    matches: usize,
    total_lines: usize,
    win_start: usize,
    win_end: usize,
    win_rows: Vec<Row>,
    /// Width remaining inside enclosing table cells, before terminal clipping.
    clip: Option<usize>,
    /// Absent when refilling a window from an already indexed document.
    index: Option<Index>,
}

impl Layout<'_> {
    fn next_visible(&mut self) -> bool {
        let line = self.total_lines;
        self.total_lines += 1;
        (self.win_start..self.win_end).contains(&line)
    }

    fn blank(&mut self) {
        if self.next_visible() {
            self.win_rows.push(Row::default());
        }
    }
}

/// One table cell on screen with the cells merged into it.
struct Span<'a> {
    /// First shown row it covers, and how many.
    row: usize,
    rows: usize,
    /// Grid columns it covers.
    cols: usize,
    /// Inner width, the borders between its columns included.
    width: usize,
    source: &'a TableRowData,
    cell: &'a TableCellData,
    first_match: usize,
    content: Layout<'a>,
}

/// Box-drawing joints by the arms that meet: `up << 3 | down << 2 | left << 1 | right`.
const JOINTS: [char; 16] = [
    ' ', '─', '─', '─', '│', '┌', '┐', '┬', '│', '└', '┘', '┴', '│', '├', '┤', '┼',
];
/// The same joints on the double rule under a table's header rows.
const HEADER_JOINTS: [char; 16] = [
    ' ', '═', '═', '═', '│', '╒', '╕', '╤', '│', '╘', '╛', '╧', '│', '╞', '╡', '╪',
];

impl DocViewer<'_> {
    fn visible_rows(&self, width: usize, state: &mut DocViewState) -> Vec<Row> {
        let height = state.last_viewport_height;
        let query: Vec<char> = state.search_query.chars().map(fold).collect();
        // Record the line and match ordinal before each body block's separator.
        // A refill can then restart at the first intersecting block.
        let mut starts = vec![(0, 0)];
        let mut window = |win_start: usize, index| {
            let mut doc = Layout {
                query: &query,
                win_start,
                win_end: win_start.saturating_add(height),
                index,
                ..Layout::default()
            };
            let first = starts.partition_point(|&(line, _)| line <= win_start) - 1;
            (doc.total_lines, doc.matches) = starts[first];
            for (i, block) in self.blocks.iter().enumerate().skip(first) {
                if doc.index.is_none() && doc.total_lines >= doc.win_end {
                    return doc;
                }
                if i > 0 {
                    doc.blank();
                }
                self.block(block, width, &mut doc);
                if doc.index.is_some() {
                    starts.push((doc.total_lines, doc.matches));
                }
            }
            if !self.notes.is_empty() {
                self.appendix(width, &mut doc);
            }
            doc
        };
        let doc = window(state.scroll, Some(Index::default()));
        let mut index = doc.index.unwrap();
        if state.search_query != state.matched_query {
            state.matched_query.clone_from(&state.search_query);
            state.active_match = None;
        }
        // Only now are all cell-local coordinates global. Fully clipped matches
        // (including dropped wrap spaces) follow their predecessor in document order.
        let mut last = 0;
        for run in &mut index.runs {
            if run.line == usize::MAX {
                run.line = last;
            }
            last = run.line;
        }
        index.runs.dedup_by(|run, prev| {
            let same = (run.line, run.para_idx) == (prev.line, prev.para_idx);
            if same {
                prev.end = run.end;
            }
            same
        });
        index.lines.sort_unstable();
        index.lines.dedup();
        state.total_matches = doc.matches;
        state.active_match = state.active_match.filter(|&i| i < doc.matches);
        state.match_runs = index.runs;
        state.match_paths = index.paths;
        state.search_match_lines = index.lines;
        state.total_lines = doc.total_lines;
        state.heading_lines = index.headings;
        state.block_lines = index.blocks;
        if mem::take(&mut state.reveal) {
            if let Some((first, last)) = index.selected {
                if first < state.scroll || last - first >= height {
                    state.scroll = first;
                } else if last >= state.scroll + height {
                    state.scroll = last + 1 - height;
                }
            }
        }
        if mem::take(&mut state.reveal_match) {
            if let Some(line) = state.active_match_line() {
                state.show_line(line);
            }
        }
        state.scroll = state.scroll.min(state.total_lines.saturating_sub(height));
        let end = (state.scroll + height).min(state.total_lines);
        if state.scroll < doc.win_start || end > doc.win_start + doc.win_rows.len() {
            drop(doc.win_rows);
            return window(state.scroll, None).win_rows;
        }
        doc.win_rows
    }

    fn block(&self, block: &BodyBlock, width: usize, out: &mut Layout) {
        match block {
            BodyBlock::Paragraph(p) => self.paragraph(p, width, out),
            BodyBlock::Table(t) => self.table(t, width, out),
        }
    }

    /// Tracked deletions: `fg` is Reset under no_color, so the modifier carries the meaning.
    fn deleted_style(&self) -> Style {
        Style::default()
            .fg(self.theme.error)
            .add_modifier(Modifier::CROSSED_OUT)
    }

    fn paragraph(&self, p: &ParagraphData, width: usize, out: &mut Layout) {
        let t = self.theme;
        let mode = self.revision_mode;
        let base = p
            .heading_level
            .map_or_else(|| t.primary_style(), |level| t.heading_style(level));
        let ins = Style::default()
            .fg(t.success)
            .add_modifier(Modifier::UNDERLINED);
        let mut cells = Vec::new();
        let mut hits = Vec::new();
        let mut hit = |h: DocHit| {
            hits.push(h);
            Some(hits.len() - 1)
        };
        if let Some(level) = p.heading_level {
            let marker = format!("{} ", "#".repeat(usize::from(level)));
            push(&mut cells, &marker, base, None);
        } else if let Some(list) = &p.list {
            let indent = "  ".repeat(usize::from(list.ilvl));
            let marker = format!("{indent}{} ", list.marker);
            push(&mut cells, &marker, base, None);
        }
        for seg in &p.segments {
            match seg {
                InlineSegment::Text {
                    text,
                    bold,
                    italic,
                    underline,
                    strike,
                    hyperlink,
                    ..
                } => {
                    let mut style = base;
                    for (on, m) in [
                        (*bold, Modifier::BOLD),
                        (*italic, Modifier::ITALIC),
                        (*underline || hyperlink.is_some(), Modifier::UNDERLINED),
                        (*strike, Modifier::CROSSED_OUT),
                    ] {
                        if on {
                            style = style.add_modifier(m);
                        }
                    }
                    let link = hyperlink
                        .clone()
                        .and_then(|url| hit(DocHit::Hyperlink(url)));
                    push(&mut cells, text, style, link);
                }
                InlineSegment::Inserted {
                    id, author, text, ..
                } => match mode {
                    RevisionViewMode::AllMarkup => {
                        let at = hit(DocHit::Revision(id.clone()));
                        push(&mut cells, &redline('+', author, text), ins, at);
                    }
                    RevisionViewMode::Final => push(&mut cells, text, base, None),
                    RevisionViewMode::Original => {}
                },
                InlineSegment::Deleted {
                    id, author, text, ..
                } => match mode {
                    RevisionViewMode::AllMarkup => {
                        let at = hit(DocHit::Revision(id.clone()));
                        let del = self.deleted_style();
                        push(&mut cells, &redline('-', author, text), del, at);
                    }
                    RevisionViewMode::Final => {}
                    RevisionViewMode::Original => push(&mut cells, text, base, None),
                },
                InlineSegment::Image { name, rel_id, .. } => {
                    let label = format!("[image: {}]", name.as_deref().unwrap_or(rel_id));
                    push(&mut cells, &label, t.muted_style(), None);
                }
                InlineSegment::Tab => push(&mut cells, "    ", base, None),
                InlineSegment::LineBreak => push(&mut cells, "\n", base, None),
                InlineSegment::PageBreak => {
                    push(&mut cells, "\n─── Page Break ───\n", t.muted_style(), None)
                }
                InlineSegment::PageField { field } => {
                    let label = match field {
                        PageFieldKind::Page => "{PAGE}",
                        PageFieldKind::NumPages => "{NUMPAGES}",
                        PageFieldKind::SectionPages => "{SECTIONPAGES}",
                    };
                    push(&mut cells, label, t.muted_style(), None);
                }
                InlineSegment::NoteRef {
                    note_kind,
                    id,
                    display_mark,
                } => {
                    let (kind, id) = (*note_kind, *id);
                    let label = note_label(kind, display_mark);
                    let at = hit(DocHit::Note { kind, id });
                    push(&mut cells, &label, t.tag_style(), at);
                }
            }
        }
        for id in &p.comment_ids {
            let own = self.comments.iter().find(|c| c.id == *id);
            let done = if own.is_some_and(|c| c.resolved) {
                "✓"
            } else {
                ""
            };
            let replies = self.comments.iter();
            let replies = match replies.filter(|c| c.parent_id.as_ref() == Some(id)).count() {
                0 => String::new(),
                n => format!(" (+{n})"),
            };
            let at = hit(DocHit::Comment(id.clone()));
            push(&mut cells, " ", base, None);
            push(
                &mut cells,
                &format!("[{done}#{id}{replies}]"),
                t.tag_style(),
                at,
            );
        }
        for c in self.charts.iter().filter(|c| c.para_path == p.path) {
            let title = c.title.as_ref().map_or(String::new(), |t| format!("{t} "));
            let (kind, n) = (&c.chart_type, c.series.len());
            let label = format!("[chart: {title}({kind}, {n} series)]");
            let lead = if cells.is_empty() { "" } else { "\n" };
            push(&mut cells, lead, base, None);
            push(&mut cells, &label, t.muted_style(), None);
        }

        let start = out.total_lines;
        flow(cells, &hits, DocHit::BlockPath(p.path.clone()), width, out);
        if let Some(index) = &mut out.index {
            index.blocks.push((p.path.clone(), start));
            if p.heading_level.is_some() {
                index.headings.push((p.path.clone(), start));
            }
            if self.selected == Some(&p.path) && out.clip != Some(0) {
                index.select(start, out.total_lines - 1);
            }
        }
    }

    /// Footnotes and endnotes after the body, one entry each.
    fn appendix(&self, width: usize, out: &mut Layout) {
        let t = self.theme;
        out.blank();
        if out.next_visible() {
            let mut title = Row::default();
            push(&mut title.cells, "─── Notes ───", t.muted_style(), None);
            out.win_rows.push(title);
        }
        for note in self.notes {
            let mut cells = Vec::new();
            let label = note_label(note.kind, &note.display_mark);
            push(&mut cells, &label, t.tag_style(), None);
            push(&mut cells, " ", t.primary_style(), None);
            push(&mut cells, &note.text, t.primary_style(), None);
            let (kind, id) = (note.kind, note.id);
            flow(cells, &[], DocHit::Note { kind, id }, width, out);
        }
    }

    /// Draws `tbl` on its column grid: a cell merged across columns or rows is one box, with no
    /// border inside it and its text flowing through the rows it covers.
    fn table(&self, tbl: &TableData, width: usize, out: &mut Layout) {
        let markup = self.revision_mode == RevisionViewMode::AllMarkup;
        let hidden = self.revision_mode == RevisionViewMode::Final;
        // Physical index of each row on screen.
        let shown: Vec<usize> = (0..tbl.rows.len())
            .filter(|&r| !(hidden && tbl.rows[r].deleted))
            .collect();
        let feet = resolve_table_footprints(tbl);
        let used = feet.iter().map(|f| f.col_start + f.col_span).max();
        let ncols = used.unwrap_or(0).max(tbl.grid_cols_dxa.len()).max(1);
        // At least one column per cell; narrower viewports clip the right edge when drawn.
        let inner = width.saturating_sub(ncols + 1).max(ncols);
        let widths = column_widths(&tbl.grid_cols_dxa, ncols, inner);

        // Measure each cell with an empty window. Match ordinals are global from
        // the start, but line numbers stay local until all merge heights are known.
        // owner[shown row][grid column]: the span drawn there, `None` where the row has no cell.
        let mut owner = vec![vec![None; ncols]; shown.len()];
        let mut spans: Vec<Span> = Vec::new();
        for f in &feet {
            let row = shown.partition_point(|&r| r < f.row_start);
            let below = shown[row..].iter();
            let rows = below.take_while(|&&r| r < f.row_start + f.row_span).count();
            if rows == 0 {
                continue;
            }
            let cols = f.col_start..f.col_start + f.col_span;
            let source = &tbl.rows[f.physical_row];
            let cell = &source.cells[f.physical_col];
            let width = widths[cols.clone()].iter().sum::<usize>() + f.col_span - 1;
            let first_match = out.matches;
            let clip = out.clip.map_or(width, |limit| {
                let x = 1 + cols.start + widths[..cols.start].iter().sum::<usize>();
                width.min(limit.saturating_sub(x))
            });
            let mut content = Layout {
                query: out.query,
                matches: first_match,
                index: out.index.as_ref().map(|_| Index::default()),
                clip: Some(clip),
                ..Layout::default()
            };
            for block in &cell.blocks {
                self.block(block, width, &mut content);
            }
            out.matches = content.matches;
            for line in &mut owner[row..row + rows] {
                line[cols.clone()].fill(Some(spans.len()));
            }
            spans.push(Span {
                row,
                rows,
                cols: f.col_span,
                width,
                source,
                cell,
                first_match,
                content,
            });
        }

        // A row is as tall as its tallest unmerged cell; a vertical merge also has the rules
        // between its rows to write on, and stretches its last row when that is not enough.
        let mut heights = vec![1; shown.len()];
        for s in spans.iter().filter(|s| s.rows == 1) {
            heights[s.row] = heights[s.row].max(s.content.total_lines);
        }
        for s in spans.iter().filter(|s| s.rows > 1) {
            let have = heights[s.row..s.row + s.rows].iter().sum::<usize>() + s.rows - 1;
            heights[s.row + s.rows - 1] += s.content.total_lines.saturating_sub(have);
        }
        let start = out.total_lines;
        if let Some(index) = &mut out.index {
            index.blocks.push((tbl.path.clone(), start));
        }
        if shown.is_empty() {
            return;
        }
        // One leading rule and one rule after each row, including the bottom border.
        let mut tops = vec![1];
        for h in heights {
            tops.push(tops.last().unwrap() + h + 1);
        }
        out.total_lines += tops[shown.len()];
        if let Some(index) = &mut out.index {
            if self.selected == Some(&tbl.path) && out.clip != Some(0) {
                index.select(start, out.total_lines - 1);
            }
        }

        // Translate the marks, then refill just the intersecting part of each cell.
        for s in &mut spans {
            let at = start + tops[s.row];
            if let Some(index) = &mut out.index {
                index.blocks.push((s.cell.path.clone(), at));
                if self.selected == Some(&s.cell.path) && s.content.clip != Some(0) {
                    index.select(at, start + tops[s.row + s.rows] - 2);
                }
                index.append_cell(s.content.index.take().unwrap(), at);
            }
            if at >= out.win_end || at + s.content.total_lines <= out.win_start {
                continue;
            }
            s.content = Layout {
                query: out.query,
                matches: s.first_match,
                win_start: out.win_start.saturating_sub(at),
                win_end: out.win_end - at,
                ..Layout::default()
            };
            for block in &s.cell.blocks {
                if s.content.total_lines >= s.content.win_end {
                    break;
                }
                self.block(block, s.width, &mut s.content);
            }
            let struck = (markup && s.source.deleted).then(|| self.deleted_style());
            for c in s.content.win_rows.iter_mut().flat_map(|r| &mut r.cells) {
                if s.source.tbl_header {
                    c.style = c.style.add_modifier(Modifier::BOLD);
                }
                if let Some(del) = struck {
                    c.style = c.style.patch(del);
                }
            }
        }

        let rule = self.theme.divider_style();
        let own = |row: Option<usize>, c: usize| row.and_then(|r| owner[r].get(c).copied()?);
        let header = |row: Option<usize>| row.is_some_and(|r| tbl.rows[shown[r]].tbl_header);
        for line in start.max(out.win_start)..out.total_lines.min(out.win_end) {
            let y = line - start;
            let next = tops.partition_point(|&top| top <= y);
            let above = next.checked_sub(1);
            let below = if y + 1 == tops[next] {
                (next < shown.len()).then_some(next)
            } else {
                above
            };
            let seam = above != below;
            // A rule runs wherever the cells above and below differ, a border wherever the
            // cells left and right do.
            let ruled = |c: usize| seam && own(above, c) != own(below, c);
            let border = |row, c: usize| c.checked_sub(1).and_then(|l| own(row, l)) != own(row, c);
            let (dash, joints) = match header(above) && below.is_some() && !header(below) {
                true => ('═', &HEADER_JOINTS),
                false => ('─', &JOINTS),
            };
            let mut row = Row::default();
            if seam {
                row.hits
                    .push((0, width, DocHit::BlockPath(tbl.path.clone())));
            }
            let (mut c, mut x) = (0, 0);
            loop {
                let arms = [
                    border(above, c),
                    border(below, c),
                    c > 0 && ruled(c - 1),
                    ruled(c),
                ];
                let joint = arms
                    .iter()
                    .fold(0, |bits, &arm| bits << 1 | usize::from(arm));
                row.cells.push(cell(joints[joint], rule));
                x += 1;
                if c == ncols {
                    break;
                }
                let Some(s) = own(above, c).filter(|_| !ruled(c)).map(|i| &spans[i]) else {
                    let fill = if ruled(c) { dash } else { ' ' };
                    row.cells.extend(repeat_n(cell(fill, rule), widths[c]));
                    x += widths[c];
                    c += 1;
                    continue;
                };
                let w = s.width;
                row.hits
                    .push((x, w, DocHit::BlockPath(s.cell.path.clone())));
                let mut used = 0;
                let local = y - tops[s.row] - s.content.win_start;
                if let Some(text) = s.content.win_rows.get(local) {
                    let (shown, columns) = clipped(&text.cells, w);
                    used = columns;
                    row.cells.extend_from_slice(shown);
                    let inside = text.hits.iter().filter(|(hx, ..)| *hx < w);
                    row.hits
                        .extend(inside.map(|(hx, hw, h)| (x + hx, (*hw).min(w - hx), h.clone())));
                }
                row.cells
                    .extend(repeat_n(cell(' ', Style::default()), w - used));
                x += w;
                c += s.cols;
            }
            // A deleted row answers as its revision wherever it is clicked.
            if let Some(r) = above.filter(|_| !seam).map(|v| shown[v]) {
                if markup && tbl.rows[r].deleted {
                    let path = format!("{}/tr[{}]", tbl.path, r + 1);
                    row.hits.push((0, x, DocHit::Revision(path)));
                }
            }
            out.win_rows.push(row);
        }
    }
}

/// The same prefix must be indexed and drawn when a table clips a wide glyph.
fn clipped(line: &[Cell], width: usize) -> (&[Cell], usize) {
    let mut used = 0;
    for (i, c) in line.iter().enumerate() {
        let w = cw(c.ch);
        if used + w > width {
            return (&line[..i], used);
        }
        used += w;
    }
    (line, used)
}

/// Numbers the search matches in one block's unwrapped `cells`, wraps them to `width` and
/// appends the lines. Marking before wrapping lets a match run on across a line break, where the
/// space it broke at is dropped. `block` is the hit target of each whole line; inline targets,
/// pushed after it, win in `hit_test`.
fn flow(mut cells: Vec<Cell>, hits: &[DocHit], block: DocHit, width: usize, out: &mut Layout) {
    let n = out.query.len();
    let mut next = out.matches;
    let mut at = 0;
    while n > 0 && at + n <= cells.len() {
        let folded = cells[at..at + n].iter().map(|c| fold(c.ch));
        if folded.eq(out.query.iter().copied()) {
            for c in &mut cells[at..at + n] {
                c.match_idx = Some(out.matches);
            }
            out.matches += 1;
            at += n;
        } else {
            at += 1;
        }
    }
    let matched = next != out.matches;
    let para_idx = match (&mut out.index, &block) {
        (Some(index), DocHit::BlockPath(path)) if matched => {
            index.paths.push(path.clone());
            Some(index.paths.len() - 1)
        }
        _ => None,
    };
    wrap(&cells, width, |line| {
        if let Some(index) = out.index.as_mut().filter(|_| matched) {
            let shown = out.clip.map_or(line, |w| clipped(line, w).0);
            let mut ordinals = shown.iter().filter_map(|c| c.match_idx);
            if let Some(first) = ordinals.next() {
                index.lines.push(out.total_lines);
                if next < first {
                    index.runs.push(MatchRun {
                        end: first,
                        line: usize::MAX,
                        para_idx,
                    });
                }
                let end = ordinals.next_back().unwrap_or(first) + 1;
                if next < end {
                    index.runs.push(MatchRun {
                        end,
                        line: out.total_lines,
                        para_idx,
                    });
                    next = end;
                }
            }
        }
        if !out.next_visible() {
            return;
        }
        let mut row_hits = vec![(0, width, block.clone())];
        let (mut x, mut open) = (0, None);
        for c in line {
            match (c.hit, row_hits.last_mut()) {
                (Some(_), Some(last)) if c.hit == open => last.1 += cw(c.ch),
                (Some(i), _) => row_hits.push((x, cw(c.ch), hits[i].clone())),
                (None, _) => {}
            }
            open = c.hit;
            x += cw(c.ch);
        }
        out.win_rows.push(Row {
            cells: line.to_vec(),
            hits: row_hits,
        });
    });
    if let Some(index) = out.index.as_mut().filter(|_| next < out.matches) {
        index.runs.push(MatchRun {
            end: out.matches,
            line: usize::MAX,
            para_idx,
        });
    }
}

/// Splits `inner` columns of text among `ncols` grid columns in proportion to `grid`
/// (`<w:tblGrid>` widths), or evenly when the grid is missing, zero or of another length. No
/// column is narrower than 1.
fn column_widths(grid: &[u32], ncols: usize, inner: usize) -> Vec<usize> {
    let total: u64 = grid.iter().map(|&g| u64::from(g)).sum();
    let mut widths: Vec<usize> = if grid.len() == ncols && total > 0 {
        let share = |g: u32| (inner as u64 * u64::from(g) / total) as usize;
        grid.iter().map(|&g| share(g).max(1)).collect()
    } else {
        vec![inner / ncols; ncols]
    };
    // Rounding leaves a few columns to hand out from the left; the 1-column floor can overdraw,
    // which the widest columns pay back.
    let sum: usize = widths.iter().sum();
    for i in 0..inner.saturating_sub(sum) {
        widths[i % ncols] += 1;
    }
    for _ in inner..sum {
        if let Some(widest) = widths.iter_mut().rev().max_by_key(|w| **w) {
            *widest -= 1;
        }
    }
    widths
}

fn cell(ch: char, style: Style) -> Cell {
    Cell {
        ch,
        style,
        hit: None,
        match_idx: None,
    }
}

fn push(cells: &mut Vec<Cell>, text: &str, style: Style, hit: Option<usize>) {
    cells.extend(text.chars().map(|ch| Cell {
        hit,
        ..cell(ch, style)
    }));
}

fn cw(ch: char) -> usize {
    ch.width().unwrap_or(0)
}

fn fold(ch: char) -> char {
    ch.to_lowercase().next().unwrap_or(ch)
}

/// `[fn1]` / `[en1]`: the mark of a footnote or endnote.
fn note_label(kind: NoteKind, mark: &str) -> String {
    match kind {
        NoteKind::Footnote => format!("[fn{mark}]"),
        NoteKind::Endnote => format!("[en{mark}]"),
    }
}

/// `[+author: text]` / `[-text]`: tracked changes stay readable without color.
fn redline(sign: char, author: &Option<String>, text: &str) -> String {
    match author {
        Some(a) => format!("[{sign}{a}: {text}]"),
        None => format!("[{sign}{text}]"),
    }
}

/// Greedy wrap by display width: breaks after the last space when one exists, otherwise
/// between characters, so wide Hangul/CJK glyphs are never split. `'\n'` forces a break.
fn wrap(cells: &[Cell], width: usize, mut emit: impl FnMut(&[Cell])) {
    let (mut start, mut used) = (0, 0);
    for (i, c) in cells.iter().enumerate() {
        if c.ch == '\n' {
            emit(&cells[start..i]);
            start = i + 1;
            used = 0;
            continue;
        }
        let w = cw(c.ch);
        if used + w > width && start < i {
            let end = match cells[start..i].iter().rposition(|c| c.ch == ' ') {
                Some(j) if c.ch != ' ' && j > 0 => start + j + 1,
                _ => i,
            };
            emit(&cells[start..end]);
            start = end;
            used = cells[start..i].iter().map(|c| cw(c.ch)).sum();
            if c.ch == ' ' {
                start += 1;
                continue;
            }
        }
        used += w;
    }
    emit(&cells[start..]);
}

#[test]
fn fifty_million_matches_share_lines_and_paths_in_a_window() {
    let paragraph = format!("<w:p><w:r><w:t>{}</w:t></w:r></w:p>", "A".repeat(1_000));
    let ns = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
    let body = paragraph.repeat(50_000);
    let mut patch = bitefoundry_opc::PackagePatch::default();
    patch.replace(
        "word/document.xml",
        format!("<w:document {ns}><w:body>{body}</w:body></w:document>"),
    );
    drop(body);
    let blank = DocxDocument::create_blank().unwrap();
    let bytes = blank.package.save_patched_to_bytes(&patch).unwrap();
    drop(patch);
    let doc = DocxDocument::from_bytes(bytes, Default::default()).unwrap();
    let theme = bitefoundry_theme::midnight_dark();
    let viewer = || DocViewer::from_document(&doc, &theme);
    let mut state = DocViewState::new();
    let area = Rect::new(0, 0, 250, 6);
    let mut buf = Buffer::empty(area);
    viewer().render(area, &mut buf, &mut state);
    assert_eq!(state.total_lines, 249_999); // four lines per paragraph and 49,999 separators
    assert_eq!(buf[(249, 5)].symbol(), "A");

    state.scroll_down(6);
    state.set_search_query("A");
    state.reveal_selected();
    let last = "/body/p[50000]";
    let win_rows = viewer()
        .selected_path(Some(last))
        .visible_rows(250, &mut state);
    assert_eq!(win_rows.len(), usize::from(area.height));
    assert_eq!(state.scroll, 249_993);
    assert_eq!(win_rows[5].cells[249].match_idx, Some(49_999_999));
    assert_eq!(state.total_matches, 50_000_000);
    assert_eq!(state.match_runs.len(), 200_000);
    assert_eq!(state.match_paths.len(), 50_000);
    assert_eq!(state.block_lines.len(), 50_000);
    assert_eq!(state.search_match_lines.len(), 200_000);
    assert_eq!(state.search_match_lines[199_999], 249_998);

    assert!(state.jump_to_next_match());
    assert_eq!(state.active_match, Some(49_998_750));
    assert!(state.jump_to_prev_match());
    assert_eq!(state.active_match_line(), Some(249_992));
    assert_eq!(state.active_match_path(), Some("/body/p[49999]"));
    state.scroll_up(usize::MAX);
    state.active_match = None;
    assert!(state.jump_to_prev_match());
    assert_eq!(state.active_match, Some(49_999_999));
    assert_eq!(state.active_match_line(), Some(249_998));
    assert_eq!(state.active_match_path(), Some(last));
    assert!(state.jump_to_next_match());
    assert_eq!((state.active_match, state.scroll), (Some(0), 0));
    assert!(state.jump_to_next_match());
    assert_eq!(state.active_match, Some(1));
    state.scroll_down(usize::MAX);
    assert_eq!(state.scroll, 249_993);
    viewer().render(area, &mut buf, &mut state);
    assert_eq!(state.scroll, 0);
    assert_eq!(state.total_matches, 50_000_000);
    assert!(buf[(1, 0)].modifier.contains(Modifier::UNDERLINED));
    assert!(!buf[(0, 0)].modifier.contains(Modifier::UNDERLINED));
}
