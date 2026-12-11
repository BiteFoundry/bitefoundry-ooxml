//! Reusable scrollable Ratatui 0.30 document viewer widget (`feature = "tui"`).

use crate::types::{
    BodyBlock, ChartSummary, CommentItem, InlineSegment, NoteKind, PageFieldKind, ParagraphData,
    TableData,
};
use bitefoundry_theme::ThemeTokens;
use ratatui::buffer::Buffer;
use ratatui::layout::Rect;
use ratatui::style::{Modifier, Style};
use ratatui::widgets::StatefulWidget;
use std::mem;
use unicode_width::UnicodeWidthChar;

/// Mouse hit target recorded during the last [`DocViewer`] render pass.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum DocHit {
    BlockPath(String),
    Comment(String),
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
    pub(crate) hit_rects: Vec<(Rect, DocHit)>,
    reveal: bool,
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

    /// Jumps scroll to the next wrapped line containing `search_query` after current `scroll`,
    /// wrapping to the first match once the view is scrolled to the end (render clamps `scroll`,
    /// so matches on the last page are all already visible).
    pub fn jump_to_next_match(&mut self) -> bool {
        if self.search_match_lines.is_empty() {
            return false;
        }
        let max_scroll = self
            .total_lines
            .saturating_sub(self.last_viewport_height.max(1));
        let target = self
            .search_match_lines
            .iter()
            .copied()
            .find(|&line| line > self.scroll && self.scroll < max_scroll)
            .unwrap_or(self.search_match_lines[0]);
        self.scroll = target;
        true
    }

    /// Jumps scroll to the previous wrapped line containing `search_query` before current `scroll`.
    pub fn jump_to_prev_match(&mut self) -> bool {
        if self.search_match_lines.is_empty() {
            return false;
        }
        let target = self
            .search_match_lines
            .iter()
            .rev()
            .copied()
            .find(|&line| line < self.scroll)
            .unwrap_or(*self.search_match_lines.last().unwrap_or(&0));
        self.scroll = target;
        true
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
    pub theme: &'a ThemeTokens,
    pub selected: Option<&'a str>,
}

impl<'a> DocViewer<'a> {
    pub fn new(blocks: &'a [BodyBlock], theme: &'a ThemeTokens) -> Self {
        Self {
            blocks,
            comments: &[],
            charts: &[],
            theme,
            selected: None,
        }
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
        let mut doc = Layout::default();
        self.layout(self.blocks, width, true, &mut doc);

        // Case-insensitive search per wrapped line; matches are highlighted in place.
        state.search_match_lines.clear();
        let query: Vec<char> = state.search_query.chars().map(fold).collect();
        if !query.is_empty() {
            let mark = self.theme.accent_style().add_modifier(Modifier::REVERSED);
            for (i, row) in doc.rows.iter_mut().enumerate() {
                let folded: Vec<char> = row.cells.iter().map(|c| fold(c.ch)).collect();
                let starts: Vec<usize> = folded
                    .windows(query.len())
                    .enumerate()
                    .filter(|(_, w)| *w == query.as_slice())
                    .map(|(s, _)| s)
                    .collect();
                for &s in &starts {
                    for c in &mut row.cells[s..s + query.len()] {
                        c.style = c.style.patch(mark);
                    }
                }
                if !starts.is_empty() {
                    state.search_match_lines.push(i);
                }
            }
        }

        state.total_lines = doc.rows.len();
        state.heading_lines = doc.headings;
        state.block_lines = doc.blocks;
        let height = usize::from(area.height);
        let selected =
            |h: &DocHit| matches!(h, DocHit::BlockPath(p) if Some(p.as_str()) == self.selected);
        if mem::take(&mut state.reveal) {
            let on = |row: &Row| row.hits.iter().any(|(.., h)| selected(h));
            let ends = doc
                .rows
                .iter()
                .position(on)
                .zip(doc.rows.iter().rposition(on));
            if let Some((first, last)) = ends {
                if first < state.scroll || last - first >= height {
                    state.scroll = first;
                } else if last >= state.scroll + height {
                    state.scroll = last + 1 - height;
                }
            }
        }
        state.scroll = state.scroll.min(state.total_lines.saturating_sub(height));

        for pos in area.positions() {
            buf[pos].reset();
        }
        buf.set_style(area, self.theme.canvas_style());
        let visible = doc.rows.iter().skip(state.scroll).take(height);
        for (y, row) in (area.y..).zip(visible) {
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

/// One display character with its style; `badge` indexes the paragraph's `comment_ids`.
#[derive(Clone)]
struct Cell {
    ch: char,
    style: Style,
    badge: Option<usize>,
}

/// One wrapped screen line plus `(x, width, hit)` regions relative to the layout's left edge.
struct Row {
    cells: Vec<Cell>,
    hits: Vec<(usize, usize, DocHit)>,
}

/// Wrapped lines and `(path, line)` marks for one width; nested table cells get their own.
#[derive(Default)]
struct Layout {
    rows: Vec<Row>,
    blocks: Vec<(String, usize)>,
    headings: Vec<(String, usize)>,
}

impl DocViewer<'_> {
    /// Lays out `blocks` at `width`; top-level blocks get a blank separator line between them.
    fn layout(&self, blocks: &[BodyBlock], width: usize, spaced: bool, out: &mut Layout) {
        for (i, block) in blocks.iter().enumerate() {
            if spaced && i > 0 {
                out.rows.push(Row {
                    cells: Vec::new(),
                    hits: Vec::new(),
                });
            }
            match block {
                BodyBlock::Paragraph(p) => self.paragraph(p, width, out),
                BodyBlock::Table(t) => self.table(t, width, out),
            }
        }
    }

    fn paragraph(&self, p: &ParagraphData, width: usize, out: &mut Layout) {
        let t = self.theme;
        let base = p
            .heading_level
            .map_or_else(|| t.primary_style(), |level| t.heading_style(level));
        // Redline colors via `fg` (Reset under no_color); markers + modifiers carry the meaning.
        let ins = Style::default()
            .fg(t.success)
            .add_modifier(Modifier::UNDERLINED);
        let del = Style::default()
            .fg(t.error)
            .add_modifier(Modifier::CROSSED_OUT);
        let mut cells = Vec::new();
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
                    ..
                } => {
                    let mut style = base;
                    for (on, m) in [
                        (bold, Modifier::BOLD),
                        (italic, Modifier::ITALIC),
                        (underline, Modifier::UNDERLINED),
                        (strike, Modifier::CROSSED_OUT),
                    ] {
                        if *on {
                            style = style.add_modifier(m);
                        }
                    }
                    push(&mut cells, text, style, None);
                }
                InlineSegment::Inserted { author, text, .. } => {
                    push(&mut cells, &redline('+', author, text), ins, None)
                }
                InlineSegment::Deleted { author, text, .. } => {
                    push(&mut cells, &redline('-', author, text), del, None)
                }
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
                    display_mark,
                    ..
                } => {
                    let prefix = match note_kind {
                        NoteKind::Footnote => "fn",
                        NoteKind::Endnote => "en",
                    };
                    push(
                        &mut cells,
                        &format!("[{prefix}{display_mark}]"),
                        t.tag_style(),
                        None,
                    );
                }
            }
        }
        for (i, id) in p.comment_ids.iter().enumerate() {
            push(&mut cells, " ", base, None);
            push(&mut cells, &format!("[#{id}]"), t.tag_style(), Some(i));
        }
        for c in self.charts.iter().filter(|c| c.para_path == p.path) {
            let title = c.title.as_ref().map_or(String::new(), |t| format!("{t} "));
            let (kind, n) = (&c.chart_type, c.series.len());
            let label = format!("[chart: {title}({kind}, {n} series)]");
            let lead = if cells.is_empty() { "" } else { "\n" };
            push(&mut cells, lead, base, None);
            push(&mut cells, &label, t.muted_style(), None);
        }

        let start = out.rows.len();
        out.blocks.push((p.path.clone(), start));
        if p.heading_level.is_some() {
            out.headings.push((p.path.clone(), start));
        }
        for line in wrap(cells, width) {
            // Block hit first so the comment badges pushed after it win in `hit_test`.
            let mut hits = vec![(0, width, DocHit::BlockPath(p.path.clone()))];
            let mut x = 0;
            for c in &line {
                if let Some(i) = c.badge {
                    let id = &p.comment_ids[i];
                    match hits.last_mut() {
                        Some((hx, hw, DocHit::Comment(last))) if last == id && *hx + *hw == x => {
                            *hw += cw(c.ch)
                        }
                        _ => hits.push((x, cw(c.ch), DocHit::Comment(id.clone()))),
                    }
                }
                x += cw(c.ch);
            }
            out.rows.push(Row { cells: line, hits });
        }
    }

    fn table(&self, tbl: &TableData, width: usize, out: &mut Layout) {
        let ncols = tbl
            .rows
            .iter()
            .map(|r| r.cells.len())
            .max()
            .unwrap_or(0)
            .max(1);
        // At least one column per cell; narrower viewports clip the right edge when drawn.
        let inner = width.saturating_sub(ncols + 1).max(ncols);
        let widths: Vec<usize> = (0..ncols)
            .map(|i| inner / ncols + usize::from(i < inner % ncols))
            .collect();
        let line = self.theme.divider_style();
        let border = |l: char, m: char, r: char| {
            let mut s = String::from(l);
            for (i, w) in widths.iter().enumerate() {
                if i > 0 {
                    s.push(m);
                }
                s.push_str(&"─".repeat(*w));
            }
            s.push(r);
            let mut cells = Vec::new();
            push(&mut cells, &s, line, None);
            let hits = vec![(0, width, DocHit::BlockPath(tbl.path.clone()))];
            Row { cells, hits }
        };

        out.blocks.push((tbl.path.clone(), out.rows.len()));
        out.rows.push(border('┌', '┬', '┐'));
        for (r, row) in tbl.rows.iter().enumerate() {
            if r > 0 {
                out.rows.push(border('├', '┼', '┤'));
            }
            let start = out.rows.len();
            let mut subs = Vec::new();
            for (cell, &w) in row.cells.iter().zip(&widths) {
                let mut sub = Layout::default();
                self.layout(&cell.blocks, w, false, &mut sub);
                out.blocks.push((cell.path.clone(), start));
                out.blocks
                    .extend(sub.blocks.iter().map(|(p, i)| (p.clone(), start + i)));
                out.headings.extend(
                    mem::take(&mut sub.headings)
                        .into_iter()
                        .map(|(p, i)| (p, start + i)),
                );
                subs.push(sub);
            }
            let height = subs.iter().map(|s| s.rows.len()).max().unwrap_or(0).max(1);
            for y in 0..height {
                let mut cells = Vec::new();
                let mut hits = Vec::new();
                push(&mut cells, "│", line, None);
                let mut x = 1;
                for (c, &w) in widths.iter().enumerate() {
                    let path = row.cells.get(c).map_or(&tbl.path, |cell| &cell.path);
                    hits.push((x, w, DocHit::BlockPath(path.clone())));
                    let mut used = 0;
                    if let Some(sub_row) = subs.get(c).and_then(|s| s.rows.get(y)) {
                        for cell in &sub_row.cells {
                            if used + cw(cell.ch) > w {
                                break;
                            }
                            used += cw(cell.ch);
                            cells.push(cell.clone());
                        }
                        let inside = sub_row.hits.iter().filter(|(hx, ..)| *hx < w);
                        hits.extend(
                            inside.map(|(hx, hw, h)| (x + hx, (*hw).min(w - hx), h.clone())),
                        );
                    }
                    push(&mut cells, &" ".repeat(w - used), Style::default(), None);
                    push(&mut cells, "│", line, None);
                    x += w + 1;
                }
                out.rows.push(Row { cells, hits });
            }
        }
        out.rows.push(border('└', '┴', '┘'));
    }
}

fn push(cells: &mut Vec<Cell>, text: &str, style: Style, badge: Option<usize>) {
    cells.extend(text.chars().map(|ch| Cell { ch, style, badge }));
}

fn cw(ch: char) -> usize {
    ch.width().unwrap_or(0)
}

fn fold(ch: char) -> char {
    ch.to_lowercase().next().unwrap_or(ch)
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
fn wrap(cells: Vec<Cell>, width: usize) -> Vec<Vec<Cell>> {
    let mut rows = Vec::new();
    let (mut cur, mut used) = (Vec::new(), 0);
    for c in cells {
        if c.ch == '\n' {
            rows.push(mem::take(&mut cur));
            used = 0;
            continue;
        }
        let w = cw(c.ch);
        if used + w > width && !cur.is_empty() {
            let carry = match cur.iter().rposition(|c: &Cell| c.ch == ' ') {
                Some(i) if c.ch != ' ' && i > 0 => cur.split_off(i + 1),
                _ => Vec::new(),
            };
            rows.push(mem::replace(&mut cur, carry));
            used = cur.iter().map(|c| cw(c.ch)).sum();
            if c.ch == ' ' {
                continue;
            }
        }
        used += w;
        cur.push(c);
    }
    rows.push(cur);
    rows
}
