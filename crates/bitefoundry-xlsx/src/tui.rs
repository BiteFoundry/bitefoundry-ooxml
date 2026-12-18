//! Reusable virtualized Ratatui 0.30 spreadsheet grid widget (`feature = "tui"`).

use crate::types::{col_to_letters, CellCoord, CellValue, SheetGridData};
use bitefoundry_theme::ThemeTokens;
use ratatui::buffer::Buffer;
use ratatui::layout::Rect;
use ratatui::widgets::StatefulWidget;
use std::borrow::Cow;
use std::collections::BTreeMap;
use std::iter;
use unicode_width::UnicodeWidthChar;

/// Mouse hit target recorded during the last [`SpreadsheetGrid`] render pass.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum GridHit {
    Cell(CellCoord),
    ColHeader(u32),
    ColDivider(u32),
    RowHeader(u32),
}

/// Interactive viewport, cursor, and column-width state for [`SpreadsheetGrid`].
#[derive(Debug, Clone)]
pub struct GridState {
    pub cursor: CellCoord,
    pub top_row: u32,
    pub left_col: u32,
    pub default_col_width: u16,
    pub col_widths: BTreeMap<u32, u16>,
    pub show_formulas: bool,
    pub last_viewport_rows: u32,
    pub last_viewport_cols: u32,
    pub(crate) hit_rects: Vec<(Rect, GridHit)>,
    follow_cursor: bool,
}

impl Default for GridState {
    fn default() -> Self {
        Self::new()
    }
}

impl GridState {
    pub fn new() -> Self {
        Self {
            cursor: CellCoord { row: 1, col: 1 },
            top_row: 1,
            left_col: 1,
            default_col_width: 14,
            col_widths: BTreeMap::new(),
            show_formulas: false,
            last_viewport_rows: 1,
            last_viewport_cols: 1,
            hit_rects: Vec::new(),
            follow_cursor: true,
        }
    }

    /// Whether rendering scrolls the viewport to keep the cursor visible (on by default).
    pub fn follow_cursor(&self) -> bool {
        self.follow_cursor
    }

    /// Disable tracking to scroll the viewport independently of the cursor.
    pub fn set_follow_cursor(&mut self, follow: bool) {
        self.follow_cursor = follow;
    }

    pub fn col_width(&self, col: u32) -> u16 {
        self.col_widths
            .get(&col)
            .copied()
            .unwrap_or(self.default_col_width)
    }

    pub fn set_col_width(&mut self, col: u32, width: u16) {
        self.col_widths.insert(col, width.clamp(4, 60));
    }

    pub fn move_cursor(&mut self, dr: i32, dc: i32, max_row: u32, max_col: u32) {
        let row = (self.cursor.row as i64 + dr as i64).clamp(1, max_row.max(1) as i64) as u32;
        let col = (self.cursor.col as i64 + dc as i64).clamp(1, max_col.max(1) as i64) as u32;
        self.cursor = CellCoord { row, col };
    }

    pub fn jump_home(&mut self) {
        self.cursor = CellCoord { row: 1, col: 1 };
        self.top_row = 1;
        self.left_col = 1;
    }

    pub fn jump_end(&mut self, max_row: u32, max_col: u32) {
        self.cursor = CellCoord {
            row: max_row.max(1),
            col: max_col.max(1),
        };
    }

    pub fn page_down(&mut self, max_row: u32) {
        let step = self.last_viewport_rows.max(1) as i32;
        self.move_cursor(step, 0, max_row, u32::MAX);
    }

    pub fn page_up(&mut self, max_row: u32) {
        let step = self.last_viewport_rows.max(1) as i32;
        self.move_cursor(-step, 0, max_row, u32::MAX);
    }

    pub fn ensure_visible(&mut self, view_rows: u32, view_cols: u32) {
        let vr = view_rows.max(1);
        let vc = view_cols.max(1);
        if self.cursor.row < self.top_row {
            self.top_row = self.cursor.row;
        } else if self.cursor.row >= self.top_row + vr {
            self.top_row = self.cursor.row - vr + 1;
        }
        if self.cursor.col < self.left_col {
            self.left_col = self.cursor.col;
        } else if self.cursor.col >= self.left_col + vc {
            self.left_col = self.cursor.col - vc + 1;
        }
    }

    pub fn hit_test(&self, x: u16, y: u16) -> Option<GridHit> {
        self.hit_rects.iter().rev().find_map(|(r, h)| {
            if x >= r.x && x < r.x + r.width && y >= r.y && y < r.y + r.height {
                Some(*h)
            } else {
                None
            }
        })
    }
}

/// Virtualized spreadsheet grid widget styled with [`ThemeTokens`].
pub struct SpreadsheetGrid<'a> {
    pub sheet: &'a SheetGridData,
    pub theme: &'a ThemeTokens,
    pub editing_text: Option<&'a str>,
}

impl<'a> SpreadsheetGrid<'a> {
    pub fn new(sheet: &'a SheetGridData, theme: &'a ThemeTokens) -> Self {
        Self {
            sheet,
            theme,
            editing_text: None,
        }
    }

    pub fn editing_text(mut self, text: Option<&'a str>) -> Self {
        self.editing_text = text;
        self
    }
}

impl StatefulWidget for SpreadsheetGrid<'_> {
    type State = GridState;

    fn render(self, area: Rect, buf: &mut Buffer, state: &mut Self::State) {
        state.hit_rects.clear();
        if area.is_empty() {
            return;
        }
        let t = self.theme;
        let rows = u32::from(area.height - 1);

        // Scroll rows first (a column span that already reaches the cursor leaves columns
        // alone): the row-header width depends on the largest visible row number.
        if state.follow_cursor {
            let reach_cursor = state.cursor.col.saturating_sub(state.left_col) + 1;
            state.ensure_visible(rows, reach_cursor);
        } else {
            state.top_row = state.top_row.max(1);
        }
        let last_row = state.top_row + rows.max(1) - 1;
        let header_w = (last_row.ilog10() as u16 + 1).max(4) + 1;
        let avail = area.width.saturating_sub(header_w);

        let mut cols = full_cols(state, avail);
        if state.follow_cursor {
            state.ensure_visible(rows, cols);
            // Columns differ in width, so step right until the cursor column fits completely.
            cols = full_cols(state, avail);
            while state.cursor.col >= state.left_col + cols {
                state.left_col += 1;
                cols = full_cols(state, avail);
            }
        }
        state.last_viewport_rows = rows;
        state.last_viewport_cols = cols;

        let canvas = t.canvas_style();
        let head = t.header_style().patch(t.muted_style());
        let selected = t.nav_selection_style();
        let divider = canvas.patch(t.divider_style());
        let head_divider = head.patch(t.divider_style());
        let num_w = usize::from(header_w - 1);

        // Corner + sticky row numbers.
        let corner = format!("{}│", " ".repeat(num_w));
        buf.set_stringn(
            area.x,
            area.y,
            corner,
            usize::from(area.width),
            head_divider,
        );
        for i in 0..rows {
            let (row, y) = (state.top_row + i, area.y + 1 + i as u16);
            let style = if row == state.cursor.row {
                selected
            } else {
                head
            };
            let label = format!("{row:>num_w$}");
            buf.set_stringn(area.x, y, label, usize::from(area.width), style);
            if header_w <= area.width {
                buf.set_stringn(area.x + header_w - 1, y, "│", 1, head_divider);
            }
            let hit = Rect::new(area.x, y, header_w.min(area.width), 1);
            state.hit_rects.push((hit, GridHit::RowHeader(row)));
        }

        // Visible columns, the last one possibly clipped by the right edge.
        let (mut x, mut col) = (area.x.saturating_add(header_w), state.left_col);
        while x < area.right() {
            let w = state.col_width(col).min(area.right() - x);
            let width = usize::from(w);
            let style = if col == state.cursor.col {
                selected
            } else {
                head
            };
            let label = format!("{:^width$}", col_to_letters(col));
            buf.set_stringn(x, area.y, label, width, style);
            state
                .hit_rects
                .push((Rect::new(x, area.y, w, 1), GridHit::ColHeader(col)));

            for i in 0..rows {
                let (row, y) = (state.top_row + i, area.y + 1 + i as u16);
                let coord = CellCoord { row, col };
                let at_cursor = coord == state.cursor;
                let cell = self.sheet.cells.get(&(row, col));
                let edit = self.editing_text.filter(|_| at_cursor);
                let (text, right, tail): (Cow<str>, bool, bool) = match (edit, cell) {
                    (Some(e), _) => (Cow::Borrowed(e), false, true),
                    (None, Some(c)) => match &c.formula {
                        Some(f) if state.show_formulas => {
                            (Cow::Owned(format!("={f}")), false, false)
                        }
                        _ => {
                            let number = matches!(c.value, CellValue::Number(_));
                            (Cow::Borrowed(c.display.as_str()), number, false)
                        }
                    },
                    (None, None) => (Cow::Borrowed(""), false, false),
                };
                let style = match cell {
                    _ if at_cursor => selected,
                    // `fg` rather than `error_style()`: in no_color that is REVERSED, like the cursor.
                    Some(c) if matches!(c.value, CellValue::Error(_)) => canvas.fg(t.error),
                    Some(c) if c.formula.is_some() => canvas.fg(t.code_fg),
                    _ => canvas,
                };
                buf.set_stringn(x, y, fit(&text, width, right, tail), width, style);
                state
                    .hit_rects
                    .push((Rect::new(x, y, w, 1), GridHit::Cell(coord)));
            }

            let dx = x + w;
            if dx < area.right() {
                buf.set_stringn(dx, area.y, "│", 1, head_divider);
                state
                    .hit_rects
                    .push((Rect::new(dx, area.y, 1, 1), GridHit::ColDivider(col)));
                for i in 0..rows {
                    buf.set_stringn(dx, area.y + 1 + i as u16, "│", 1, divider);
                }
            }
            x = dx.saturating_add(1);
            col += 1;
        }
    }
}

/// Number of columns from `state.left_col` that fit completely in `avail` cells (at least 1).
fn full_cols(state: &GridState, avail: u16) -> u32 {
    let (mut used, mut n) = (0u32, 0u32);
    loop {
        let w = u32::from(state.col_width(state.left_col + n));
        if used + w > u32::from(avail) {
            return n.max(1);
        }
        used += w + 1;
        n += 1;
    }
}

/// Clips or pads `text` to exactly `w` display cells by `unicode-width`, never splitting a
/// wide glyph. Overflow ends with `…`, or starts with it when `tail` keeps the end visible.
fn fit(text: &str, w: usize, right: bool, tail: bool) -> String {
    // Control characters (line breaks inside a cell) are dropped by `Buffer::set_stringn`;
    // turning them into spaces keeps the computed width equal to what gets drawn.
    let chars: Vec<char> = text
        .chars()
        .map(|c| if c.is_control() { ' ' } else { c })
        .collect();
    let cw = |c: &char| c.width().unwrap_or(0);
    let mut used: usize = chars.iter().map(cw).sum();
    let body: String = if used <= w {
        chars.iter().collect()
    } else {
        used = 1; // the ellipsis
        let mut n = 0;
        while n < chars.len() {
            let c = if tail {
                &chars[chars.len() - 1 - n]
            } else {
                &chars[n]
            };
            if used + cw(c) > w {
                break;
            }
            used += cw(c);
            n += 1;
        }
        if tail {
            iter::once(&'…').chain(&chars[chars.len() - n..]).collect()
        } else {
            chars[..n].iter().chain(iter::once(&'…')).collect()
        }
    };
    let pad = " ".repeat(w.saturating_sub(used));
    if right {
        pad + &body
    } else {
        body + &pad
    }
}
