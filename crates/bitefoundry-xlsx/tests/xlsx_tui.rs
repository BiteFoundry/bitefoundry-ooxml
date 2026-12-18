#![cfg(feature = "tui")]

use bitefoundry_xlsx::tui::{GridHit, GridState, SpreadsheetGrid};
use bitefoundry_xlsx::{CellCoord, CellData, CellValue, SheetGridData};
use ratatui::backend::TestBackend;
use ratatui::buffer::Buffer;
use ratatui::Terminal;
use unicode_width::UnicodeWidthStr;

fn cell(row: u32, col: u32, value: CellValue, display: &str, formula: Option<&str>) -> CellData {
    CellData {
        coord: CellCoord { row, col },
        value,
        display: display.to_string(),
        formula: formula.map(str::to_string),
        formula_hidden: false,
        style_index: None,
        num_fmt: None,
    }
}

fn sheet(name: &str, max_row: u32, max_col: u32, cells: Vec<CellData>) -> SheetGridData {
    SheetGridData {
        name: name.to_string(),
        max_row,
        max_col,
        cells: cells
            .into_iter()
            .map(|c| ((c.coord.row, c.coord.col), c))
            .collect(),
    }
}

fn text(row: u32, col: u32, s: &str) -> CellData {
    cell(row, col, CellValue::Text(s.to_string()), s, None)
}

fn budget() -> SheetGridData {
    sheet(
        "예산",
        3,
        3,
        vec![
            text(1, 1, "항목"),
            text(1, 2, "금액"),
            text(2, 1, "서버비"),
            cell(2, 2, CellValue::Number(1000.0), "1,000", None),
            cell(2, 3, CellValue::Error("#DIV/0!".into()), "#DIV/0!", None),
            text(3, 1, "클라우드서버운영비용합계"),
            cell(
                3,
                2,
                CellValue::Number(1000.0),
                "1,000",
                Some("SUM(B2:B10)"),
            ),
        ],
    )
}

fn draw(
    sheet: &SheetGridData,
    state: &mut GridState,
    editing: Option<&str>,
    w: u16,
    h: u16,
) -> Buffer {
    let theme = bitefoundry_theme::midnight_dark();
    let mut terminal = Terminal::new(TestBackend::new(w, h)).unwrap();
    terminal
        .draw(|f| {
            let grid = SpreadsheetGrid::new(sheet, &theme).editing_text(editing);
            f.render_stateful_widget(grid, f.area(), state);
        })
        .unwrap();
    terminal.backend().buffer().clone()
}

/// Row `y` as the terminal shows it: a wide glyph covers the next cell, which is skipped.
fn line(buf: &Buffer, y: u16) -> String {
    let mut out = String::new();
    let mut x = 0;
    while x < buf.area.width {
        let sym = buf[(x, y)].symbol();
        out.push_str(sym);
        x += sym.width().max(1) as u16;
    }
    out
}

#[test]
fn manual_scroll_survives_repeated_frames_until_tracking_resumes() {
    let sheet = sheet("scroll", 100, 20, vec![]);
    let mut state = GridState::default();
    assert!(state.follow_cursor());
    let cursor = CellCoord { row: 2, col: 12 };
    state.cursor = cursor;
    state.set_follow_cursor(false);
    assert!(!state.follow_cursor());
    state.top_row = 40;
    for _ in 0..2 {
        draw(&sheet, &mut state, None, 35, 5);
        assert_eq!(state.cursor, cursor);
        assert_eq!((state.top_row, state.left_col), (40, 1));
        assert_eq!(
            state.hit_test(5, 1),
            Some(GridHit::Cell(CellCoord { row: 40, col: 1 }))
        );
    }
    state.set_follow_cursor(true);
    draw(&sheet, &mut state, None, 35, 5);
    assert_eq!(state.cursor, cursor);
    assert_eq!((state.top_row, state.left_col), (2, 11));
    assert_eq!(state.hit_test(20, 1), Some(GridHit::Cell(cursor)));

    state.set_follow_cursor(false);
    state.top_row = 0;
    draw(&sheet, &mut state, None, 35, 5);
    assert_eq!(state.top_row, 1);
}

#[test]
fn korean_sheet_renders_aligned_headers_truncation_and_styles() {
    let theme = bitefoundry_theme::midnight_dark();
    let mut state = GridState::new();
    let buf = draw(&budget(), &mut state, None, 60, 10);

    assert_eq!(
        line(&buf, 0),
        "    │      A       │      B       │      C       │    D     "
    );
    assert_eq!(
        line(&buf, 1),
        "   1│항목          │금액          │              │          "
    );
    assert_eq!(
        line(&buf, 2),
        "   2│서버비        │         1,000│#DIV/0!       │          "
    );
    assert_eq!(
        line(&buf, 3),
        "   3│클라우드서버… │         1,000│              │          "
    );
    assert_eq!(
        line(&buf, 9),
        "   9│              │              │              │          "
    );
    for y in 0..10 {
        assert_eq!(line(&buf, y).width(), 60, "row {y} overflows");
        for x in [4, 19, 34, 49] {
            assert_eq!(buf[(x, y)].symbol(), "│", "divider at ({x},{y})");
        }
    }
    assert_eq!((state.last_viewport_rows, state.last_viewport_cols), (9, 3));

    // Cursor A1 plus its column/row headers are highlighted; error and formula cells styled.
    assert_eq!(buf[(5, 1)].bg, theme.selection_bg);
    assert_eq!(buf[(5, 0)].bg, theme.selection_bg);
    assert_eq!(buf[(0, 1)].bg, theme.selection_bg);
    assert_ne!(buf[(20, 0)].bg, theme.selection_bg);
    assert_eq!(buf[(35, 2)].fg, theme.error);
    assert_eq!(buf[(29, 3)].fg, theme.code_fg);
    assert_eq!(buf[(29, 2)].fg, theme.fg_primary);

    // A 4-cell column never splits a wide glyph: "서버비" -> "서…" + pad.
    state.set_col_width(1, 4);
    let buf = draw(&budget(), &mut state, None, 60, 10);
    assert!(line(&buf, 2).starts_with("   2│서… │"), "{}", line(&buf, 2));
}

#[test]
fn far_cursor_scrolls_viewport_to_an50000() {
    let far = sheet("big", 50_000, 40, vec![text(50_000, 40, "끝값")]);
    let mut state = GridState::new();
    state.cursor = CellCoord::from_a1("AN50000").unwrap();
    let buf = draw(&far, &mut state, None, 50, 8);

    assert_eq!((state.top_row, state.left_col), (49_994, 38));
    assert_eq!((state.last_viewport_rows, state.last_viewport_cols), (7, 3));
    assert_eq!(
        line(&buf, 0),
        "     │      AL      │      AM      │      AN      "
    );
    assert_eq!(
        line(&buf, 1),
        "49994│              │              │              "
    );
    assert_eq!(
        line(&buf, 7),
        "50000│              │              │끝값          "
    );
    assert_eq!(
        state.hit_test(36, 7),
        Some(GridHit::Cell(CellCoord {
            row: 50_000,
            col: 40
        }))
    );
    assert_eq!(state.hit_test(0, 7), Some(GridHit::RowHeader(50_000)));
}

#[test]
fn inline_edit_and_formula_view_render_in_cursor_cell() {
    let data = budget();
    let mut state = GridState::new();
    state.cursor = CellCoord { row: 3, col: 2 };

    let buf = draw(&data, &mut state, Some("1200"), 60, 10);
    assert_eq!(
        line(&buf, 3),
        "   3│클라우드서버… │1200          │              │          "
    );
    assert_eq!(
        buf[(20, 3)].bg,
        bitefoundry_theme::midnight_dark().selection_bg
    );

    // Long input keeps its tail visible while typing.
    let buf = draw(&data, &mut state, Some("가나다라마바사아자차"), 60, 10);
    assert!(
        line(&buf, 3).contains("│…마바사아자차 │"),
        "{}",
        line(&buf, 3)
    );

    state.show_formulas = true;
    let buf = draw(&data, &mut state, None, 60, 10);
    assert_eq!(
        line(&buf, 3),
        "   3│클라우드서버… │=SUM(B2:B10)  │              │          "
    );
    assert!(line(&buf, 2).contains("│         1,000│"));
}

#[test]
fn hit_test_matches_rendered_layout() {
    let mut state = GridState::new();
    draw(&budget(), &mut state, None, 60, 10);

    let at = |row, col| Some(GridHit::Cell(CellCoord { row, col }));
    assert_eq!(state.hit_test(5, 1), at(1, 1));
    assert_eq!(state.hit_test(18, 3), at(3, 1));
    assert_eq!(state.hit_test(20, 2), at(2, 2));
    assert_eq!(state.hit_test(48, 2), at(2, 3));
    assert_eq!(state.hit_test(59, 9), at(9, 4));
    assert_eq!(state.hit_test(10, 0), Some(GridHit::ColHeader(1)));
    assert_eq!(state.hit_test(55, 0), Some(GridHit::ColHeader(4)));
    assert_eq!(state.hit_test(19, 0), Some(GridHit::ColDivider(1)));
    assert_eq!(state.hit_test(34, 0), Some(GridHit::ColDivider(2)));
    assert_eq!(state.hit_test(49, 0), Some(GridHit::ColDivider(3)));
    assert_eq!(state.hit_test(0, 2), Some(GridHit::RowHeader(2)));
    assert_eq!(state.hit_test(4, 9), Some(GridHit::RowHeader(9)));
    assert_eq!(state.hit_test(0, 0), None);
    assert_eq!(state.hit_test(19, 2), None);

    // Resizing column A moves its divider hit target.
    state.set_col_width(1, 6);
    draw(&budget(), &mut state, None, 60, 10);
    assert_eq!(state.hit_test(11, 0), Some(GridHit::ColDivider(1)));
    assert_eq!(state.hit_test(12, 0), Some(GridHit::ColHeader(2)));
}
