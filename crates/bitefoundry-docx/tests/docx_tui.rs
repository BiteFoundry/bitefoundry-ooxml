#![cfg(feature = "tui")]

use bitefoundry_docx::tui::{DocHit, DocViewState, DocViewer, RevisionViewMode};
use bitefoundry_docx::{
    BodyBlock, CommentItem, DocxDocument, InlineSegment, NoteItem, NoteKind, ParagraphData,
    TableCellData, TableData, TableRowData, VMerge,
};
use bitefoundry_theme::ThemeTokens;
use ratatui::backend::TestBackend;
use ratatui::buffer::Buffer;
use ratatui::layout::Rect;
use ratatui::style::{Color, Modifier};
use ratatui::widgets::StatefulWidget;
use ratatui::Terminal;
use unicode_width::UnicodeWidthStr;

const LONG_KO: &str = "가나다라마바사아자차카타파하 한국어 문서 줄바꿈 검사";

fn text(s: &str) -> InlineSegment {
    InlineSegment::Text {
        text: s.to_string(),
        bold: false,
        italic: false,
        underline: false,
        strike: false,
        font: None,
        font_size_half_pt: None,
        color: None,
        highlight: None,
        vert_align: None,
        hyperlink: None,
        shading: None,
        caps: false,
        small_caps: false,
        char_style: None,
        underline_style: None,
        double_strike: None,
        letter_spacing_twips: None,
        east_asia_font: None,
    }
}

fn para_data(path: &str, segments: Vec<InlineSegment>) -> ParagraphData {
    ParagraphData {
        path: path.to_string(),
        para_id: None,
        style: None,
        heading_level: None,
        align: bitefoundry_docx::ParagraphAlign::Left,
        para_mark_style: None,
        before_lines: None,
        after_lines: None,
        contextual_spacing: None,
        snap_to_grid: None,
        spacing: None,
        indent: None,
        list: None,
        tabs: Vec::new(),
        borders: None,
        shading: None,
        page_break_before: false,
        keep_next: false,
        keep_lines: false,
        widow_control: true,
        has_revisions: false,
        text: String::new(),
        segments,
        bookmark_names: Vec::new(),
        comment_ids: Vec::new(),
    }
}

fn para(path: &str, s: &str) -> BodyBlock {
    BodyBlock::Paragraph(para_data(path, vec![text(s)]))
}

fn commented(path: &str, s: &str, ids: &[&str]) -> BodyBlock {
    let mut p = para_data(path, vec![text(s)]);
    p.comment_ids = ids.iter().map(ToString::to_string).collect();
    BodyBlock::Paragraph(p)
}

fn heading(path: &str, level: u8, s: &str) -> BodyBlock {
    let mut p = para_data(path, vec![text(s)]);
    p.heading_level = Some(level);
    p.style = Some(format!("Heading{level}"));
    BodyBlock::Paragraph(p)
}

fn table(path: &str, rows: Vec<Vec<Vec<BodyBlock>>>) -> BodyBlock {
    BodyBlock::Table(TableData {
        path: path.to_string(),
        rows: rows
            .into_iter()
            .enumerate()
            .map(|(r, cells)| TableRowData {
                cells: cells
                    .into_iter()
                    .enumerate()
                    .map(|(c, blocks)| TableCellData {
                        path: format!("{path}/tr[{}]/tc[{}]", r + 1, c + 1),
                        blocks,
                        grid_span: 1,
                        v_merge: None,
                        shading: None,
                        v_align: None,
                        borders: None,
                        resolved_style: None,
                    })
                    .collect(),
                grid_before: 0,
                tbl_header: false,
                cant_split: false,
                deleted: false,
            })
            .collect(),
        grid_cols_dxa: Vec::new(),
        width: None,
        style: None,
        borders: None,
    })
}

fn draw(
    blocks: &[BodyBlock],
    theme: &ThemeTokens,
    state: &mut DocViewState,
    w: u16,
    h: u16,
) -> Buffer {
    let mut terminal = Terminal::new(TestBackend::new(w, h)).unwrap();
    terminal
        .draw(|f| f.render_stateful_widget(DocViewer::new(blocks, theme), f.area(), state))
        .unwrap();
    terminal.backend().buffer().clone()
}

/// Row `y` from column `x` as the terminal shows it: a wide glyph covers the next cell.
fn line_from(buf: &Buffer, mut x: u16, y: u16) -> String {
    let mut out = String::new();
    while x < buf.area.width {
        let sym = buf[(x, y)].symbol();
        out.push_str(sym);
        x += sym.width().max(1) as u16;
    }
    out
}

fn line(buf: &Buffer, y: u16) -> String {
    line_from(buf, 0, y)
}

/// Screen column where `needle` starts on row `y`.
fn find(buf: &Buffer, y: u16, needle: &str) -> u16 {
    let mut x = 0;
    while x < buf.area.width {
        if line_from(buf, x, y).starts_with(needle) {
            return x;
        }
        x += buf[(x, y)].symbol().width().max(1) as u16;
    }
    panic!("{needle:?} not on row {y}: {:?}", line(buf, y));
}

fn line_of(state: &DocViewState, path: &str) -> Option<usize> {
    state
        .block_lines
        .iter()
        .find(|(p, _)| p == path)
        .map(|(_, l)| *l)
}

#[test]
fn korean_text_wraps_by_display_width_without_splitting_glyphs() {
    let theme = bitefoundry_theme::midnight_dark();
    let blocks = [para("/body/p[1]", LONG_KO)];
    let mut state = DocViewState::new();

    let buf = draw(&blocks, &theme, &mut state, 20, 6);
    assert_eq!(line(&buf, 0), "가나다라마바사아자차");
    assert_eq!(line(&buf, 1), "카타파하 한국어 문서");
    assert_eq!(line(&buf, 2).trim_end(), "줄바꿈 검사");
    assert_eq!(state.total_lines, 3);
    for y in 0..6 {
        assert_eq!(line(&buf, y).width(), 20, "row {y} overflows");
    }

    // An odd width leaves one cell empty rather than splitting a double-width glyph.
    let buf = draw(&blocks, &theme, &mut state, 21, 6);
    assert_eq!(line(&buf, 0), "가나다라마바사아자차 ");

    // Latin text breaks after the last space that fits.
    let latin = [para("/body/p[1]", "Hello wonderful world")];
    let buf = draw(&latin, &theme, &mut state, 12, 4);
    assert_eq!(line(&buf, 0).trim_end(), "Hello");
    assert_eq!(line(&buf, 1).trim_end(), "wonderful");
    assert_eq!(line(&buf, 2).trim_end(), "world");
}

#[test]
fn tables_and_nested_tables_render_with_box_borders_and_paths() {
    let theme = bitefoundry_theme::midnight_dark();
    let t = "/body/tbl[1]";
    let nested = table(
        "/body/tbl[1]/tr[2]/tc[2]/tbl[1]",
        vec![vec![
            vec![para(
                "/body/tbl[1]/tr[2]/tc[2]/tbl[1]/tr[1]/tc[1]/p[1]",
                "A",
            )],
            vec![para(
                "/body/tbl[1]/tr[2]/tc[2]/tbl[1]/tr[1]/tc[2]/p[1]",
                "B",
            )],
        ]],
    );
    let blocks = [table(
        t,
        vec![
            vec![
                vec![commented("/body/tbl[1]/tr[1]/tc[1]/p[1]", "항목", &["7"])],
                vec![para("/body/tbl[1]/tr[1]/tc[2]/p[1]", "내용")],
            ],
            vec![
                vec![para("/body/tbl[1]/tr[2]/tc[1]/p[1]", "중첩")],
                vec![para("/body/tbl[1]/tr[2]/tc[2]/p[1]", "외부"), nested],
            ],
        ],
    )];
    let mut state = DocViewState::new();
    let buf = draw(&blocks, &theme, &mut state, 30, 10);

    let expected = [
        "┌──────────────┬─────────────┐",
        "│항목 [#7]     │내용         │",
        "├──────────────┼─────────────┤",
        "│중첩          │외부         │",
        "│              │┌─────┬─────┐│",
        "│              ││A    │B    ││",
        "│              │└─────┴─────┘│",
        "└──────────────┴─────────────┘",
    ];
    for (y, want) in expected.iter().enumerate() {
        assert_eq!(line(&buf, y as u16), *want, "row {y}");
    }
    assert_eq!(state.total_lines, 8);
    assert_eq!(buf[(0, 0)].fg, theme.divider);

    assert_eq!(line_of(&state, t), Some(0));
    assert_eq!(line_of(&state, "/body/tbl[1]/tr[1]/tc[2]/p[1]"), Some(1));
    assert_eq!(line_of(&state, "/body/tbl[1]/tr[2]/tc[1]"), Some(3));
    assert_eq!(line_of(&state, "/body/tbl[1]/tr[2]/tc[2]/tbl[1]"), Some(4));
    assert_eq!(
        line_of(&state, "/body/tbl[1]/tr[2]/tc[2]/tbl[1]/tr[1]/tc[2]/p[1]"),
        Some(5)
    );

    let path = |p: &str| Some(DocHit::BlockPath(p.to_string()));
    assert_eq!(state.hit_test(0, 0).cloned(), path(t));
    assert_eq!(
        state.hit_test(1, 1).cloned(),
        path("/body/tbl[1]/tr[1]/tc[1]/p[1]")
    );
    assert_eq!(
        state.hit_test(6, 1).cloned(),
        Some(DocHit::Comment("7".into()))
    );
    assert_eq!(
        state.hit_test(5, 4).cloned(),
        path("/body/tbl[1]/tr[2]/tc[1]")
    );
    assert_eq!(
        state.hit_test(23, 5).cloned(),
        path("/body/tbl[1]/tr[2]/tc[2]/tbl[1]/tr[1]/tc[2]/p[1]")
    );
    assert_eq!(
        state.hit_test(16, 4).cloned(),
        path("/body/tbl[1]/tr[2]/tc[2]/tbl[1]")
    );

    // Jumping to the nested table lands on its top border.
    assert!(state.jump_to_path("/body/tbl[1]/tr[2]/tc[2]/tbl[1]"));
    let buf = draw(&blocks, &theme, &mut state, 30, 4);
    assert_eq!(state.scroll, 4);
    assert_eq!(line(&buf, 0), expected[4]);

    // Narrow viewports clip instead of panicking.
    for (w, h) in [(8, 6), (4, 3), (1, 2)] {
        let mut state = DocViewState::new();
        let buf = draw(&blocks, &theme, &mut state, w, h);
        assert_eq!(buf[(0, 0)].symbol(), "┌", "{w}x{h}");
    }
}

#[test]
fn redlines_show_author_markers_in_color_and_no_color() {
    let blocks = [BodyBlock::Paragraph(para_data(
        "/body/p[1]",
        vec![
            InlineSegment::Text {
                text: "계약금 ".into(),
                bold: true,
                italic: false,
                underline: false,
                strike: false,
                font: None,
                font_size_half_pt: None,
                color: None,
                highlight: None,
                vert_align: None,
                hyperlink: None,
                shading: None,
                caps: false,
                small_caps: false,
                char_style: None,
                underline_style: None,
                double_strike: None,
                letter_spacing_twips: None,
                east_asia_font: None,
            },
            InlineSegment::Inserted {
                font: None,
                east_asia_font: None,
                font_size_half_pt: None,
                bold: false,
                italic: false,
                id: "1".into(),
                author: Some("홍길동".into()),
                date: None,
                text: "100만원".into(),
            },
            InlineSegment::Deleted {
                id: "2".into(),
                author: Some("Kim".into()),
                date: None,
                text: "50만원".into(),
            },
            InlineSegment::Deleted {
                id: "3".into(),
                author: None,
                date: None,
                text: "x".into(),
            },
            InlineSegment::Tab,
            InlineSegment::Text {
                text: "끝".into(),
                bold: false,
                italic: true,
                underline: false,
                strike: true,
                font: None,
                font_size_half_pt: None,
                color: None,
                highlight: None,
                vert_align: None,
                hyperlink: None,
                shading: None,
                caps: false,
                small_caps: false,
                char_style: None,
                underline_style: None,
                double_strike: None,
                letter_spacing_twips: None,
                east_asia_font: None,
            },
            InlineSegment::LineBreak,
            text("다음 줄"),
        ],
    ))];

    for theme in [
        bitefoundry_theme::midnight_dark(),
        bitefoundry_theme::no_color(),
    ] {
        let mut state = DocViewState::new();
        let buf = draw(&blocks, &theme, &mut state, 60, 3);
        assert_eq!(
            line(&buf, 0).trim_end(),
            "계약금 [+홍길동: 100만원][-Kim: 50만원][-x]    끝"
        );
        assert_eq!(line(&buf, 1).trim_end(), "다음 줄");

        assert!(buf[(0, 0)].modifier.contains(Modifier::BOLD));
        let ins = find(&buf, 0, "[+홍길동");
        let del = find(&buf, 0, "[-Kim");
        let end = find(&buf, 0, "끝");
        assert!(buf[(ins, 0)].modifier.contains(Modifier::UNDERLINED));
        assert!(buf[(del, 0)].modifier.contains(Modifier::CROSSED_OUT));
        assert!(buf[(end, 0)]
            .modifier
            .contains(Modifier::ITALIC | Modifier::CROSSED_OUT));
        if theme.no_color {
            assert_eq!(buf[(ins, 0)].fg, Color::Reset);
            assert_eq!(buf[(del, 0)].fg, Color::Reset);
        } else {
            assert_eq!(buf[(ins, 0)].fg, theme.success);
            assert_eq!(buf[(del, 0)].fg, theme.error);
        }
    }
}

#[test]
fn comment_badges_are_hit_targets_only_while_visible() {
    let theme = bitefoundry_theme::midnight_dark();
    let blocks = [
        commented("/body/p[1]", "본문 조항", &["30"]),
        para("/body/p[2]", "둘째 문단"),
        para("/body/p[3]", "셋째"),
    ];
    let comments = [CommentItem {
        id: "30".into(),
        author: Some("홍길동".into()),
        date: None,
        initials: None,
        text: "검토 필요".into(),
        anchor_path: Some("/body/p[1]".into()),
        parent_id: None,
        resolved: false,
        quoted_text: None,
        start_char: None,
        end_path: None,
        end_char: None,
        para_id: None,
        durable_id: None,
    }];
    let mut state = DocViewState::new();
    let mut terminal = Terminal::new(TestBackend::new(40, 5)).unwrap();
    terminal
        .draw(|f| {
            let viewer = DocViewer::new(&blocks, &theme).comments(&comments);
            f.render_stateful_widget(viewer, f.area(), &mut state);
        })
        .unwrap();
    let buf = terminal.backend().buffer().clone();

    assert_eq!(line(&buf, 0).trim_end(), "본문 조항 [#30]");
    assert_eq!(find(&buf, 0, "[#30]"), 10);
    assert_eq!(buf[(10, 0)].fg, theme.tag_fg);

    let comment = Some(&DocHit::Comment("30".into()));
    let p1 = DocHit::BlockPath("/body/p[1]".into());
    let p2 = DocHit::BlockPath("/body/p[2]".into());
    assert_eq!(state.hit_test(10, 0), comment);
    assert_eq!(state.hit_test(14, 0), comment);
    assert_eq!(state.hit_test(15, 0), Some(&p1));
    assert_eq!(state.hit_test(0, 0), Some(&p1));
    assert_eq!(state.hit_test(0, 1), None);
    assert_eq!(state.hit_test(39, 2), Some(&p2));
    assert_eq!(state.hit_test(40, 2), None);

    // Scrolled out of view: the badge no longer answers hit tests.
    state.scroll = 2;
    draw(&blocks, &theme, &mut state, 40, 2);
    assert_eq!(state.hit_test(10, 0), Some(&p2));
    assert_eq!(state.hit_test(0, 1), None);

    // A badge that wraps onto its own line keeps its hit region.
    let narrow = [commented("/body/p[1]", "가나다라마", &["30"])];
    let mut state = DocViewState::new();
    let buf = draw(&narrow, &theme, &mut state, 12, 3);
    assert_eq!(line(&buf, 1).trim_end(), "[#30]");
    assert_eq!(state.hit_test(0, 1), comment);
    assert_eq!(state.hit_test(5, 1), Some(&p1));
}

#[test]
fn search_highlights_case_insensitively_and_jumps_between_matches() {
    let theme = bitefoundry_theme::midnight_dark();
    let blocks = [
        para("/body/p[1]", "Alpha contract"),
        para("/body/p[2]", "nothing here"),
        para("/body/p[3]", "ALPHA again alpha"),
    ];
    let mut state = DocViewState::new();
    state.set_search_query("alpha");
    let buf = draw(&blocks, &theme, &mut state, 40, 3);

    assert_eq!(state.search_match_lines, vec![0, 4]);
    assert_eq!(state.total_lines, 5);
    let reversed = |b: &Buffer, x: u16, y: u16| b[(x, y)].modifier.contains(Modifier::REVERSED);
    assert!(reversed(&buf, 0, 0) && reversed(&buf, 4, 0));
    assert!(!reversed(&buf, 5, 0));
    assert_eq!(buf[(0, 0)].fg, theme.accent);

    // The first jump takes the occurrence already on screen; the next one scrolls to the last
    // full page, where both alphas of the last line are highlighted.
    assert!(state.jump_to_next_match());
    assert_eq!((state.active_match, state.scroll), (Some(0), 0));
    assert!(state.jump_to_next_match());
    assert_eq!((state.active_match, state.scroll), (Some(1), 2));
    let buf = draw(&blocks, &theme, &mut state, 40, 3);
    assert_eq!(state.scroll, 2);
    assert_eq!(line(&buf, 2).trim_end(), "ALPHA again alpha");
    assert!(reversed(&buf, 0, 2) && reversed(&buf, 12, 2));
    assert!(!reversed(&buf, 6, 2));

    // At the end of the document `n` wraps to the first match instead of sticking.
    assert!(state.jump_to_next_match());
    assert_eq!((state.active_match, state.scroll), (Some(2), 2));
    assert!(state.jump_to_next_match());
    assert_eq!((state.active_match, state.scroll), (Some(0), 0));
    assert!(state.jump_to_prev_match());
    assert_eq!((state.active_match, state.scroll), (Some(2), 2));

    // No match, no jump.
    state.set_search_query("없음");
    draw(&blocks, &theme, &mut state, 40, 3);
    assert!(state.search_match_lines.is_empty());
    assert!(!state.jump_to_next_match() && !state.jump_to_prev_match());
}

#[test]
fn heading_lines_follow_wrapping_and_jumps_land_on_them() {
    let theme = bitefoundry_theme::midnight_dark();
    let blocks = [
        heading("/body/p[1]", 1, "개요"),
        para("/body/p[2]", LONG_KO),
        heading("/body/p[3]", 2, "세부 조건"),
        para("/body/p[4]", "끝1"),
        para("/body/p[5]", "끝2"),
        para("/body/p[6]", "끝3"),
    ];
    let mut state = DocViewState::new();

    draw(&blocks, &theme, &mut state, 80, 4);
    assert_eq!(
        state.heading_lines,
        vec![("/body/p[1]".to_string(), 0), ("/body/p[3]".to_string(), 4)]
    );

    // At 20 columns the long paragraph wraps to 3 lines and pushes Heading 2 down by 2.
    let buf = draw(&blocks, &theme, &mut state, 20, 4);
    assert_eq!(
        state.heading_lines,
        vec![("/body/p[1]".to_string(), 0), ("/body/p[3]".to_string(), 6)]
    );
    assert_eq!(line(&buf, 0).trim_end(), "# 개요");
    assert_eq!(buf[(2, 0)].fg, theme.accent);
    assert!(buf[(2, 0)].modifier.contains(Modifier::BOLD));
    assert_eq!(line_of(&state, "/body/p[2]"), Some(2));

    assert!(state.jump_to_heading(1));
    let buf = draw(&blocks, &theme, &mut state, 20, 4);
    assert_eq!(state.scroll, 6);
    assert_eq!(line(&buf, 0).trim_end(), "## 세부 조건");
    assert!(buf[(3, 0)].modifier.contains(Modifier::BOLD));

    assert!(state.jump_to_path("/body/p[2]"));
    let buf = draw(&blocks, &theme, &mut state, 20, 4);
    assert_eq!(line(&buf, 0), "가나다라마바사아자차");

    assert!(!state.jump_to_heading(2));
    assert!(!state.jump_to_path("/body/p[99]"));
}

#[test]
fn degenerate_viewports_render_without_panicking() {
    let theme = bitefoundry_theme::midnight_dark();
    let blocks = [
        heading("/body/p[1]", 1, "제목"),
        commented("/body/p[2]", LONG_KO, &["1"]),
        table(
            "/body/tbl[1]",
            vec![vec![
                vec![para("/body/tbl[1]/tr[1]/tc[1]/p[1]", "셀")],
                vec![table(
                    "/body/tbl[1]/tr[1]/tc[2]/tbl[1]",
                    vec![vec![vec![para(
                        "/body/tbl[1]/tr[1]/tc[2]/tbl[1]/tr[1]/tc[1]/p[1]",
                        "중첩",
                    )]]],
                )],
            ]],
        ),
    ];
    let mut state = DocViewState::new();
    draw(&blocks, &theme, &mut state, 40, 10);
    assert!(state.hit_test(0, 0).is_some());

    for area in [
        Rect::new(0, 0, 0, 0),
        Rect::new(0, 0, 0, 5),
        Rect::new(0, 0, 5, 0),
    ] {
        let mut buf = Buffer::empty(area);
        DocViewer::new(&blocks, &theme).render(area, &mut buf, &mut state);
        assert_eq!(state.last_viewport_height, usize::from(area.height));
        assert_eq!(state.hit_test(0, 0), None);
    }

    for (w, h) in [(4, 3), (1, 3), (2, 1)] {
        let mut state = DocViewState::new();
        state.scroll = 1_000;
        let buf = draw(&blocks, &theme, &mut state, w, h);
        assert_eq!(state.last_viewport_height, usize::from(h));
        assert!(state.scroll <= state.total_lines.saturating_sub(usize::from(h)));
        for y in 0..h {
            assert_eq!(line(&buf, y).width(), usize::from(w), "{w}x{h} row {y}");
        }
        state.page_down();
        state.page_up();
    }
}

// ---- v0.10.0: merged tables, revision modes, comment threads, search cursor, notes ----

fn render(viewer: DocViewer, state: &mut DocViewState, w: u16, h: u16) -> Buffer {
    let mut terminal = Terminal::new(TestBackend::new(w, h)).unwrap();
    terminal
        .draw(|f| f.render_stateful_widget(viewer, f.area(), state))
        .unwrap();
    terminal.backend().buffer().clone()
}

/// Every row of the screen, without trailing blanks.
fn screen(buf: &Buffer) -> Vec<String> {
    (0..buf.area.height)
        .map(|y| line(buf, y).trim_end().to_string())
        .collect()
}

fn rows_mut(block: &mut BodyBlock) -> &mut TableData {
    match block {
        BodyBlock::Table(t) => t,
        BodyBlock::Paragraph(_) => panic!("not a table"),
    }
}

fn comment(id: &str, parent: Option<&str>, resolved: bool) -> CommentItem {
    CommentItem {
        id: id.into(),
        author: None,
        date: None,
        initials: None,
        text: String::new(),
        anchor_path: Some("/body/p[1]".into()),
        parent_id: parent.map(Into::into),
        resolved,
        quoted_text: None,
        start_char: None,
        end_path: None,
        end_char: None,
        para_id: None,
        durable_id: None,
    }
}

/// A header row whose first cell spans two columns, over two rows whose first cells are merged.
fn merged_table() -> BodyBlock {
    let p =
        |r: usize, c: usize, s: &str| vec![para(&format!("/body/tbl[1]/tr[{r}]/tc[{c}]/p[1]"), s)];
    let mut block = table(
        "/body/tbl[1]",
        vec![
            vec![p(1, 1, "A"), p(1, 2, "B")],
            vec![p(2, 1, "one two three"), p(2, 2, "D"), p(2, 3, "E")],
            vec![vec![], p(3, 2, "F"), p(3, 3, "G")],
        ],
    );
    let t = rows_mut(&mut block);
    t.rows[0].tbl_header = true;
    t.rows[0].cells[0].grid_span = 2;
    t.rows[1].cells[0].v_merge = Some(VMerge::Restart);
    t.rows[2].cells[0].v_merge = Some(VMerge::Continue);
    block
}

#[test]
fn merged_cells_are_one_box_and_header_rows_get_a_double_rule() {
    let theme = bitefoundry_theme::midnight_dark();
    let mut blocks = [merged_table()];
    let mut state = DocViewState::new();

    // No grid widths: three even columns. The merged cell's text runs through the rule it spans.
    let even = [
        "┌─────────────┬──────┐",
        "│A            │B     │",
        "╞══════╤══════╪══════╡",
        "│one   │D     │E     │",
        "│two   ├──────┼──────┤",
        "│three │F     │G     │",
        "└──────┴──────┴──────┘",
    ];
    let buf = draw(&blocks, &theme, &mut state, 22, 7);
    assert_eq!(screen(&buf), even);
    assert_eq!(state.total_lines, 7);
    assert!(buf[(1, 1)].modifier.contains(Modifier::BOLD));
    assert!(!buf[(8, 3)].modifier.contains(Modifier::BOLD));
    assert_eq!(buf[(0, 2)].fg, theme.divider);

    // The spanning cell answers across both of its columns, the merged one down all its lines.
    let path = |p: &str| Some(DocHit::BlockPath(p.to_string()));
    assert_eq!(
        state.hit_test(10, 1).cloned(),
        path("/body/tbl[1]/tr[1]/tc[1]/p[1]")
    );
    assert_eq!(
        state.hit_test(3, 4).cloned(),
        path("/body/tbl[1]/tr[2]/tc[1]/p[1]")
    );
    assert_eq!(
        state.hit_test(3, 5).cloned(),
        path("/body/tbl[1]/tr[2]/tc[1]/p[1]")
    );
    assert_eq!(state.hit_test(10, 4).cloned(), path("/body/tbl[1]"));
    assert_eq!(line_of(&state, "/body/tbl[1]/tr[2]/tc[1]"), Some(3));
    assert_eq!(line_of(&state, "/body/tbl[1]/tr[3]/tc[2]/p[1]"), Some(5));
    assert_eq!(line_of(&state, "/body/tbl[1]/tr[3]/tc[1]"), None);

    // A grid that sums to zero falls back to even columns too.
    rows_mut(&mut blocks[0]).grid_cols_dxa = vec![0, 0, 0];
    assert_eq!(screen(&draw(&blocks, &theme, &mut state, 22, 7)), even);

    // Grid widths 1:2:3 share the 18 inner columns as 3, 6 and 9; text too long for the merged
    // cell's rows stretches the last of them.
    rows_mut(&mut blocks[0]).grid_cols_dxa = vec![1000, 2000, 3000];
    let buf = draw(&blocks, &theme, &mut state, 22, 8);
    let proportional = [
        "┌──────────┬─────────┐",
        "│A         │B        │",
        "╞═══╤══════╪═════════╡",
        "│one│D     │E        │",
        "│two├──────┼─────────┤",
        "│thr│F     │G        │",
        "│ee │      │         │",
        "└───┴──────┴─────────┘",
    ];
    assert_eq!(screen(&buf), proportional);

    // Columns the grid gives almost nothing still get one character each.
    rows_mut(&mut blocks[0]).grid_cols_dxa = vec![1, 1, 1000];
    let buf = draw(&blocks, &theme, &mut state, 22, 12);
    assert_eq!(line(&buf, 0), "┌───┬────────────────┐");
    assert_eq!(line(&buf, 3), "│o│D│E               │");

    // Narrow viewports clip instead of panicking.
    for (w, h) in [(8, 6), (4, 3), (1, 2)] {
        let mut state = DocViewState::new();
        let buf = draw(&blocks, &theme, &mut state, w, h);
        assert_eq!(buf[(0, 0)].symbol(), "┌", "{w}x{h}");
    }
}

#[test]
fn a_row_that_starts_after_skipped_grid_columns_leaves_them_open() {
    let theme = bitefoundry_theme::midnight_dark();
    let p =
        |r: usize, c: usize, s: &str| vec![para(&format!("/body/tbl[1]/tr[{r}]/tc[{c}]/p[1]"), s)];
    let mut blocks = [table(
        "/body/tbl[1]",
        vec![
            vec![p(1, 1, "X"), p(1, 2, "Y"), p(1, 3, "Z")],
            vec![p(2, 1, "P"), p(2, 2, "Q")],
        ],
    )];
    rows_mut(&mut blocks[0]).rows[1].grid_before = 1;
    let mut state = DocViewState::new();
    let want = [
        "┌───┬───┬───┐",
        "│X  │Y  │Z  │",
        "└───┼───┼───┤",
        "    │P  │Q  │",
        "    └───┴───┘",
    ];
    assert_eq!(screen(&draw(&blocks, &theme, &mut state, 13, 5)), want);
    rows_mut(&mut blocks[0]).grid_cols_dxa = vec![500, 500, 500];
    assert_eq!(screen(&draw(&blocks, &theme, &mut state, 13, 5)), want);
    assert_eq!(state.hit_test(2, 3), None);
    let q = DocHit::BlockPath("/body/tbl[1]/tr[2]/tc[2]/p[1]".into());
    assert_eq!(state.hit_test(9, 3), Some(&q));
}

#[test]
fn revision_modes_show_markup_the_final_text_or_the_original_text() {
    let theme = bitefoundry_theme::midnight_dark();
    let p = |r: usize, s: &str| vec![para(&format!("/body/tbl[1]/tr[{r}]/tc[1]/p[1]"), s)];
    let mut deleted = table("/body/tbl[1]", vec![vec![p(1, "keep")], vec![p(2, "gone")]]);
    rows_mut(&mut deleted).rows[1].deleted = true;
    let blocks = [
        BodyBlock::Paragraph(para_data(
            "/body/p[1]",
            vec![
                text("가 "),
                InlineSegment::Inserted {
                    font: None,
                    east_asia_font: None,
                    font_size_half_pt: None,
                    bold: false,
                    italic: false,
                    id: "1".into(),
                    author: Some("A".into()),
                    date: None,
                    text: "new".into(),
                },
                InlineSegment::Deleted {
                    id: "2".into(),
                    author: Some("B".into()),
                    date: None,
                    text: "old".into(),
                },
            ],
        )),
        deleted,
    ];
    let view = |mode| {
        let mut state = DocViewState::new();
        let viewer = DocViewer::new(&blocks, &theme).revision_mode(mode);
        let buf = render(viewer, &mut state, 24, 8);
        (buf, state)
    };
    let para = Some(DocHit::BlockPath("/body/p[1]".into()));
    let gone = Some(DocHit::BlockPath("/body/tbl[1]/tr[2]/tc[1]/p[1]".into()));
    let struck = |b: &Buffer, x, y| b[(x, y)].modifier.contains(Modifier::CROSSED_OUT);
    let rule = "─".repeat(22);
    let (top, mid, bottom) = (
        format!("┌{rule}┐"),
        format!("├{rule}┤"),
        format!("└{rule}┘"),
    );
    let (keep, gone_row) = (format!("│{:<22}│", "keep"), format!("│{:<22}│", "gone"));

    // AllMarkup is the default: redlines and the deleted row answer as their revisions.
    let (buf, state) = view(RevisionViewMode::default());
    let markup = [
        "가 [+A: new][-B: old]",
        "",
        &top,
        &keep,
        &mid,
        &gone_row,
        &bottom,
        "",
    ];
    assert_eq!(screen(&buf), markup);
    assert_eq!(state.hit_test(3, 0), Some(&DocHit::Revision("1".into())));
    assert_eq!(state.hit_test(12, 0), Some(&DocHit::Revision("2".into())));
    assert_eq!(state.hit_test(0, 0).cloned(), para);
    assert_eq!(state.hit_test(21, 0).cloned(), para);
    assert!(struck(&buf, 1, 5) && !struck(&buf, 1, 3));
    assert_eq!(buf[(1, 5)].fg, theme.error);
    let row = DocHit::Revision("/body/tbl[1]/tr[2]".into());
    assert_eq!(state.hit_test(1, 5), Some(&row));
    let table = DocHit::BlockPath("/body/tbl[1]".into());
    assert_eq!(state.hit_test(1, 4), Some(&table));

    // Final: insertions are plain text, deletions and deleted rows are gone.
    let (buf, state) = view(RevisionViewMode::Final);
    assert_eq!(screen(&buf)[..5], ["가 new", "", &top, &keep, &bottom]);
    assert_eq!(state.total_lines, 5);
    assert!(!buf[(3, 0)].modifier.contains(Modifier::UNDERLINED));
    assert_eq!(state.hit_test(3, 0).cloned(), para);
    assert_eq!(line_of(&state, "/body/tbl[1]/tr[2]/tc[1]"), None);

    // Original: deletions are plain text again and insertions are gone.
    let (buf, state) = view(RevisionViewMode::Original);
    assert_eq!(screen(&buf)[0], "가 old");
    assert_eq!(screen(&buf)[5], gone_row);
    assert!(!struck(&buf, 3, 0) && !struck(&buf, 1, 5));
    assert_eq!(state.hit_test(3, 0).cloned(), para);
    assert_eq!(state.hit_test(1, 5).cloned(), gone);
}

#[test]
fn final_view_closes_a_merged_cell_over_a_deleted_row() {
    let theme = bitefoundry_theme::midnight_dark();
    let mut blocks = [merged_table()];
    rows_mut(&mut blocks[0]).rows[1].deleted = true;
    let mut state = DocViewState::new();
    let viewer = DocViewer::new(&blocks, &theme).revision_mode(RevisionViewMode::Final);
    let buf = render(viewer, &mut state, 22, 7);
    assert_eq!(
        screen(&buf),
        [
            "┌─────────────┬──────┐",
            "│A            │B     │",
            "╞══════╤══════╪══════╡",
            "│one   │F     │G     │",
            "│two   │      │      │",
            "│three │      │      │",
            "└──────┴──────┴──────┘",
        ]
    );
}

#[test]
fn comment_badges_show_resolved_threads_and_reply_counts() {
    let theme = bitefoundry_theme::midnight_dark();
    let blocks = [commented("/body/p[1]", "본문", &["1", "2", "5", "9"])];
    let comments = [
        comment("1", None, true),
        comment("2", None, false),
        comment("3", Some("2"), false),
        comment("4", Some("2"), false),
        comment("5", None, false),
    ];
    let mut state = DocViewState::new();
    let viewer = DocViewer::new(&blocks, &theme).comments(&comments);
    let buf = render(viewer, &mut state, 40, 2);
    // "9" has no comment behind it and keeps the plain badge.
    assert_eq!(screen(&buf)[0], "본문 [✓#1] [#2 (+2)] [#5] [#9]");
    for (needle, id) in [("[✓#1]", "1"), ("[#2 (+2)]", "2"), ("[#5]", "5")] {
        let x = find(&buf, 0, needle);
        let hit = DocHit::Comment(id.into());
        assert_eq!(state.hit_test(x, 0), Some(&hit));
        assert_eq!(state.hit_test(x + needle.width() as u16 - 1, 0), Some(&hit));
        assert_eq!(buf[(x, 0)].fg, theme.tag_fg);
    }
}

#[test]
fn a_search_match_survives_wrapping_and_the_cursor_steps_through_every_match() {
    let theme = bitefoundry_theme::midnight_dark();
    let reversed = |b: &Buffer, x: u16, y: u16| b[(x, y)].modifier.contains(Modifier::REVERSED);
    let active = |b: &Buffer, x: u16, y: u16| b[(x, y)].modifier.contains(Modifier::BOLD);

    // One match across a wrap point: the space it broke at is gone, the match is not.
    let wrapped = [para("/body/p[1]", "Hello wonderful world again")];
    let mut state = DocViewState::new();
    state.set_search_query("Wonderful World");
    let buf = draw(&wrapped, &theme, &mut state, 9, 4);
    assert_eq!(screen(&buf), ["Hello", "wonderful", "world", "again"]);
    assert_eq!((state.total_matches, state.active_match), (1, None));
    assert_eq!(state.search_match_lines, vec![1, 2]);
    assert!((0..9).all(|x| reversed(&buf, x, 1)));
    assert!((0..5).all(|x| reversed(&buf, x, 2)) && !reversed(&buf, 5, 2));
    assert!(!reversed(&buf, 0, 0));

    // Three matches, two of them on the last line of a document that ends on a full page.
    let blocks = [
        para("/body/p[1]", "alpha one"),
        para("/body/p[2]", "x"),
        para("/body/p[3]", "y"),
        para("/body/p[4]", "ALPHA beta alpha"),
    ];
    let mut state = DocViewState::new();
    state.set_search_query("alpha");
    draw(&blocks, &theme, &mut state, 40, 3);
    assert_eq!((state.total_matches, state.active_match), (3, None));
    assert_eq!(state.search_match_lines, vec![0, 6]);

    assert!(state.jump_to_next_match());
    assert_eq!((state.active_match, state.scroll), (Some(0), 0));
    let buf = draw(&blocks, &theme, &mut state, 40, 3);
    assert!(active(&buf, 0, 0) && active(&buf, 4, 0) && !active(&buf, 5, 0));
    assert_eq!(buf[(0, 0)].fg, theme.warning);

    // The second match is on the last page: the view scrolls there and stays for the third.
    assert!(state.jump_to_next_match());
    assert_eq!((state.active_match, state.scroll), (Some(1), 4));
    let buf = draw(&blocks, &theme, &mut state, 40, 3);
    assert_eq!(state.scroll, 4);
    assert_eq!(line(&buf, 2).trim_end(), "ALPHA beta alpha");
    assert!(active(&buf, 0, 2) && reversed(&buf, 11, 2) && !active(&buf, 11, 2));
    assert_eq!(buf[(11, 2)].fg, theme.accent);

    assert!(state.jump_to_next_match());
    assert_eq!((state.active_match, state.scroll), (Some(2), 4));
    let buf = draw(&blocks, &theme, &mut state, 40, 3);
    assert!(!active(&buf, 0, 2) && active(&buf, 11, 2) && active(&buf, 15, 2));

    // Past the last match the cursor wraps to the first, and back again.
    assert!(state.jump_to_next_match());
    assert_eq!((state.active_match, state.scroll), (Some(0), 0));
    assert!(state.jump_to_prev_match());
    assert_eq!((state.active_match, state.scroll), (Some(2), 4));
    assert!(state.jump_to_prev_match());
    assert_eq!((state.active_match, state.scroll), (Some(1), 4));

    // A narrower window moves the match; the next render follows it.
    state.scroll = 0;
    assert!(state.jump_to_prev_match());
    let buf = draw(&blocks, &theme, &mut state, 6, 3);
    assert_eq!(state.active_match, Some(0));
    assert!(active(&buf, 0, 0));
    assert!(state.jump_to_prev_match());
    let buf = draw(&blocks, &theme, &mut state, 6, 3);
    assert_eq!(screen(&buf), ["ALPHA", "beta", "alpha"]);
    assert!(active(&buf, 0, 2) && !active(&buf, 0, 0));

    // A new query starts without a cursor.
    state.set_search_query("beta");
    draw(&blocks, &theme, &mut state, 40, 3);
    assert_eq!((state.total_matches, state.active_match), (1, None));
}

#[test]
fn notes_are_listed_after_the_body_and_marks_links_and_notes_are_hit_targets() {
    let theme = bitefoundry_theme::midnight_dark();
    let mut link = text("link");
    if let InlineSegment::Text { hyperlink, .. } = &mut link {
        *hyperlink = Some("https://example.com".into());
    }
    let mark = InlineSegment::NoteRef {
        note_kind: NoteKind::Footnote,
        id: 2,
        display_mark: "1".into(),
    };
    let blocks = [BodyBlock::Paragraph(para_data(
        "/body/p[1]",
        vec![text("본문"), mark, text(" "), link],
    ))];
    let note = |kind, id, mark: &str, text: &str| NoteItem {
        kind,
        id,
        display_mark: mark.into(),
        text: text.into(),
        blocks: Vec::new(),
        anchor_path: Some("/body/p[1]".into()),
    };
    let notes = [
        note(NoteKind::Footnote, 2, "1", "각주 내용이 길어서 줄이 바뀐다"),
        note(NoteKind::Endnote, 3, "i", "미주"),
    ];
    let footnote = DocHit::Note {
        kind: NoteKind::Footnote,
        id: 2,
    };
    let endnote = DocHit::Note {
        kind: NoteKind::Endnote,
        id: 3,
    };
    let body = DocHit::BlockPath("/body/p[1]".into());

    let mut state = DocViewState::new();
    let buf = render(
        DocViewer::new(&blocks, &theme).notes(&notes),
        &mut state,
        24,
        7,
    );
    assert_eq!(
        screen(&buf),
        [
            "본문[fn1] link",
            "",
            "─── Notes ───",
            "[fn1] 각주 내용이 길어서",
            "줄이 바뀐다",
            "[eni] 미주",
            "",
        ]
    );
    assert_eq!(state.total_lines, 6);
    assert_eq!(state.hit_test(0, 0), Some(&body));
    assert_eq!(state.hit_test(4, 0), Some(&footnote));
    assert_eq!(state.hit_test(8, 0), Some(&footnote));
    assert_eq!(state.hit_test(9, 0), Some(&body));
    let url = DocHit::Hyperlink("https://example.com".into());
    assert_eq!(state.hit_test(10, 0), Some(&url));
    assert_eq!(state.hit_test(13, 0), Some(&url));
    assert!(buf[(10, 0)].modifier.contains(Modifier::UNDERLINED));
    assert_eq!(state.hit_test(0, 2), None);
    assert_eq!(state.hit_test(0, 3), Some(&footnote));
    assert_eq!(state.hit_test(23, 4), Some(&footnote));
    assert_eq!(state.hit_test(0, 5), Some(&endnote));

    // Notes are searched like the body.
    state.set_search_query("미주");
    render(
        DocViewer::new(&blocks, &theme).notes(&notes),
        &mut state,
        24,
        7,
    );
    assert_eq!(state.search_match_lines, vec![5]);

    // Without notes there is no appendix.
    let mut state = DocViewState::new();
    draw(&blocks, &theme, &mut state, 24, 7);
    assert_eq!(state.total_lines, 1);
}

#[test]
fn from_document_wires_the_documents_blocks_comments_charts_and_notes() {
    let theme = bitefoundry_theme::midnight_dark();
    let doc = DocxDocument::create_blank().unwrap();
    let viewer = DocViewer::from_document(&doc, &theme);
    assert_eq!(viewer.blocks, doc.blocks());
    assert_eq!(viewer.comments, doc.comments());
    assert_eq!(viewer.charts, doc.charts());
    assert_eq!(viewer.notes, doc.notes());
    assert_eq!(viewer.revision_mode, RevisionViewMode::AllMarkup);
    let mut state = DocViewState::new();
    render(viewer, &mut state, 20, 4);
    assert_eq!(state.total_lines, doc.blocks().len().max(1) * 2 - 1);
}

#[test]
fn the_active_match_names_its_line_and_the_block_it_is_in() {
    let theme = bitefoundry_theme::midnight_dark();
    let cell = "/body/tbl[1]/tr[1]/tc[2]/p[1]";
    let blocks = [
        para("/body/p[1]", "alpha one"),
        table(
            "/body/tbl[1]",
            vec![vec![
                vec![para("/body/tbl[1]/tr[1]/tc[1]/p[1]", "x")],
                vec![para(cell, "alpha cell")],
            ]],
        ),
        para("/body/p[2]", "two alpha"),
    ];
    let mut state = DocViewState::new();
    state.set_search_query("alpha");
    draw(&blocks, &theme, &mut state, 40, 20);
    assert_eq!(state.active_match_line(), None);
    assert_eq!(state.active_match_path(), None);

    assert!(state.jump_to_next_match());
    assert_eq!(state.active_match_path(), Some("/body/p[1]"));
    assert_eq!(state.active_match_line(), line_of(&state, "/body/p[1]"));
    // a match in a table cell names the cell's paragraph, not the table
    assert!(state.jump_to_next_match());
    assert_eq!(state.active_match_path(), Some(cell));
    let line = state.active_match_line().unwrap();
    assert_eq!(state.search_match_lines[1], line);
    assert!(line_of(&state, "/body/tbl[1]").is_some_and(|top| top < line));
    assert!(state.jump_to_next_match());
    assert_eq!(state.active_match_path(), Some("/body/p[2]"));
    assert_eq!(state.active_match_line(), line_of(&state, "/body/p[2]"));

    state.set_search_query("없음");
    draw(&blocks, &theme, &mut state, 40, 20);
    assert_eq!(
        (state.active_match_line(), state.active_match_path()),
        (None, None)
    );
}

#[test]
fn revealing_a_merged_cell_refills_the_whole_window_and_keeps_document_order() {
    let theme = bitefoundry_theme::midnight_dark();
    let mut table = merged_table();
    let rows = &mut rows_mut(&mut table).rows;
    rows[1].cells[0].blocks = vec![para("left", "A\nAAA\nA")];
    rows[1].cells[1].blocks = vec![heading("right", 1, "A")];
    rows[2].cells[1].blocks = vec![para("bottom", "AA")];
    let blocks = [para("before", "A"), table, para("after", "A")];
    let mut state = DocViewState::new();
    state.set_search_query("A");
    state.scroll = 4;
    state.reveal_selected();
    let viewer = DocViewer::new(&blocks, &theme).selected_path(Some("/body/tbl[1]/tr[2]/tc[1]"));
    let buf = render(viewer, &mut state, 22, 3);
    assert_eq!((state.scroll, state.total_lines), (5, 11));
    assert_eq!(
        screen(&buf),
        [
            "│A     │# A   │E     │",
            "│AAA   ├──────┼──────┤",
            "│A     │AA    │G     │",
        ]
    );
    assert_eq!(
        state.hit_test(8, 2),
        Some(&DocHit::BlockPath("bottom".into()))
    );
    assert_eq!(state.total_matches, 11);
    assert_eq!(state.search_match_lines, [0, 3, 5, 6, 7, 10]);
    assert_eq!(state.heading_lines, [("right".into(), 5)]);
    assert_eq!(line_of(&state, "bottom"), Some(7));

    state.active_match = Some(6);
    assert_eq!(state.active_match_path(), Some("left"));
    assert_eq!(state.active_match_line(), Some(7));
    assert!(state.jump_to_next_match());
    assert_eq!(state.active_match_path(), Some("right"));
    assert_eq!(state.active_match_line(), Some(5));
    state.scroll = 8;
    let buf = draw(&blocks, &theme, &mut state, 22, 3);
    assert_eq!(state.scroll, 5);
    assert!(buf[(10, 0)].modifier.contains(Modifier::UNDERLINED));
    assert_eq!(state.total_matches, 11);
}

#[test]
fn clipped_matches_keep_their_path_and_the_preceding_match_line() {
    let theme = bitefoundry_theme::midnight_dark();
    let blocks = [
        para("before", "한"),
        table("table", vec![vec![vec![para("narrow", "한한")]]]),
        para("after", "한"),
    ];
    let mut state = DocViewState::new();
    state.set_search_query("한");
    draw(&blocks, &theme, &mut state, 3, 2);
    assert_eq!(state.total_matches, 4);
    assert_eq!(state.search_match_lines, [0, 7]);
    for (i, line, path) in [
        (0, 0, "before"),
        (1, 0, "narrow"),
        (2, 0, "narrow"),
        (3, 7, "after"),
    ] {
        assert!(state.jump_to_next_match());
        assert_eq!(state.active_match, Some(i));
        assert_eq!(state.active_match_line(), Some(line));
        assert_eq!(state.active_match_path(), Some(path));
    }
}

#[test]
fn clamping_past_the_appendix_renders_notes_without_duplicate_matches() {
    let theme = bitefoundry_theme::midnight_dark();
    let blocks = [para("body", "AA")];
    let notes = [NoteKind::Footnote, NoteKind::Endnote].map(|kind| NoteItem {
        kind,
        id: 1,
        display_mark: "1".into(),
        text: "AA".into(),
        blocks: Vec::new(),
        anchor_path: None,
    });
    let mut state = DocViewState::new();
    state.scroll = usize::MAX;
    state.set_search_query("A");
    let viewer = DocViewer::new(&blocks, &theme).notes(&notes);
    let buf = render(viewer, &mut state, 16, 3);
    assert_eq!(screen(&buf), ["─── Notes ───", "[fn1] AA", "[en1] AA"]);
    assert_eq!((state.scroll, state.total_lines), (2, 5));
    assert_eq!(state.total_matches, 6);
    assert_eq!(state.search_match_lines, [0, 3, 4]);
    assert!(state.jump_to_next_match());
    assert_eq!(state.active_match, Some(2));
    assert_eq!(state.active_match_path(), None);
    assert_eq!(state.active_match_line(), Some(3));
}
