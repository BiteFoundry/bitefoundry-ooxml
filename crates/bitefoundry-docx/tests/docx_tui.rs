#![cfg(feature = "tui")]

use bitefoundry_docx::tui::{DocHit, DocViewState, DocViewer};
use bitefoundry_docx::{
    BodyBlock, CommentItem, InlineSegment, ParagraphData, TableCellData, TableData, TableRowData,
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
        style: None,
        heading_level: None,
        align: bitefoundry_docx::ParagraphAlign::Left,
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

    assert!(state.jump_to_next_match());
    assert_eq!(state.scroll, 4);
    // Render clamps to the last full page; both alphas on the last line are highlighted.
    let buf = draw(&blocks, &theme, &mut state, 40, 3);
    assert_eq!(state.scroll, 2);
    assert_eq!(line(&buf, 2).trim_end(), "ALPHA again alpha");
    assert!(reversed(&buf, 0, 2) && reversed(&buf, 12, 2));
    assert!(!reversed(&buf, 6, 2));

    // At the end of the document `n` wraps to the first match instead of sticking.
    assert!(state.jump_to_next_match());
    assert_eq!(state.scroll, 0);
    assert!(state.jump_to_prev_match());
    assert_eq!(state.scroll, 4);
    draw(&blocks, &theme, &mut state, 40, 3);
    assert!(state.jump_to_prev_match());
    assert_eq!(state.scroll, 0);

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
