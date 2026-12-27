//! v0.8.5: deleting a table row or column reclaims the images only it used, and the TUI viewer
//! highlights a selected block and scrolls it into view on the render that first lays it out.

use bitefoundry_docx::{DocEdit, DocxDocument, EditOptions};
use bitefoundry_opc::{OpcConfig, OpcPackage, PackagePatch};

const DOC: &str = "word/document.xml";
const DOC_RELS: &str = "word/_rels/document.xml.rels";
const TYPES: &str = "[Content_Types].xml";
const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RELS_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const NS: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
const DML: &str = "http://schemas.openxmlformats.org/drawingml/2006";
const T1: &str = "/body/tbl[1]";

fn media(n: usize) -> String {
    format!("word/media/image{n}.png")
}

/// A package whose body is `body`; `images` lists `(rel id, image number)` relationships of the
/// main part, and every image number gets a `word/media` part with its own content-type override.
fn package(body: &str, images: &[(&str, usize)]) -> Vec<u8> {
    let mut numbers: Vec<usize> = images.iter().map(|(_, n)| *n).collect();
    numbers.sort_unstable();
    numbers.dedup();
    let files: Vec<String> = numbers.iter().map(|n| media(*n)).collect();
    let overrides: String = files
        .iter()
        .map(|f| format!(r#"<Override PartName="/{f}" ContentType="image/png"/>"#))
        .collect();
    let types = format!(
        r#"{HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="{CT}.document.main+xml"/>{overrides}</Types>"#
    );
    let root = format!(
        r#"{HEAD}<Relationships xmlns="{RELS_NS}"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>"#
    );
    let rels: String = images
        .iter()
        .map(|(id, n)| {
            format!(r#"<Relationship Id="{id}" Type="{REL}/image" Target="media/image{n}.png"/>"#)
        })
        .collect();
    let rels = format!(r#"{HEAD}<Relationships xmlns="{RELS_NS}">{rels}</Relationships>"#);
    let main = format!("{HEAD}<w:document {NS}><w:body>{body}<w:sectPr/></w:body></w:document>");
    let mut parts: Vec<(&str, &[u8])> = vec![
        (TYPES, types.as_bytes()),
        ("_rels/.rels", root.as_bytes()),
        (DOC_RELS, rels.as_bytes()),
        (DOC, main.as_bytes()),
    ];
    parts.extend(files.iter().map(|f| (f.as_str(), b"png".as_slice())));
    let package = OpcPackage::create(&parts).unwrap();
    package
        .save_patched_to_bytes(&PackagePatch::default())
        .unwrap()
}

/// A paragraph holding one inline picture whose blip embeds `rel_id`.
fn picture(rel_id: &str) -> String {
    format!(
        r#"<w:p><w:r><w:drawing><wp:inline xmlns:wp="{DML}/wordprocessingDrawing"><wp:extent cx="10" cy="10"/><wp:docPr id="1" name="p"/><a:graphic xmlns:a="{DML}/main"><a:graphicData uri="{DML}/picture"><pic:pic xmlns:pic="{DML}/picture"><pic:blipFill><a:blip r:embed="{rel_id}"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>"#
    )
}

fn para(text: &str) -> String {
    format!("<w:p><w:r><w:t>{text}</w:t></w:r></w:p>")
}

/// A table of `rows`, each a list of cell contents.
fn table(rows: &[&[String]]) -> String {
    let cols = rows.iter().map(|r| r.len()).max().unwrap_or(0);
    let grid = r#"<w:gridCol w:w="1000"/>"#.repeat(cols);
    let rows: String = rows
        .iter()
        .map(|cells| {
            let cells: String = cells
                .iter()
                .map(|inner| {
                    format!(
                        r#"<w:tc><w:tcPr><w:tcW w:w="1000" w:type="dxa"/></w:tcPr>{inner}</w:tc>"#
                    )
                })
                .collect();
            format!("<w:tr>{cells}</w:tr>")
        })
        .collect();
    format!("<w:tbl><w:tblPr/><w:tblGrid>{grid}</w:tblGrid>{rows}</w:tbl>")
}

fn raw(bytes: &[u8], name: &str) -> Option<Vec<u8>> {
    let package = OpcPackage::from_bytes(bytes.to_vec(), OpcConfig::default()).unwrap();
    package
        .has_part(name)
        .then(|| package.read_part(name).unwrap())
}

fn text(bytes: &[u8], name: &str) -> String {
    String::from_utf8(raw(bytes, name).unwrap_or_else(|| panic!("{name} is missing"))).unwrap()
}

/// Applies `edit` and returns the saved package, which must open again.
fn apply(source: &[u8], edit: DocEdit) -> Vec<u8> {
    let doc = DocxDocument::from_bytes(source.to_vec(), OpcConfig::default()).unwrap();
    let (saved, outcome) = doc
        .apply_edits_bytes(&[edit], &EditOptions::default())
        .unwrap();
    assert_eq!(outcome.applied, 1);
    DocxDocument::from_bytes(saved.clone(), OpcConfig::default()).unwrap();
    saved
}

/// Image `n` is gone from the package: its part, its override and every relationship to it.
fn assert_reclaimed(saved: &[u8], n: usize) {
    let file = format!("image{n}.png");
    assert_eq!(raw(saved, &media(n)), None, "{file} is still a part");
    assert!(!text(saved, DOC_RELS).contains(&file), "{file} in .rels");
    assert!(!text(saved, TYPES).contains(&file), "{file} in types");
}

/// Image `n` is still a part with its override, reached by exactly the relationships `ids`.
fn assert_kept(saved: &[u8], n: usize, ids: &[&str]) {
    let file = format!("image{n}.png");
    assert_eq!(raw(saved, &media(n)), Some(b"png".to_vec()));
    assert!(text(saved, TYPES).contains(&format!("/word/media/{file}")));
    let rels = text(saved, DOC_RELS);
    assert_eq!(rels.matches(&file).count(), ids.len(), "{rels}");
    for id in ids {
        assert!(rels.contains(&format!(r#"Id="{id}""#)), "{id}: {rels}");
    }
}

fn delete_row(row: usize) -> DocEdit {
    DocEdit::TableDeleteRow {
        table_path: T1.into(),
        row,
    }
}

fn delete_col(col: usize) -> DocEdit {
    DocEdit::TableDeleteCol {
        table_path: T1.into(),
        col,
    }
}

#[test]
fn deleting_a_row_reclaims_its_own_image_and_keeps_shared_ones() {
    // row 1 alone uses image1; rId6 is used by both rows; image3 is reached through rId7 in
    // row 1 and rId8 in row 2.
    let gone = format!("{}{}{}", picture("rId5"), picture("rId6"), picture("rId7"));
    let stays = format!("{}{}", picture("rId6"), picture("rId8"));
    let body = table(&[&[gone, para("a")], &[stays, para("b")]]);
    let images = [("rId5", 1), ("rId6", 2), ("rId7", 3), ("rId8", 3)];
    let saved = apply(&package(&body, &images), delete_row(1));

    assert_reclaimed(&saved, 1);
    assert_kept(&saved, 2, &["rId6"]);
    assert_kept(&saved, 3, &["rId8"]);
    let main = text(&saved, DOC);
    assert_eq!(main.matches("<w:tr>").count(), 1);
    assert!(main.contains("rId6") && main.contains("rId8") && !main.contains("rId5"));
}

#[test]
fn deleting_a_column_reclaims_the_images_of_every_row_and_keeps_shared_ones() {
    // column 1 holds image1 (row 1) and image2 (row 2); rId7 is also used in column 2.
    let first = format!("{}{}", picture("rId5"), picture("rId7"));
    let second = format!("{}{}", picture("rId6"), picture("rId7"));
    let body = table(&[&[first, picture("rId7")], &[second, para("b")]]);
    let images = [("rId5", 1), ("rId6", 2), ("rId7", 3)];
    let source = package(&body, &images);
    let saved = apply(&source, delete_col(1));

    assert_reclaimed(&saved, 1);
    assert_reclaimed(&saved, 2);
    assert_kept(&saved, 3, &["rId7"]);
    let main = text(&saved, DOC);
    assert_eq!(main.matches("<w:tc>").count(), 2);
    assert_eq!(main.matches("rId7").count(), 1);

    // the other column: nothing it held is unique, so every image stays
    let saved = apply(&source, delete_col(2));
    assert_kept(&saved, 1, &["rId5"]);
    assert_kept(&saved, 2, &["rId6"]);
    assert_kept(&saved, 3, &["rId7"]);
}

#[test]
fn an_image_in_a_nested_table_goes_with_the_row_or_column_around_it() {
    let nested = format!("{}{}", table(&[&[picture("rId5")]]), para(""));
    let body = table(&[&[nested, para("a")], &[picture("rId6"), para("b")]]);
    let images = [("rId5", 1), ("rId6", 2)];
    let source = package(&body, &images);

    let saved = apply(&source, delete_row(1));
    assert_reclaimed(&saved, 1);
    assert_kept(&saved, 2, &["rId6"]);
    assert_eq!(text(&saved, DOC).matches("<w:tbl>").count(), 1);

    let saved = apply(&source, delete_col(1));
    assert_reclaimed(&saved, 1);
    assert_reclaimed(&saved, 2);
}

#[cfg(feature = "tui")]
mod tui {
    use bitefoundry_docx::tui::{DocHit, DocViewState, DocViewer};
    use bitefoundry_docx::{
        BodyBlock, InlineSegment, ParagraphAlign, ParagraphData, TableCellData, TableData,
        TableRowData,
    };
    use ratatui::backend::TestBackend;
    use ratatui::buffer::Buffer;
    use ratatui::Terminal;

    fn para(path: &str, s: &str) -> BodyBlock {
        BodyBlock::Paragraph(ParagraphData {
            path: path.to_string(),
            para_id: None,
            style: None,
            heading_level: None,
            align: ParagraphAlign::Left,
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
            segments: vec![InlineSegment::Text {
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
            }],
            bookmark_names: Vec::new(),
            comment_ids: Vec::new(),
        })
    }

    /// A one-row table at `path` whose cells each hold one paragraph.
    fn table(path: &str, cells: &[&str]) -> BodyBlock {
        let cells = cells.iter().enumerate().map(|(c, s)| {
            let cell = format!("{path}/tr[1]/tc[{}]", c + 1);
            TableCellData {
                blocks: vec![para(&format!("{cell}/p[1]"), s)],
                path: cell,
                grid_span: 1,
                v_merge: None,
                shading: None,
                v_align: None,
                borders: None,
                resolved_style: None,
            }
        });
        BodyBlock::Table(TableData {
            path: path.to_string(),
            rows: vec![TableRowData {
                cells: cells.collect(),
                grid_before: 0,
                tbl_header: false,
                cant_split: false,
                deleted: false,
            }],
            grid_cols_dxa: Vec::new(),
            width: None,
            style: None,
            borders: None,
        })
    }

    fn draw(
        blocks: &[BodyBlock],
        selected: Option<&str>,
        state: &mut DocViewState,
        (w, h): (u16, u16),
    ) -> Buffer {
        let theme = bitefoundry_theme::midnight_dark();
        let mut terminal = Terminal::new(TestBackend::new(w, h)).unwrap();
        let viewer = DocViewer::new(blocks, &theme).selected_path(selected);
        terminal
            .draw(|f| f.render_stateful_widget(viewer, f.area(), state))
            .unwrap();
        terminal.backend().buffer().clone()
    }

    /// Whether the cell at `(x, y)` carries the selection background.
    fn lit(buf: &Buffer, x: u16, y: u16) -> bool {
        let theme = bitefoundry_theme::midnight_dark();
        Some(buf[(x, y)].bg) == theme.selection_style().bg
    }

    fn line(buf: &Buffer, y: u16) -> String {
        let cells = (0..buf.area.width).map(|x| buf[(x, y)].symbol());
        cells.collect::<String>().trim_end().to_string()
    }

    /// Twelve one-line paragraphs: paragraph `n` is on wrapped line `2 * (n - 1)`.
    fn twelve() -> Vec<BodyBlock> {
        (1..=12)
            .map(|n| para(&format!("/body/p[{n}]"), &format!("para {n}")))
            .collect()
    }

    #[test]
    fn the_selected_paragraph_is_highlighted_across_all_of_its_lines() {
        let blocks = [
            para("/body/p[1]", "first"),
            para("/body/p[2]", "second paragraph wraps"),
        ];
        let mut state = DocViewState::new();
        let buf = draw(&blocks, None, &mut state, (12, 6));
        assert!((0..6).all(|y| (0..12).all(|x| !lit(&buf, x, y))));

        let buf = draw(&blocks, Some("/body/p[2]"), &mut state, (12, 6));
        assert_eq!(line(&buf, 2), "second");
        assert_eq!(line(&buf, 4), "wraps");
        for y in 0..6 {
            let want = (2..=4).contains(&y);
            assert!((0..12).all(|x| lit(&buf, x, y) == want), "row {y}");
        }
        assert_eq!(buf[(0, 2)].symbol(), "s");
    }

    #[test]
    fn the_selected_table_cell_is_highlighted_and_nothing_around_it() {
        let cell = "/body/tbl[1]/tr[1]/tc[2]";
        let blocks = [table("/body/tbl[1]", &["left", "right"])];
        let mut state = DocViewState::new();
        // two 5-column cells between the three borders of a 13-column table
        let buf = draw(&blocks, Some(cell), &mut state, (13, 3));
        assert_eq!(line(&buf, 1), "│left │right│");
        for y in 0..3 {
            for x in 0..13 {
                let want = y == 1 && (7..12).contains(&x);
                assert_eq!(lit(&buf, x, y), want, "({x}, {y})");
            }
        }
        // the paragraph inside still wins the hit test over the cell around it
        let inner = DocHit::BlockPath(format!("{cell}/p[1]"));
        assert_eq!(state.hit_test(7, 1), Some(&inner));
    }

    #[test]
    fn a_selected_paragraph_keeps_its_comment_badge_clickable() {
        let mut block = para("/body/p[1]", "note");
        if let BodyBlock::Paragraph(p) = &mut block {
            p.comment_ids = vec!["7".to_string()];
        }
        let mut state = DocViewState::new();
        let buf = draw(&[block], Some("/body/p[1]"), &mut state, (20, 2));
        assert_eq!(line(&buf, 0), "note [#7]");
        assert!(lit(&buf, 6, 0));
        assert_eq!(state.hit_test(6, 0), Some(&DocHit::Comment("7".into())));
        let block = DocHit::BlockPath("/body/p[1]".into());
        assert_eq!(state.hit_test(0, 0), Some(&block));
    }

    #[test]
    fn reveal_shows_a_paragraph_the_previous_render_never_laid_out() {
        let mut blocks = twelve();
        let mut state = DocViewState::new();
        draw(&blocks, None, &mut state, (20, 5));
        assert_eq!(state.scroll, 0);

        blocks.push(para("/body/p[13]", "brand new"));
        assert!(!state.block_lines.iter().any(|(p, _)| p == "/body/p[13]"));
        state.reveal_selected();
        let buf = draw(&blocks, Some("/body/p[13]"), &mut state, (20, 5));
        assert_eq!(state.scroll, 20);
        assert_eq!(line(&buf, 4), "brand new");
        assert!(lit(&buf, 0, 4));

        // one shot: later renders leave the scroll position to the user
        state.scroll_up(10);
        draw(&blocks, Some("/body/p[13]"), &mut state, (20, 5));
        assert_eq!(state.scroll, 10);
    }

    #[test]
    fn reveal_scrolls_no_further_than_needed_to_show_the_whole_paragraph() {
        let mut blocks = twelve();
        // lines 6..=8 at width 20
        blocks[3] = para(
            "/body/p[4]",
            "alpha alpha alpha al beta beta beta beta gamma",
        );
        let path = Some("/body/p[4]");
        let mut state = DocViewState::new();

        // below the viewport: the last line lands on the bottom row
        state.reveal_selected();
        let buf = draw(&blocks, path, &mut state, (20, 5));
        assert_eq!(state.scroll, 4);
        assert_eq!(line(&buf, 2), "alpha alpha alpha al");
        assert_eq!(line(&buf, 4), "gamma");

        // above the viewport: the first line lands on the top row
        state.scroll = 12;
        state.reveal_selected();
        let buf = draw(&blocks, path, &mut state, (20, 5));
        assert_eq!(state.scroll, 6);
        assert_eq!(line(&buf, 0), "alpha alpha alpha al");
        assert_eq!(line(&buf, 2), "gamma");

        // already visible: nothing moves
        state.scroll = 5;
        state.reveal_selected();
        draw(&blocks, path, &mut state, (20, 5));
        assert_eq!(state.scroll, 5);

        // taller than the viewport: its first line goes to the top
        state.scroll = 0;
        state.reveal_selected();
        let buf = draw(&blocks, path, &mut state, (20, 2));
        assert_eq!(state.scroll, 6);
        assert_eq!(line(&buf, 0), "alpha alpha alpha al");

        // a path the document does not have leaves the scroll alone and still uses up the flag
        state.reveal_selected();
        draw(&blocks, Some("/body/p[99]"), &mut state, (20, 5));
        assert_eq!(state.scroll, 6);
        draw(&blocks, path, &mut state, (20, 5));
        assert_eq!(state.scroll, 6);
    }
}
