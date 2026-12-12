//! Wave 1D integration tests: hyperlinks (external + `#bookmark`, tracked Transitional order,
//! legacy lock), inline & paragraph page breaks, property-only `SetParagraphProps`, self-closing
//! `<w:numbering/>` expansion on `contract_kr.docx`, and mixed-package single-batch staging.

use bitefoundry_docx::{
    BodyBlock, DocEdit, DocTarget, DocxDocument, DocxError, EditOptions, GetContent, InlineSegment,
    ListKind, ListSpec, ParagraphAlign, StyledRunInput,
};
use bitefoundry_opc::OpcConfig;
use std::path::Path;

fn open_bytes(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

fn contract() -> DocxDocument {
    let path = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../bitefoundry-opc/tests/fixtures/contract_kr.docx");
    DocxDocument::open(path).unwrap()
}

fn para(doc: &DocxDocument, path: &str) -> bitefoundry_docx::ParagraphData {
    let GetContent::Paragraph(p) = doc.get(&DocTarget::parse(path).unwrap()).unwrap() else {
        panic!("{path} is not a paragraph");
    };
    p
}

fn tiny_png() -> Vec<u8> {
    // Minimal 1x1 PNG (header + IHDR + IDAT + IEND) accepted by the pure-Rust image sniffer.
    let mut png = Vec::new();
    png.extend_from_slice(b"\x89PNG\r\n\x1a\n");
    png.extend_from_slice(&13u32.to_be_bytes());
    png.extend_from_slice(b"IHDR");
    png.extend_from_slice(&1u32.to_be_bytes());
    png.extend_from_slice(&1u32.to_be_bytes());
    png.extend_from_slice(&[8, 2, 0, 0, 0]); // 8-bit RGB
    png.extend_from_slice(&0u32.to_be_bytes()); // crc placeholder
    png.extend_from_slice(&0u32.to_be_bytes());
    png.extend_from_slice(b"IEND");
    png.extend_from_slice(&0u32.to_be_bytes());
    png
}

fn run(text: &str, link: Option<&str>) -> StyledRunInput {
    StyledRunInput {
        text: text.to_string(),
        hyperlink: link.map(str::to_string),
        ..StyledRunInput::default()
    }
}

#[test]
fn hyperlinks_round_trip_external_bookmark_retarget_unlink_and_tracked_order() {
    let doc = DocxDocument::create_blank().unwrap();
    let opts = EditOptions {
        author: "박법무".to_string(),
        timestamp_utc: Some("2026-12-06T00:00:00Z".to_string()),
        strip_signatures: false,
        track_all_changes: false,
        force_unprotect: false,
    };
    let set1 = DocEdit::SetParagraph {
        path: "/body/p[1]".into(),
        runs: vec![
            run("참고: ", None),
            run("BiteFoundry", Some("https://bitefoundry.dev")),
            run(" 및 ", None),
            run("제1조", Some("#art1")),
        ],
        align: None,
        spacing: None,
        indent: None,
        page_break_before: None,
        edit_hyperlinks: true,
        preserve_base_style: true,
    };
    let (bytes, _) = doc.apply_edits_bytes(&[set1], &opts).unwrap();
    let opened = open_bytes(bytes);
    let p1 = para(&opened, "/body/p[1]");
    let links: Vec<(String, Option<String>)> = p1
        .segments
        .iter()
        .filter_map(|s| match s {
            InlineSegment::Text {
                text, hyperlink, ..
            } => Some((text.clone(), hyperlink.clone())),
            _ => None,
        })
        .collect();
    assert_eq!(
        links,
        vec![
            ("참고: ".into(), None),
            ("BiteFoundry".into(), Some("https://bitefoundry.dev".into())),
            (" 및 ".into(), None),
            ("제1조".into(), Some("#art1".into())),
        ]
    );

    // Legacy caller (`edit_hyperlinks: false`) editing across a hyperlink is still refused.
    let legacy = DocEdit::SetParagraph {
        path: "/body/p[1]".into(),
        runs: vec![run("참고: Changed 및 제1조", None)],
        align: None,
        spacing: None,
        indent: None,
        page_break_before: None,
        edit_hyperlinks: false,
        preserve_base_style: true,
    };
    assert!(matches!(
        opened.apply_edits_bytes(&[legacy], &opts),
        Err(DocxError::TokenCrossesBoundary { boundary, .. }) if boundary == "<w:hyperlink>"
    ));

    // Retarget URL and unlink `#art1` with `edit_hyperlinks: true` (text unchanged!).
    let retarget = DocEdit::SetParagraph {
        path: "/body/p[1]".into(),
        runs: vec![
            run("참고: ", None),
            run("BiteFoundry", Some("https://example.org/docs")),
            run(" 및 ", None),
            run("제1조", None),
        ],
        align: None,
        spacing: None,
        indent: None,
        page_break_before: None,
        edit_hyperlinks: true,
        preserve_base_style: true,
    };
    let (bytes2, _) = opened.apply_edits_bytes(&[retarget], &opts).unwrap();
    let opened2 = open_bytes(bytes2);
    let links2: Vec<Option<String>> = para(&opened2, "/body/p[1]")
        .segments
        .iter()
        .filter_map(|s| match s {
            InlineSegment::Text { hyperlink, .. } => Some(hyperlink.clone()),
            _ => None,
        })
        .collect();
    assert_eq!(
        links2,
        vec![None, Some("https://example.org/docs".into()), None, None,]
    );

    // Tracked edit inside hyperlink MUST emit `<w:hyperlink ...><w:ins ...>` (Transitional schema).
    let tracked_opts = EditOptions {
        track_all_changes: true,
        ..opts
    };
    let tracked_edit = DocEdit::SetParagraph {
        path: "/body/p[1]".into(),
        runs: vec![
            run("참고: ", None),
            run("BiteFoundry Pro", Some("https://example.org/docs")),
            run(" 및 제1조", None),
        ],
        align: None,
        spacing: None,
        indent: None,
        page_break_before: None,
        edit_hyperlinks: true,
        preserve_base_style: true,
    };
    let (bytes3, _) = opened2
        .apply_edits_bytes(&[tracked_edit], &tracked_opts)
        .unwrap();
    let opened3 = open_bytes(bytes3);
    let xml = String::from_utf8(opened3.read_part_bytes(opened3.main_part()).unwrap()).unwrap();
    // Verify `<w:ins>` is nested inside `<w:hyperlink>` (never `<w:ins ...><w:hyperlink`).
    let ins_pos = xml.find("<w:ins ").expect("expected <w:ins>");
    let link_pos = xml.find("<w:hyperlink ").expect("expected <w:hyperlink>");
    assert!(
        link_pos < ins_pos,
        "hyperlink must wrap w:ins, never sit inside w:ins: {xml}"
    );
    assert!(
        !xml.contains("<w:ins ")
            || !xml[ins_pos..]
                .split("</w:ins>")
                .next()
                .unwrap()
                .contains("<w:hyperlink"),
        "w:hyperlink must never appear inside w:ins: {xml}"
    );
}

#[test]
fn set_paragraph_props_and_page_break_preserve_existing_styled_runs() {
    let doc = DocxDocument::create_blank().unwrap();
    let opts = EditOptions::default();
    let initial = DocEdit::SetParagraph {
        path: "/body/p[1]".into(),
        runs: vec![
            StyledRunInput {
                text: "굵은".into(),
                bold: true,
                ..StyledRunInput::default()
            },
            StyledRunInput {
                text: "기울임".into(),
                italic: true,
                ..StyledRunInput::default()
            },
        ],
        align: None,
        spacing: None,
        indent: None,
        page_break_before: None,
        edit_hyperlinks: false,
        preserve_base_style: false,
    };
    let (bytes, _) = doc.apply_edits_bytes(&[initial], &opts).unwrap();
    let styled = open_bytes(bytes);

    let prop_only = DocEdit::SetParagraphProps {
        path: "/body/p[1]".into(),
        align: Some(ParagraphAlign::Center),
        spacing: None,
        indent: None,
        page_break_before: Some(true),
        keep_next: None,
        keep_lines: None,
        widow_control: None,
        tabs: bitefoundry_docx::PropChange::Keep,
        borders: bitefoundry_docx::PropChange::Keep,
        shading: bitefoundry_docx::PropChange::Keep,
    };
    let (bytes2, _) = styled.apply_edits_bytes(&[prop_only], &opts).unwrap();
    let after = open_bytes(bytes2);
    let p1 = para(&after, "/body/p[1]");
    assert!(p1.page_break_before);
    assert_eq!(p1.align, ParagraphAlign::Center);
    assert_eq!(p1.segments.len(), 2);
    assert!(matches!(
        &p1.segments[0],
        InlineSegment::Text { text, bold: true, italic: false, .. } if text == "굵은"
    ));
    assert!(matches!(
        &p1.segments[1],
        InlineSegment::Text { text, bold: false, italic: true, .. } if text == "기울임"
    ));

    // Turning `page_break_before` back off removes `<w:pageBreakBefore/>`.
    let clear_pb = DocEdit::SetParagraphProps {
        path: "/body/p[1]".into(),
        align: None,
        spacing: None,
        indent: None,
        page_break_before: Some(false),
        keep_next: None,
        keep_lines: None,
        widow_control: None,
        tabs: bitefoundry_docx::PropChange::Keep,
        borders: bitefoundry_docx::PropChange::Keep,
        shading: bitefoundry_docx::PropChange::Keep,
    };
    let (bytes3, _) = after.apply_edits_bytes(&[clear_pb], &opts).unwrap();
    let after2 = open_bytes(bytes3);
    assert!(!para(&after2, "/body/p[1]").page_break_before);
}

#[test]
fn mixed_package_batch_image_list_comment_hyperlink_on_blank_and_shipped_contract() {
    let opts = EditOptions {
        author: "홍검토".into(),
        timestamp_utc: Some("2026-12-06T01:00:00Z".into()),
        strip_signatures: false,
        track_all_changes: false,
        force_unprotect: false,
    };

    // 1. Blank doc: image + list + comment + hyperlink in ONE batch (shared PackagePatch staging!).
    let blank = DocxDocument::create_blank().unwrap();
    let batch = [
        DocEdit::SetParagraph {
            path: "/body/p[1]".into(),
            runs: vec![
                run("조항 ", None),
                run("링크", Some("https://bitefoundry.dev")),
            ],
            align: None,
            spacing: None,
            indent: None,
            page_break_before: None,
            edit_hyperlinks: true,
            preserve_base_style: true,
        },
        DocEdit::SetParagraphList {
            path: "/body/p[1]".into(),
            list: Some(ListSpec {
                kind: ListKind::Ganada,
                level: 0,
                num_id: None,
                start_override: None,
            }),
        },
        DocEdit::AddComment {
            start_path: "/body/p[1]".into(),
            start_char: Some(0),
            end_path: None,
            end_char: Some(2),
            text: "첫 번째 항목 확인".into(),
        },
        DocEdit::InsertImage {
            after_path: Some("/body/p[1]".into()),
            image_bytes: tiny_png(),
            extension: "png".into(),
            width_emu: Some(914_400),
            height_emu: None,
            alt_name: Some("seal".into()),
        },
    ];
    let (bytes, outcome) = blank.apply_edits_bytes(&batch, &opts).unwrap();
    assert_eq!(outcome.applied, 4);
    let reopened = open_bytes(bytes);
    let p1 = para(&reopened, "/body/p[1]");
    assert_eq!(p1.list.as_ref().map(|l| l.marker.as_str()), Some("가."));
    assert_eq!(reopened.comments().len(), 1);
    assert_eq!(reopened.comments()[0].quoted_text.as_deref(), Some("조항"));
    assert!(p1.segments.iter().any(|s| matches!(
        s,
        InlineSegment::Text { hyperlink: Some(u), .. } if u == "https://bitefoundry.dev"
    )));
    assert!(matches!(
        &reopened.blocks()[1],
        BodyBlock::Paragraph(p) if p.segments.iter().any(|s| matches!(s, InlineSegment::Image { .. }))
    ));

    // 2. Shipped `contract_kr.docx` has self-closing `<w:numbering .../>` — SetParagraphList +
    //    ReplyComment + InsertImage in one batch must all succeed!
    let doc = contract();
    let contract_batch = [
        DocEdit::SetParagraphList {
            path: "/body/p[1]".into(),
            list: Some(ListSpec {
                kind: ListKind::Decimal,
                level: 0,
                num_id: None,
                start_override: None,
            }),
        },
        DocEdit::ReplyComment {
            parent_id: "30".into(),
            text: "법무팀 재확인 완료".into(),
        },
        DocEdit::InsertImage {
            after_path: Some("/body/p[4]".into()),
            image_bytes: tiny_png(),
            extension: "png".into(),
            width_emu: Some(914_400),
            height_emu: None,
            alt_name: Some("stamp".into()),
        },
    ];
    let (cbytes, _) = doc.apply_edits_bytes(&contract_batch, &opts).unwrap();
    let creopened = open_bytes(cbytes);
    assert_eq!(
        para(&creopened, "/body/p[1]")
            .list
            .as_ref()
            .map(|l| l.marker.as_str()),
        Some("1.")
    );
    assert_eq!(creopened.comments().len(), 2);
    assert_eq!(creopened.comments()[1].parent_id.as_deref(), Some("30"));
}

/// Generates 3 v0.5.0 documents into `WORD_VERIFY_DIR` for Real Microsoft Word COM + `officecli validate`:
/// 1) `v050_full.docx` (lists incl. Korean Ganada, shaded/bordered/merged table, hyperlinks, page break, threaded+resolved comments)
/// 2) `v050_legacy_reply.docx` (`contract_kr.docx` with reply + resolve on legacy Comment 30 lacking `w14:paraId`)
/// 3) `v050_compare.docx` (redline compare between two Korean/English contracts)
#[test]
#[ignore = "writes fixtures to WORD_VERIFY_DIR for external Microsoft Word COM verification"]
fn generate_word_com_roundtrip_fixtures() {
    use bitefoundry_docx::{BorderSpec, CellBorders, CellVAlign, PropChange};
    let dir = std::env::var("WORD_VERIFY_DIR").expect("set WORD_VERIFY_DIR");
    let dir = Path::new(&dir);
    std::fs::create_dir_all(dir).unwrap();
    let opts = EditOptions {
        author: "박검토".into(),
        timestamp_utc: Some("2026-12-06T09:00:00Z".into()),
        strip_signatures: false,
        track_all_changes: false,
        force_unprotect: false,
    };

    // 1. Full feature showcase document
    let blank = DocxDocument::create_blank().unwrap();
    let borders = CellBorders {
        top: Some(BorderSpec {
            style: "single".into(),
            size_eighths_pt: Some(8),
            color: Some("1F4E79".into()),
        }),
        bottom: Some(BorderSpec {
            style: "single".into(),
            size_eighths_pt: Some(8),
            color: Some("1F4E79".into()),
        }),
        ..CellBorders::default()
    };
    let step1 = [
        DocEdit::SetParagraph {
            path: "/body/p[1]".into(),
            runs: vec![
                run("계약서 참고: ", None),
                run("BiteFoundry", Some("https://bitefoundry.dev")),
                run(" 및 ", None),
                run("내부조항", Some("#clause1")),
            ],
            align: None,
            spacing: None,
            indent: None,
            page_break_before: None,
            edit_hyperlinks: true,
            preserve_base_style: false,
        },
        DocEdit::InsertParagraphAfter {
            after_path: Some("/body/p[1]".into()),
            runs: vec![run("첫째 항목", None)],
            heading_level: None,
            align: None,
            style_id: None,
            list: None,
        },
        DocEdit::SetParagraphList {
            path: "/body/p[2]".into(),
            list: Some(ListSpec {
                kind: ListKind::Ganada,
                level: 0,
                num_id: None,
                start_override: None,
            }),
        },
        DocEdit::InsertParagraphAfter {
            after_path: Some("/body/p[2]".into()),
            runs: vec![run("둘째 항목", None)],
            heading_level: None,
            align: None,
            style_id: None,
            list: None,
        },
        DocEdit::InsertTable {
            after_path: Some("/body/p[3]".into()),
            rows: 3,
            cols: 3,
        },
        DocEdit::SetParagraph {
            path: "/body/tbl[1]/tr[1]/tc[1]/p[1]".into(),
            runs: vec![run("항목", None)],
            align: None,
            spacing: None,
            indent: None,
            page_break_before: None,
            edit_hyperlinks: false,
            preserve_base_style: false,
        },
        DocEdit::SetParagraph {
            path: "/body/tbl[1]/tr[1]/tc[2]/p[1]".into(),
            runs: vec![run("세부내용", None)],
            align: None,
            spacing: None,
            indent: None,
            page_break_before: None,
            edit_hyperlinks: false,
            preserve_base_style: false,
        },
        DocEdit::TableStyleCell {
            cell_path: "/body/tbl[1]/tr[1]/tc[1]".into(),
            shading: PropChange::Set("DBEAFE".into()),
            v_align: PropChange::Set(CellVAlign::Center),
            borders: Some(Box::new(borders)),
            margins: None,
            text_direction: None,
            no_wrap: None,
        },
        DocEdit::TableMergeCells {
            table_path: "/body/tbl[1]".into(),
            start_row: 1,
            start_col: 1,
            end_row: 1,
            end_col: 2,
        },
        DocEdit::InsertParagraphAfter {
            after_path: Some("/body/tbl[1]".into()),
            runs: vec![run("다음 페이지 조항", None)],
            heading_level: Some(1),
            align: None,
            style_id: None,
            list: None,
        },
        DocEdit::SetParagraphProps {
            path: "/body/p[4]".into(),
            align: None,
            spacing: None,
            indent: None,
            page_break_before: Some(true),
            keep_next: None,
            keep_lines: None,
            widow_control: None,
            tabs: bitefoundry_docx::PropChange::Keep,
            borders: bitefoundry_docx::PropChange::Keep,
            shading: bitefoundry_docx::PropChange::Keep,
        },
        DocEdit::AddComment {
            start_path: "/body/p[1]".into(),
            start_char: Some(0),
            end_path: None,
            end_char: Some(3),
            text: "계약서 검토 요청".into(),
        },
    ];
    let (b1, _) = blank.apply_edits_bytes(&step1, &opts).unwrap();
    let d1 = open_bytes(b1);
    let num_id = para(&d1, "/body/p[2]").list.unwrap().num_id;
    let cid = d1.comments()[0].id.clone();
    let step2 = [
        DocEdit::SetParagraphList {
            path: "/body/p[3]".into(),
            list: Some(ListSpec {
                kind: ListKind::Ganada,
                level: 0,
                num_id: Some(num_id),
                start_override: None,
            }),
        },
        DocEdit::ReplyComment {
            parent_id: cid.clone(),
            text: "확인 완료했습니다.".into(),
        },
        DocEdit::ResolveComment {
            id: cid,
            resolved: true,
        },
    ];
    d1.apply_edits_save(dir.join("v050_full.docx"), &step2, &opts)
        .unwrap();

    // 2. Legacy Comment 30 reply + resolve on shipped `contract_kr.docx`
    let cdoc = contract();
    cdoc.apply_edits_save(
        dir.join("v050_legacy_reply.docx"),
        &[
            DocEdit::ReplyComment {
                parent_id: "30".into(),
                text: "레거시 댓글 답글 테스트".into(),
            },
            DocEdit::ResolveComment {
                id: "30".into(),
                resolved: true,
            },
        ],
        &opts,
    )
    .unwrap();

    // 3. Two-document redline compare
    let (orig_b, _) = DocxDocument::create_blank()
        .unwrap()
        .apply_edits_bytes(
            &[
                DocEdit::SetParagraph {
                    path: "/body/p[1]".into(),
                    runs: vec![run("제1조 지급 기한은 30일입니다.", None)],
                    align: None,
                    spacing: None,
                    indent: None,
                    page_break_before: None,
                    edit_hyperlinks: false,
                    preserve_base_style: false,
                },
                DocEdit::InsertParagraphAfter {
                    after_path: Some("/body/p[1]".into()),
                    runs: vec![run("삭제될 조항입니다.", None)],
                    heading_level: None,
                    align: None,
                    style_id: None,
                    list: None,
                },
            ],
            &opts,
        )
        .unwrap();
    let (rev_b, _) = DocxDocument::create_blank()
        .unwrap()
        .apply_edits_bytes(
            &[
                DocEdit::SetParagraph {
                    path: "/body/p[1]".into(),
                    runs: vec![run("제1조 지급 기한은 15일입니다.", None)],
                    align: None,
                    spacing: None,
                    indent: None,
                    page_break_before: None,
                    edit_hyperlinks: false,
                    preserve_base_style: false,
                },
                DocEdit::InsertParagraphAfter {
                    after_path: Some("/body/p[1]".into()),
                    runs: vec![run("추가된 비밀유지 조항입니다.", None)],
                    heading_level: None,
                    align: None,
                    style_id: None,
                    list: None,
                },
            ],
            &opts,
        )
        .unwrap();
    open_bytes(orig_b)
        .compare_save(&open_bytes(rev_b), dir.join("v050_compare.docx"), &opts)
        .unwrap();
}
