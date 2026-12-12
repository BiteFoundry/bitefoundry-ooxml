//! Cross-slice v0.11.0 integration tests combining S1 (story engine & CoW), S2a (sections &
//! page decorations), S2b (bookmarks & fields), S2c (inline/replace images & GIF), and S2d
//! (charts & orphan GC).
use bitefoundry_docx::*;
use bitefoundry_opc::OpcConfig;

const PNG_1X1: &[u8] = &[
    0x89, b'P', b'N', b'G', 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D, b'I', b'H', b'D', b'R',
    0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x02, 0x00, 0x00, 0x00, 0x90, 0x77, 0x53,
    0xDE,
];
const GIF_2X3: &[u8] = b"GIF89a\x02\0\x03\0";

fn open(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

fn apply(doc: &DocxDocument, edits: &[DocEdit], opts: &EditOptions) -> DocxDocument {
    let (bytes, outcome) = doc.apply_edits_bytes(edits, opts).unwrap();
    assert_eq!(outcome.applied, edits.len());
    open(bytes)
}

#[test]
fn header_story_combines_inline_image_replace_gif_and_field_refresh() {
    let blank = DocxDocument::create_blank().unwrap();
    let opts = EditOptions {
        timestamp_utc: Some("2026-12-12T00:00:00Z".into()),
        ..EditOptions::default()
    };

    // Seed header with an inline PNG logo, then swap it to a GIF and add PAGE + DATE fields.
    let seeded = apply(
        &blank,
        &[DocEdit::EditHeaderFooter {
            section_index: None,
            kind: HeaderFooterKind::Header,
            slot: HeaderFooterSlot::Default,
            edits: vec![
                DocEdit::SetParagraph {
                    path: "/hdr/p[1]".into(),
                    runs: vec![StyledRunInput {
                        text: "Header ".into(),
                        ..StyledRunInput::default()
                    }],
                    align: None,
                    spacing: None,
                    indent: None,
                    page_break_before: None,
                    edit_hyperlinks: false,
                    preserve_base_style: false,
                },
                DocEdit::InsertInlineImage {
                    path: "/hdr/p[1]".into(),
                    at_char: Some(7),
                    image_bytes: PNG_1X1.to_vec(),
                    extension: "png".into(),
                    width_emu: Some(914_400),
                    height_emu: Some(457_200),
                    alt_name: Some("old-logo".into()),
                },
            ],
        }],
        &opts,
    );
    assert!(seeded.read_part_bytes("word/media/image1.png").is_ok());

    let updated = apply(
        &seeded,
        &[DocEdit::EditHeaderFooter {
            section_index: None,
            kind: HeaderFooterKind::Header,
            slot: HeaderFooterSlot::Default,
            edits: vec![
                DocEdit::ReplaceImage {
                    path: "/hdr/p[1]".into(),
                    drawing_index: 0,
                    image_bytes: GIF_2X3.to_vec(),
                    extension: "gif".into(),
                    alt_name: Some("new-logo".into()),
                },
                DocEdit::InsertField {
                    path: "/hdr/p[1]".into(),
                    at_char: None,
                    instruction: "PAGE".into(),
                    cached_result: Some("1".into()),
                },
                DocEdit::InsertField {
                    path: "/hdr/p[1]".into(),
                    at_char: None,
                    instruction: r#"DATE \@ "yyyy-MM-dd""#.into(),
                    cached_result: None,
                },
            ],
        }],
        &opts,
    );

    // Old PNG reclaimed by orphan_gc; replacement GIF present and preserves original extent.
    assert!(updated.read_part_bytes("word/media/image1.png").is_err());
    assert_eq!(
        updated.read_part_bytes("word/media/image1.gif").unwrap(),
        GIF_2X3
    );
    let hdr_blocks = &updated.sections()[0].header_refs[0].blocks;
    let BodyBlock::Paragraph(p) = &hdr_blocks[0] else {
        panic!("expected header paragraph");
    };
    let img = p
        .segments
        .iter()
        .find_map(|s| match s {
            InlineSegment::Image {
                part_path,
                width_emu,
                height_emu,
                ..
            } => Some((part_path.as_deref(), *width_emu, *height_emu)),
            _ => None,
        })
        .expect("header inline image");
    assert_eq!(img, (Some("word/media/image1.gif"), 914_400, 457_200));

    // Refresh updates the header DATE field while keeping PAGE untouched.
    let (refreshed_bytes, count) = updated.update_fields_bytes(&opts).unwrap();
    assert_eq!(count, 1);
    let refreshed = open(refreshed_bytes);
    let fields = refreshed.fields();
    assert!(fields
        .iter()
        .any(|f| matches!(f.kind, FieldKind::Page) && f.cached_result == "1"));
    assert!(fields
        .iter()
        .any(|f| matches!(f.kind, FieldKind::Date { .. }) && f.cached_result == "2026-12-12"));
}

#[test]
fn section_break_cow_decorations_and_delete_preserve_and_reclaim_headers() {
    let blank = DocxDocument::create_blank().unwrap();
    let opts = EditOptions::default();

    // Build 3 body paragraphs + section 0 default header containing a PNG logo.
    let doc = apply(
        &blank,
        &[
            DocEdit::SetParagraph {
                path: "/body/p[1]".into(),
                runs: vec![StyledRunInput {
                    text: "Section one".into(),
                    ..StyledRunInput::default()
                }],
                align: None,
                spacing: None,
                indent: None,
                page_break_before: None,
                edit_hyperlinks: false,
                preserve_base_style: false,
            },
            DocEdit::InsertParagraphAfter {
                after_path: Some("/body/p[1]".into()),
                runs: vec![StyledRunInput {
                    text: "Section two".into(),
                    ..StyledRunInput::default()
                }],
                heading_level: None,
                align: None,
                style_id: None,
                list: None,
            },
            DocEdit::InsertParagraphAfter {
                after_path: Some("/body/p[2]".into()),
                runs: vec![StyledRunInput {
                    text: "Section three".into(),
                    ..StyledRunInput::default()
                }],
                heading_level: None,
                align: None,
                style_id: None,
                list: None,
            },
            DocEdit::EditHeaderFooter {
                section_index: Some(0),
                kind: HeaderFooterKind::Header,
                slot: HeaderFooterSlot::Default,
                edits: vec![
                    DocEdit::SetParagraph {
                        path: "/hdr/p[1]".into(),
                        runs: vec![StyledRunInput {
                            text: "Alpha Header".into(),
                            ..StyledRunInput::default()
                        }],
                        align: None,
                        spacing: None,
                        indent: None,
                        page_break_before: None,
                        edit_hyperlinks: false,
                        preserve_base_style: false,
                    },
                    DocEdit::InsertInlineImage {
                        path: "/hdr/p[1]".into(),
                        at_char: None,
                        image_bytes: PNG_1X1.to_vec(),
                        extension: "png".into(),
                        width_emu: None,
                        height_emu: None,
                        alt_name: None,
                    },
                ],
            },
        ],
        &opts,
    );

    // Split after p[1], CoW-edit section 1 header + decorate section 1, then split after p[2]
    // (section 2 inherits section 1's cloned header2).
    let multi = apply(
        &doc,
        &[
            DocEdit::InsertSectionBreak {
                after_path: "/body/p[1]".into(),
                break_type: SectionBreakType::Continuous,
            },
            DocEdit::EditHeaderFooter {
                section_index: Some(1),
                kind: HeaderFooterKind::Header,
                slot: HeaderFooterSlot::Default,
                edits: vec![DocEdit::SetParagraph {
                    path: "/hdr/p[1]".into(),
                    runs: vec![StyledRunInput {
                        text: "Beta Header".into(),
                        ..StyledRunInput::default()
                    }],
                    align: None,
                    spacing: None,
                    indent: None,
                    page_break_before: None,
                    edit_hyperlinks: false,
                    preserve_base_style: false,
                }],
            },
            DocEdit::SetPageDecorations {
                section_index: Some(1),
                page_borders: PropChange::Set(PageBorders {
                    offset_from: PageBorderOffset::Page,
                    display: PageBorderDisplay::AllPages,
                    z_order: PageBorderZOrder::Front,
                    space_pt: Some(24),
                    top: Some(BorderSpec {
                        style: "single".into(),
                        size_eighths_pt: Some(8),
                        color: Some("112233".into()),
                    }),
                    ..PageBorders::default()
                }),
                page_background: PropChange::Set("F5F7FA".into()),
                vertical_align: PropChange::Set(PageVerticalAlign::Center),
                line_numbering: PropChange::Set(LineNumbering {
                    count_by: Some(5),
                    start: Some(1),
                    distance_twips: Some(360),
                    restart: Some(LineNumberRestart::NewPage),
                }),
            },
            DocEdit::InsertSectionBreak {
                after_path: "/body/p[2]".into(),
                break_type: SectionBreakType::NextPage,
            },
        ],
        &opts,
    );

    assert_eq!(multi.sections().len(), 3);
    assert_eq!(multi.page_background(), Some("F5F7FA"));
    assert_eq!(
        multi.sections()[1].vertical_align,
        Some(PageVerticalAlign::Center)
    );
    let h0_part = multi.sections()[0].header_refs[0].part_path.clone();
    let h1_part = multi.sections()[1].header_refs[0].part_path.clone();
    assert_ne!(h0_part, h1_part);

    // Delete section 0's break: section 1 keeps its own Beta header, and section 0's unique Alpha
    // header part is reclaimed by orphan_gc while the PNG (still referenced by Beta header) stays!
    let merged = apply(
        &multi,
        &[DocEdit::DeleteSectionBreak { section_index: 0 }],
        &opts,
    );
    assert_eq!(merged.sections().len(), 2);
    assert!(merged.read_part_bytes(&h0_part).is_err());
    assert!(merged.read_part_bytes(&h1_part).is_ok());
    assert!(merged.read_part_bytes("word/media/image1.png").is_ok());
}
