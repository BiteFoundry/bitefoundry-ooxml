//! v0.4.0: highlight, superscript / subscript, paragraph spacing and indentation (read, inherit,
//! write in schema order), batch-wide Track Changes and document statistics. Fixtures are shared
//! with `bitefoundry-opc` and only read.

use bitefoundry_docx::{
    DocEdit, DocStats, DocTarget, DocxDocument, DocxError, EditOptions, EditOutcome, GetContent,
    InlineSegment, ParagraphAlign, ParagraphData, ParagraphIndent, ParagraphSpacing, RevisionKind,
    StyledRunInput, VertAlign,
};
use bitefoundry_opc::{OpcConfig, OpcPackage, PackagePatch};
use std::path::{Path, PathBuf};

const DOC: &str = "word/document.xml";
const NS: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
/// The attributes every revision of [`opts`] carries after its `w:id`.
const BY: &str = r#"w:author="박편집" w:date="2026-12-06T00:00:00Z""#;

fn fixture() -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).join("../bitefoundry-opc/tests/fixtures/contract_kr.docx")
}

fn document(inner: &str) -> String {
    format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {NS}><w:body>{inner}<w:sectPr/></w:body></w:document>"#
    )
}

/// `contract_kr.docx` with parts replaced.
fn synth(parts: &[(&str, &[u8])]) -> DocxDocument {
    let package = OpcPackage::open(fixture()).unwrap();
    let mut patch = PackagePatch::default();
    for (name, bytes) in parts {
        patch.replace(*name, bytes.to_vec());
    }
    open_bytes(package.save_patched_to_bytes(&patch).unwrap())
}

fn synth_doc(inner: &str) -> DocxDocument {
    synth(&[(DOC, document(inner).as_bytes())])
}

fn open_bytes(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

fn para(doc: &DocxDocument, path: &str) -> ParagraphData {
    match doc.get(&DocTarget::parse(path).unwrap()).unwrap() {
        GetContent::Paragraph(p) => p,
        other => panic!("{path}: {other:?}"),
    }
}

fn run(text: &str) -> StyledRunInput {
    StyledRunInput {
        text: text.to_string(),
        ..StyledRunInput::default()
    }
}

/// The paragraph's plain text segments as edit input, exactly as read.
fn echo(p: &ParagraphData) -> Vec<StyledRunInput> {
    let runs = p.segments.iter().filter_map(|s| match s {
        InlineSegment::Text {
            text,
            bold,
            italic,
            underline,
            strike,
            font,
            font_size_half_pt,
            color,
            highlight,
            vert_align,
            hyperlink,
            shading,
            caps,
            small_caps,
            ..
        } => Some(StyledRunInput {
            text: text.clone(),
            bold: *bold,
            italic: *italic,
            underline: *underline,
            strike: *strike,
            font: font.clone(),
            font_size_half_pt: *font_size_half_pt,
            color: color.clone(),
            highlight: highlight.clone(),
            vert_align: *vert_align,
            hyperlink: hyperlink.clone(),
            shading: shading.clone(),
            caps: *caps,
            small_caps: *small_caps,
            char_style: None,
            underline_style: None,
            double_strike: None,
            letter_spacing_twips: None,
            east_asia_font: None,
        }),
        _ => None,
    });
    runs.collect()
}

fn set(path: &str, runs: Vec<StyledRunInput>) -> DocEdit {
    DocEdit::SetParagraph {
        path: path.to_string(),
        runs,
        align: None,
        spacing: None,
        indent: None,
        page_break_before: None,
        edit_hyperlinks: false,
        preserve_base_style: true,
    }
}

fn opts(track_all_changes: bool) -> EditOptions {
    EditOptions {
        author: "박편집".to_string(),
        timestamp_utc: Some("2026-12-06T00:00:00Z".to_string()),
        strip_signatures: false,
        track_all_changes,
        force_unprotect: false,
    }
}

/// Applies `edits`; returns the new main part, the reopened document and the outcome.
fn apply(
    doc: &DocxDocument,
    edits: &[DocEdit],
    track: bool,
) -> (String, DocxDocument, EditOutcome) {
    let (bytes, outcome) = doc.apply_edits_bytes(edits, &opts(track)).unwrap();
    assert_eq!(outcome.applied, edits.len());
    let out = open_bytes(bytes);
    let xml = String::from_utf8(out.read_part_bytes(doc.main_part()).unwrap()).unwrap();
    (xml, out, outcome)
}

/// The n-th (1-based) `<w:p ...>...</w:p>` of a main part without nested paragraphs.
fn p_xml(xml: &str, n: usize) -> &str {
    let tag = |at: &usize| xml[at + 4..].starts_with(['>', ' ']);
    let mut starts = xml.match_indices("<w:p").map(|m| m.0).filter(tag);
    let start = starts.nth(n - 1).unwrap();
    &xml[start..start + xml[start..].find("</w:p>").unwrap() + 6]
}

/// Every `w:id` in document order.
fn ids(xml: &str) -> Vec<u64> {
    let found = xml.split("w:id=\"").skip(1);
    found
        .map(|s| s[..s.find('"').unwrap()].parse().unwrap())
        .collect()
}

fn look(p: &ParagraphData, i: usize) -> (Option<String>, Option<VertAlign>) {
    match &p.segments[i] {
        InlineSegment::Text {
            highlight,
            vert_align,
            ..
        } => (highlight.clone(), *vert_align),
        other => panic!("{other:?}"),
    }
}

fn spacing(
    before: Option<u32>,
    after: Option<u32>,
    line: Option<u32>,
    rule: Option<&str>,
) -> ParagraphSpacing {
    ParagraphSpacing {
        before_twips: before,
        after_twips: after,
        line,
        line_rule: rule.map(str::to_string),
    }
}

fn indent(
    left: Option<i32>,
    right: Option<i32>,
    first: Option<u32>,
    hanging: Option<u32>,
) -> ParagraphIndent {
    ParagraphIndent {
        left_twips: left,
        right_twips: right,
        first_line_twips: first,
        hanging_twips: hanging,
    }
}

// ---- 1. reading and inheritance ----

#[test]
fn highlight_vert_align_spacing_and_indent_inherit_from_styles_and_doc_defaults() {
    let styles = format!(
        r#"<?xml version="1.0"?><w:styles {NS}><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="20"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Base"><w:pPr><w:spacing w:before="120"/><w:ind w:left="720" w:hanging="360"/></w:pPr><w:rPr><w:spacing w:val="20"/><w:highlight w:val="yellow"/><w:vertAlign w:val="superscript"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Child"><w:basedOn w:val="Base"/><w:pPr><w:ind w:firstLine="200"/></w:pPr><w:rPr><w:vertAlign w:val="baseline"/></w:rPr></w:style><w:style w:type="table" w:styleId="Grid"><w:pPr><w:spacing w:before="999"/></w:pPr></w:style></w:styles>"#
    );
    let body = r#"<w:p><w:pPr><w:pStyle w:val="Child"/><w:spacing w:after="0"/></w:pPr><w:r><w:t>a</w:t></w:r><w:r><w:rPr><w:highlight w:val="none"/><w:vertAlign w:val="subscript"/></w:rPr><w:t>b</w:t></w:r><w:r><w:rPr><w:spacing w:val="40"/><w:highlight w:val="darkCyan"/></w:rPr><w:t>c</w:t></w:r></w:p><w:p><w:r><w:t>plain</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val="Base"/><w:ind w:start="100" w:end="-50" w:hanging="30"/></w:pPr><w:r><w:t>d</w:t></w:r></w:p>"#;
    let doc = synth(&[
        ("word/styles.xml", styles.as_bytes()),
        (DOC, document(body).as_bytes()),
    ]);

    let p1 = para(&doc, "/body/p[1]");
    assert_eq!(
        look(&p1, 0),
        (Some("yellow".into()), None),
        "baseline is no alignment"
    );
    assert_eq!(
        look(&p1, 1),
        (None, Some(VertAlign::Subscript)),
        "none clears the highlight"
    );
    assert_eq!(look(&p1, 2), (Some("darkCyan".into()), None));
    assert_eq!(
        p1.spacing,
        Some(spacing(Some(120), Some(0), Some(259), Some("auto"))),
        "direct after, Base before, docDefaults line; character spacing is not paragraph spacing"
    );
    assert_eq!(
        p1.indent,
        Some(indent(Some(720), None, Some(200), None)),
        "Child's first-line indent replaces Base's hanging indent"
    );

    let p2 = para(&doc, "/body/p[2]");
    assert_eq!(
        p2.spacing,
        Some(spacing(None, Some(160), Some(259), Some("auto")))
    );
    assert_eq!(p2.indent, None);
    assert_eq!(look(&p2, 0), (None, None));

    let p3 = para(&doc, "/body/p[3]");
    assert_eq!(
        p3.indent,
        Some(indent(Some(100), Some(-50), None, Some(30)))
    );
    assert_eq!(
        look(&p3, 0),
        (Some("yellow".into()), Some(VertAlign::Superscript))
    );
}

// ---- 2. writing in schema order ----

#[test]
fn run_and_paragraph_properties_are_written_in_schema_order_and_read_back() {
    let doc = synth_doc(
        r#"<w:p><w:pPr><w:keepNext/><w:jc w:val="left"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:t>x</w:t></w:r></w:p><w:p><w:r><w:t>y</w:t></w:r></w:p><w:p><w:pPr><w:ind w:left="1"/></w:pPr><w:r><w:t>z</w:t></w:r></w:p>"#,
    );
    let full = StyledRunInput {
        bold: true,
        italic: true,
        underline: true,
        strike: true,
        font: Some("Arial".into()),
        font_size_half_pt: Some(30),
        color: Some("ff0000".into()),
        highlight: Some("yellow".into()),
        vert_align: Some(VertAlign::Superscript),
        ..run("x")
    };
    let sub = StyledRunInput {
        vert_align: Some(VertAlign::Subscript),
        ..run("y")
    };
    let (sp, ind) = (
        spacing(Some(120), Some(240), Some(360), Some("auto")),
        indent(Some(720), Some(-20), Some(360), None),
    );
    let edits = [
        DocEdit::SetParagraph {
            path: "/body/p[1]".into(),
            runs: vec![full],
            align: Some(ParagraphAlign::Center),
            spacing: Some(sp.clone()),
            indent: Some(ind.clone()),
            page_break_before: None,
            edit_hyperlinks: false,
            preserve_base_style: false,
        },
        DocEdit::SetParagraph {
            path: "/body/p[2]".into(),
            runs: vec![sub],
            align: None,
            spacing: None,
            indent: Some(indent(None, None, None, Some(200))),
            page_break_before: None,
            edit_hyperlinks: false,
            preserve_base_style: false,
        },
        DocEdit::SetParagraph {
            path: "/body/p[3]".into(),
            runs: vec![run("z")],
            align: None,
            spacing: Some(spacing(Some(10), None, None, None)),
            indent: Some(indent(Some(2), None, None, None)),
            page_break_before: None,
            edit_hyperlinks: false,
            preserve_base_style: true,
        },
    ];
    let (xml, out, outcome) = apply(&doc, &edits, false);
    assert_eq!(outcome.tracked_revisions_added, 0);
    assert_eq!(
        p_xml(&xml, 1),
        r#"<w:p><w:pPr><w:keepNext/><w:spacing w:before="120" w:after="240" w:line="360" w:lineRule="auto"/><w:ind w:left="720" w:right="-20" w:firstLine="360"/><w:jc w:val="center"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="Arial"/><w:b/><w:i/><w:strike/><w:color w:val="FF0000"/><w:sz w:val="30"/><w:szCs w:val="30"/><w:highlight w:val="yellow"/><w:u w:val="single"/><w:vertAlign w:val="superscript"/></w:rPr><w:t xml:space="preserve">x</w:t></w:r></w:p>"#
    );
    assert_eq!(
        p_xml(&xml, 2),
        r#"<w:p><w:pPr><w:ind w:hanging="200"/></w:pPr><w:r><w:rPr><w:vertAlign w:val="subscript"/></w:rPr><w:t xml:space="preserve">y</w:t></w:r></w:p>"#
    );
    assert_eq!(
        p_xml(&xml, 3),
        r#"<w:p><w:pPr><w:spacing w:before="10"/><w:ind w:left="2"/></w:pPr><w:r><w:t>z</w:t></w:r></w:p>"#,
        "a new spacing goes right before the replaced indent"
    );
    let p1 = para(&out, "/body/p[1]");
    assert_eq!(
        (p1.spacing.clone(), p1.indent.clone()),
        (Some(sp), Some(ind))
    );
    assert_eq!(p1.align, ParagraphAlign::Center);
    assert_eq!(
        look(&p1, 0),
        (Some("yellow".into()), Some(VertAlign::Superscript))
    );
    assert_eq!(
        look(&para(&out, "/body/p[2]"), 0),
        (None, Some(VertAlign::Subscript))
    );

    // `None` keeps what is there, an all-`None` value removes it, and a set value replaces it
    let edits = [
        DocEdit::SetParagraph {
            path: "/body/p[1]".into(),
            runs: echo(&p1),
            align: None,
            spacing: Some(ParagraphSpacing::default()),
            indent: None,
            page_break_before: None,
            edit_hyperlinks: false,
            preserve_base_style: true,
        },
        DocEdit::SetParagraph {
            path: "/body/p[3]".into(),
            runs: vec![run("z")],
            align: Some(ParagraphAlign::Right),
            spacing: None,
            indent: Some(ParagraphIndent::default()),
            page_break_before: None,
            edit_hyperlinks: false,
            preserve_base_style: true,
        },
    ];
    let (xml, out, _) = apply(&out, &edits, false);
    let ppr = |n: usize| {
        let p = p_xml(&xml, n);
        &p[5..p.find("</w:pPr>").unwrap()]
    };
    assert_eq!(
        ppr(1),
        r#"<w:pPr><w:keepNext/><w:ind w:left="720" w:right="-20" w:firstLine="360"/><w:jc w:val="center"/><w:rPr><w:b/></w:rPr>"#
    );
    assert_eq!(
        ppr(3),
        r#"<w:pPr><w:spacing w:before="10"/><w:jc w:val="right"/>"#
    );
    assert!(p_xml(&xml, 1).contains(r#"<w:u w:val="single"/><w:vertAlign w:val="superscript"/></w:rPr><w:t xml:space="preserve">x</w:t>"#));
    assert_eq!(para(&out, "/body/p[3]").indent, None);
}

#[test]
fn formatting_only_edit_leaves_untouched_runs_and_anchors_as_they_are() {
    let bold = r#"<w:r><w:rPr><w:b/><w:noProof/></w:rPr><w:t>굵게</w:t></w:r>"#;
    let marked = r#"<w:r><w:rPr><w:highlight w:val="cyan"/><w:vertAlign w:val="subscript"/><w:lang w:val="en-US"/></w:rPr><w:t>2</w:t></w:r>"#;
    let anchors = r#"<w:bookmarkStart w:id="4" w:name="조항"/><w:commentRangeStart w:id="0"/>"#;
    let doc = synth_doc(&format!(
        r#"<w:p>{anchors}{bold}<w:bookmarkEnd w:id="4"/>{marked}<w:r><w:t>보통</w:t></w:r></w:p>"#
    ));
    let before = para(&doc, "/body/p[1]");
    assert_eq!(
        look(&before, 1),
        (Some("cyan".into()), Some(VertAlign::Subscript))
    );
    let mut runs = echo(&before);
    runs[2].highlight = Some("green".into());
    runs[2].vert_align = Some(VertAlign::Superscript);
    let edit = DocEdit::SetParagraph {
        path: "/body/p[1]".into(),
        runs,
        align: None,
        spacing: Some(spacing(None, Some(80), None, None)),
        indent: Some(indent(None, None, Some(400), None)),
        page_break_before: None,
        edit_hyperlinks: false,
        preserve_base_style: true,
    };
    let (xml, out, outcome) = apply(&doc, &[edit], false);
    assert_eq!(
        p_xml(&xml, 1),
        format!(
            r#"<w:p><w:pPr><w:spacing w:after="80"/><w:ind w:firstLine="400"/></w:pPr>{anchors}{bold}<w:bookmarkEnd w:id="4"/>{marked}<w:r><w:rPr><w:rFonts w:ascii="맑은 고딕" w:hAnsi="맑은 고딕" w:eastAsia="맑은 고딕"/><w:highlight w:val="green"/><w:vertAlign w:val="superscript"/></w:rPr><w:t xml:space="preserve">보통</w:t></w:r></w:p>"#
        )
    );
    assert_eq!(outcome.tracked_revisions_added, 0);
    let after = para(&out, "/body/p[1]");
    assert_eq!(after.text, before.text);
    assert_eq!(after.bookmark_names, ["조항"]);
    assert_eq!(
        look(&after, 2),
        (Some("green".into()), Some(VertAlign::Superscript))
    );
}

// ---- 3. validation ----

#[test]
fn unknown_highlight_or_line_rule_is_refused_and_nothing_is_written() {
    let doc = synth_doc(r#"<w:p><w:r><w:t>x</w:t></w:r></w:p>"#);
    let highlighted = |name: &str| {
        let highlight = Some(name.to_string());
        set(
            "/body/p[1]",
            vec![StyledRunInput {
                highlight,
                ..run("x")
            }],
        )
    };
    let ruled = |rule: &str| DocEdit::SetParagraph {
        path: "/body/p[1]".into(),
        runs: vec![run("x")],
        align: None,
        spacing: Some(spacing(None, None, Some(240), Some(rule))),
        indent: None,
        page_break_before: None,
        edit_hyperlinks: false,
        preserve_base_style: true,
    };
    let dir = Path::new(env!("CARGO_TARGET_TMPDIR")).join("docx_edit_21");
    std::fs::create_dir_all(&dir).unwrap();
    let dst = dir.join("refused.docx");
    let _ = std::fs::remove_file(&dst);
    for edit in [highlighted("pink"), highlighted("Yellow"), ruled("double")] {
        let err = doc
            .apply_edits_save(&dst, &[edit], &opts(false))
            .unwrap_err();
        assert!(matches!(err, DocxError::InvalidEdit(_)), "{err:?}");
        assert!(!dst.exists());
    }
    for rule in ["auto", "exact", "atLeast"] {
        let (xml, _, _) = apply(&doc, &[ruled(rule)], false);
        assert!(xml.contains(&format!(r#"<w:spacing w:line="240" w:lineRule="{rule}"/>"#)));
    }
    let (xml, _, _) = apply(&doc, &[highlighted("darkYellow")], false);
    assert!(xml.contains(r#"<w:highlight w:val="darkYellow"/>"#));
}

// ---- 4. track all changes ----

#[test]
fn track_all_changes_records_set_insert_and_delete_on_plain_paragraphs() {
    let doc = synth_doc(
        r#"<w:p><w:r><w:t>갑은 을에게 지급한다</w:t></w:r></w:p><w:p><w:r><w:t>둘째</w:t></w:r></w:p>"#,
    );
    let edits = [
        set("/body/p[1]", vec![run("갑은 병에게 지급한다")]),
        DocEdit::InsertParagraphAfter {
            after_path: Some("/body/p[1]".into()),
            runs: vec![run("새 문단")],
            heading_level: None,
            align: None,
            style_id: None,
            list: None,
        },
        DocEdit::DeleteParagraph {
            path: "/body/p[3]".into(),
        },
    ];
    let (xml, out, outcome) = apply(&doc, &edits, true);
    assert_eq!(outcome.tracked_revisions_added, 6);
    assert_eq!(
        ids(&xml),
        [1, 2, 3, 4, 5, 6],
        "unique and rising in document order"
    );
    assert_eq!(outcome.created_paths, ["/body/p[2]"]);
    assert_eq!(outcome.created_para_id_paths, ["/body/p[@paraId=00000001]"]);

    let p1 = p_xml(&xml, 1);
    assert!(p1.contains(&format!(
        r#"<w:ins w:id="1" {BY}><w:r><w:t xml:space="preserve">병</w:t></w:r></w:ins><w:del w:id="2" {BY}><w:r><w:delText xml:space="preserve">을</w:delText></w:r></w:del>"#
    )));
    assert_eq!(
        p_xml(&xml, 2),
        format!(
            r#"<w:p w14:paraId="00000001"><w:pPr><w:rPr><w:ins w:id="3" {BY}/></w:rPr></w:pPr><w:ins w:id="4" {BY}><w:r><w:t xml:space="preserve">새 문단</w:t></w:r></w:ins></w:p>"#
        )
    );
    assert_eq!(
        p_xml(&xml, 3),
        format!(
            r#"<w:p><w:pPr><w:rPr><w:del w:id="5" {BY}/></w:rPr></w:pPr><w:del w:id="6" {BY}><w:r><w:delText xml:space="preserve">둘째</w:delText></w:r></w:del></w:p>"#
        )
    );

    assert_eq!(out.outline().body_paragraph_count, 3);
    assert_eq!(para(&out, "/body/p[1]").text, "갑은 병에게 지급한다");
    let p2 = para(&out, "/body/p[2]");
    assert!(p2.has_revisions && p2.text == "새 문단");
    assert_eq!(p2.para_id.as_deref(), Some("00000001"));
    assert_eq!(para(&out, "/body/p[1]").para_id, None);
    let p3 = para(&out, "/body/p[3]");
    assert!(p3.has_revisions && p3.text.is_empty());
    let found: Vec<_> = out
        .revisions()
        .iter()
        .filter(|r| r.path == "/body/p[3]")
        .collect();
    let seen: Vec<_> = found.iter().map(|r| (r.kind, r.text.as_str())).collect();
    assert_eq!(
        seen,
        [
            (RevisionKind::ParagraphMarkDelete, "¶"),
            (RevisionKind::Delete, "둘째")
        ]
    );
    assert!(found.iter().all(|r| r.author.as_deref() == Some("박편집")));

    // without the option the same batch records nothing and really removes the paragraph
    let (xml, out, outcome) = apply(&doc, &edits, false);
    assert_eq!(outcome.tracked_revisions_added, 0);
    assert_eq!(out.outline().body_paragraph_count, 2);
    assert!(!xml.contains("<w:ins") && !xml.contains("<w:del"));
}

#[test]
fn tracked_paragraph_deletion_keeps_anchors_revisions_and_locked_text_in_place() {
    let bookmark = r#"<w:bookmarkStart w:id="3" w:name="bm"/>"#;
    let deleted = r#"<w:del w:id="9" w:author="a"><w:r><w:delText>다</w:delText></w:r></w:del>"#;
    let link = r#"<w:hyperlink w:anchor="bm"><w:r><w:t>링크</w:t></w:r></w:hyperlink>"#;
    let doc = synth_doc(&format!(
        r#"<w:p><w:pPr><w:jc w:val="center"/><w:rPr><w:ins w:id="7" w:author="a"/><w:b/></w:rPr></w:pPr>{bookmark}<w:r><w:t>가</w:t></w:r><w:bookmarkEnd w:id="3"/><w:ins w:id="8" w:author="a"><w:r><w:t>나</w:t></w:r></w:ins>{deleted}{link}</w:p>"#
    ));
    let edit = DocEdit::DeleteParagraph {
        path: "/body/p[1]".into(),
    };
    let (xml, out, outcome) = apply(&doc, std::slice::from_ref(&edit), true);
    let del = |id: u8, text: &str| {
        format!(
            r#"<w:del w:id="{id}" {BY}><w:r><w:delText xml:space="preserve">{text}</w:delText></w:r></w:del>"#
        )
    };
    assert_eq!(
        p_xml(&xml, 1),
        format!(
            r#"<w:p><w:pPr><w:jc w:val="center"/><w:rPr><w:ins w:id="7" w:author="a"/><w:del w:id="10" {BY}/><w:b/></w:rPr></w:pPr>{bookmark}{}<w:bookmarkEnd w:id="3"/><w:ins w:id="8" w:author="a">{}</w:ins>{deleted}{link}</w:p>"#,
            del(11, "가"),
            del(12, "나")
        )
    );
    assert_eq!(outcome.tracked_revisions_added, 3);
    let p = para(&out, "/body/p[1]");
    assert_eq!(p.text, "링크", "text that cannot be rewritten stays");
    assert_eq!(p.bookmark_names, ["bm"]);

    // deleting it again adds no second paragraph-mark deletion
    let (again, _, outcome) = apply(&out, &[edit], true);
    assert_eq!(outcome.tracked_revisions_added, 0);
    assert_eq!(again, xml);
}

#[test]
fn track_all_changes_applies_to_blank_and_contract_paragraphs_without_revisions() {
    let blank = DocxDocument::create_blank().unwrap();
    let (xml, out, outcome) = apply(&blank, &[set("/body/p[1]", vec![run("제목")])], true);
    assert_eq!(outcome.tracked_revisions_added, 1);
    assert!(xml.contains(r#"<w:r><w:t xml:space="preserve">제목</w:t></w:r></w:ins>"#));
    assert_eq!(para(&out, "/body/p[1]").text, "제목");

    let contract = DocxDocument::open(fixture()).unwrap();
    let p1 = para(&contract, "/body/p[1]");
    assert!(!p1.has_revisions);
    let mut runs = echo(&p1);
    runs[0].text.push_str("추가");
    let edit = set("/body/p[1]", runs);
    let (_, out, outcome) = apply(&contract, std::slice::from_ref(&edit), true);
    assert_eq!(outcome.tracked_revisions_added, 1);
    let new = out.revisions().iter().find(|r| r.text == "추가").unwrap();
    assert_eq!(
        (new.kind, new.path.as_str()),
        (RevisionKind::Insert, "/body/p[1]")
    );
    assert_eq!(out.revisions().len(), contract.revisions().len() + 1);
    assert!(para(&out, "/body/p[1]").has_revisions);
    assert_eq!(
        apply(&contract, &[edit], false).2.tracked_revisions_added,
        0
    );
}

// ---- 5. statistics ----

#[test]
fn stats_count_visible_text_across_body_and_table_cells() {
    let cell = |text: &str| format!("<w:tc><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:tc>");
    let doc = synth_doc(&format!(
        r#"<w:p><w:r><w:t>한글 abc</w:t></w:r></w:p><w:p><w:del w:id="1" w:author="a"><w:r><w:delText>삭제됨 del</w:delText></w:r></w:del><w:r><w:t>{} {}</w:t></w:r></w:p><w:tbl><w:tr>{}{}</w:tr></w:tbl><w:p/>"#,
        '\u{3131}',
        '\u{1100}',
        cell("셀 하나"),
        cell("two words")
    ));
    assert_eq!(
        doc.stats(),
        DocStats {
            paragraphs: 5,
            words: 8,
            chars_with_spaces: 22,
            chars_without_spaces: 18,
            hangul_chars: 7,
            tables: 1,
        }
    );
    let (_, out, _) = apply(&doc, &[set("/body/p[1]", vec![run("한글\tabc 더")])], false);
    let stats = out.stats();
    assert_eq!(
        (
            stats.words,
            stats.chars_with_spaces,
            stats.chars_without_spaces,
            stats.hangul_chars
        ),
        (9, 24, 19, 8)
    );
}
