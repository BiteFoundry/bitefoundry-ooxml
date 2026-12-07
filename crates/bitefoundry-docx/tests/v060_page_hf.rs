//! v0.6.0 sections: `<w:sectPr>` reading, `SetPageSetup`, and header/footer slots.

use bitefoundry_docx::{
    BodyBlock, DocEdit, DocxDocument, EditOptions, HeaderFooterAction, HeaderFooterKind,
    HeaderFooterRef, HeaderFooterSlot, InlineSegment, PageFieldKind, PageMargins, PageNumberStyle,
    PropChange, SectionBreakType, StyledRunInput,
};
use bitefoundry_opc::{OpcConfig, OpcPackage, PackagePatch};

const DOC: &str = "word/document.xml";
const DOC_RELS: &str = "word/_rels/document.xml.rels";
const SETTINGS: &str = "word/settings.xml";
const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const W: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
const R: &str = r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RELS_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml";

/// A package whose `<w:document {root_ns}>` holds `body`, whose main part has the relationships
/// `rels`, and which carries the `extra` parts as written.
fn package(root_ns: &str, body: &str, rels: &str, extra: &[(&str, String)]) -> Vec<u8> {
    let mut overrides = String::new();
    for (name, _) in extra {
        let kind = ["header", "footer", "settings"]
            .into_iter()
            .find(|k| name.starts_with(&format!("word/{k}")));
        if let Some(kind) = kind {
            overrides.push_str(&format!(
                r#"<Override PartName="/{name}" ContentType="{CT}.{kind}+xml"/>"#
            ));
        }
    }
    let types = format!(
        r#"{HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="{CT}.document.main+xml"/>{overrides}</Types>"#
    );
    let root = format!(
        r#"{HEAD}<Relationships xmlns="{RELS_NS}"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>"#
    );
    let rels = format!(r#"{HEAD}<Relationships xmlns="{RELS_NS}">{rels}</Relationships>"#);
    let main = format!("{HEAD}<w:document {root_ns}><w:body>{body}</w:body></w:document>");
    let mut parts: Vec<(&str, &[u8])> = vec![
        ("[Content_Types].xml", types.as_bytes()),
        ("_rels/.rels", root.as_bytes()),
        (DOC_RELS, rels.as_bytes()),
        (DOC, main.as_bytes()),
    ];
    parts.extend(extra.iter().map(|(n, x)| (*n, x.as_bytes())));
    let package = OpcPackage::create(&parts).unwrap();
    package
        .save_patched_to_bytes(&PackagePatch::default())
        .unwrap()
}

fn open(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

fn doc(body: &str, rels: &str, extra: &[(&str, String)]) -> DocxDocument {
    open(package(&format!("{W} {R}"), body, rels, extra))
}

fn apply(doc: &DocxDocument, edit: DocEdit) -> Vec<u8> {
    let (bytes, outcome) = doc
        .apply_edits_bytes(&[edit], &EditOptions::default())
        .unwrap();
    assert_eq!(outcome.applied, 1);
    bytes
}

/// The text of part `name`, or `None` when the package has no such part.
fn part(bytes: &[u8], name: &str) -> Option<String> {
    let package = OpcPackage::from_bytes(bytes.to_vec(), OpcConfig::default()).unwrap();
    package
        .has_part(name)
        .then(|| String::from_utf8(package.read_part(name).unwrap()).unwrap())
}

fn rel(id: &str, kind: &str, target: &str) -> String {
    format!(r#"<Relationship Id="{id}" Type="{REL}/{kind}" Target="{target}"/>"#)
}

fn external(id: &str, url: &str) -> String {
    format!(
        r#"<Relationship Id="{id}" Type="{REL}/hyperlink" Target="{url}" TargetMode="External"/>"#
    )
}

fn header(inner: &str) -> String {
    format!("{HEAD}<w:hdr {W} {R}>{inner}</w:hdr>")
}

fn para(text: &str) -> String {
    format!("<w:p><w:r><w:t>{text}</w:t></w:r></w:p>")
}

fn settings(inner: &str) -> String {
    format!("{HEAD}<w:settings {W}>{inner}</w:settings>")
}

/// The text of every paragraph of a header or footer, joined by `|`.
fn story_text(hf: &HeaderFooterRef) -> String {
    let texts: Vec<&str> = hf
        .blocks
        .iter()
        .filter_map(|b| match b {
            BodyBlock::Paragraph(p) => Some(p.text.as_str()),
            BodyBlock::Table(_) => None,
        })
        .collect();
    texts.join("|")
}

fn segments(hf: &HeaderFooterRef) -> Vec<InlineSegment> {
    let paragraphs = hf.blocks.iter().filter_map(|b| match b {
        BodyBlock::Paragraph(p) => Some(p.segments.clone()),
        BodyBlock::Table(_) => None,
    });
    paragraphs.flatten().collect()
}

fn page_fields(hf: &HeaderFooterRef) -> Vec<PageFieldKind> {
    let field = |s: InlineSegment| match s {
        InlineSegment::PageField { field } => Some(field),
        _ => None,
    };
    segments(hf).into_iter().filter_map(field).collect()
}

/// A `SetPageSetup` that changes only the named fields.
macro_rules! setup {
    ($($field:ident: $value:expr),* $(,)?) => {{
        let mut edit = DocEdit::SetPageSetup {
            section_index: None,
            width_twips: None,
            height_twips: None,
            landscape: None,
            margin_top_twips: None,
            margin_bottom_twips: None,
            margin_left_twips: None,
            margin_right_twips: None,
            margin_header_twips: None,
            margin_footer_twips: None,
            margin_gutter_twips: None,
            different_first_page: None,
            page_num_start: PropChange::Keep,
            page_num_fmt: PropChange::Keep,
        };
        if let DocEdit::SetPageSetup { $($field,)* .. } = &mut edit {
            $(*$field = $value;)*
        }
        edit
    }};
}

fn set_hf(
    section_index: Option<usize>,
    kind: HeaderFooterKind,
    slot: HeaderFooterSlot,
    action: HeaderFooterAction,
) -> DocEdit {
    DocEdit::SetHeaderFooter {
        section_index,
        kind,
        slot,
        action,
    }
}

fn set_text(text: &str, page_numbers: Option<PageNumberStyle>) -> HeaderFooterAction {
    let text_runs = if text.is_empty() {
        Vec::new()
    } else {
        vec![StyledRunInput {
            text: text.to_string(),
            ..StyledRunInput::default()
        }]
    };
    HeaderFooterAction::Set {
        text_runs,
        align: None,
        page_numbers,
    }
}

/// Two sections that both show `word/header1.xml` ("shared") as their default header.
fn shared_header_doc(root_ns: &str) -> DocxDocument {
    let reference = r#"<w:headerReference w:type="default" r:id="rId5"/>"#;
    let body = format!(
        "<w:p><w:pPr><w:sectPr>{reference}</w:sectPr></w:pPr><w:r><w:t>one</w:t></w:r></w:p>{}<w:sectPr>{reference}</w:sectPr>",
        para("two")
    );
    open(package(
        root_ns,
        &body,
        &rel("rId5", "header", "header1.xml"),
        &[("word/header1.xml", header(&para("shared")))],
    ))
}

// ---- reading ----

#[test]
fn reads_paragraph_level_and_final_sections() {
    let first = r#"<w:sectPr><w:footerReference w:type="first" r:id="rId8"/><w:type w:val="continuous"/><w:pgSz w:w="15840" w:h="12240" w:orient="landscape" w:code="1"/><w:pgMar w:top="-720" w:right="1000" w:bottom="-300" w:left="1100" w:header="500" w:footer="600" w:gutter="50"/><w:pgNumType w:fmt="lowerRoman" w:start="3"/><w:titlePg/></w:sectPr>"#;
    // a <w:sectPr> in a table-cell paragraph or inside <w:sectPrChange> defines no section
    let in_cell = r#"<w:tbl><w:tr><w:tc><w:p><w:pPr><w:sectPr><w:pgSz w:w="1" w:h="2"/></w:sectPr></w:pPr></w:p></w:tc></w:tr></w:tbl>"#;
    let last = r#"<w:sectPr><w:type w:val="oddPage"/><w:titlePg w:val="0"/><w:sectPrChange w:id="9" w:author="a"><w:sectPr><w:pgSz w:w="3" w:h="4"/></w:sectPr></w:sectPrChange></w:sectPr>"#;
    let body = format!(
        "<w:p><w:pPr>{first}</w:pPr><w:r><w:t>one</w:t></w:r></w:p>{in_cell}{}{last}",
        para("two")
    );
    let doc = doc(
        &body,
        &rel("rId7", "settings", "settings.xml"),
        &[(SETTINGS, settings("<w:evenAndOddHeaders/>"))],
    );

    let sections = doc.sections();
    assert_eq!(sections.len(), 2);
    let s = &sections[0];
    assert_eq!(s.end_para_path.as_deref(), Some("/body/p[1]"));
    assert_eq!(s.break_type, SectionBreakType::Continuous);
    assert_eq!((s.width_twips, s.height_twips), (15840, 12240));
    assert!(s.landscape);
    assert_eq!(s.paper_code, Some(1));
    let margins = PageMargins {
        top_twips: -720,
        bottom_twips: -300,
        left_twips: 1100,
        right_twips: 1000,
        header_twips: 500,
        footer_twips: 600,
        gutter_twips: 50,
    };
    assert_eq!(s.margins, margins);
    assert!(s.different_first_page);
    assert_eq!(s.page_num_start, Some(3));
    assert_eq!(s.page_num_fmt.as_deref(), Some("lowerRoman"));
    assert_eq!(s.footer_refs.len(), 1);
    assert_eq!(s.footer_refs[0].slot, HeaderFooterSlot::First);
    assert_eq!(s.footer_refs[0].rel_id, "rId8");

    let s = &sections[1];
    assert_eq!(s.end_para_path, None);
    assert_eq!(s.break_type, SectionBreakType::OddPage);
    assert_eq!((s.width_twips, s.height_twips), (11906, 16838));
    assert_eq!(s.margins, PageMargins::default());
    assert!(!s.different_first_page);
    assert_eq!(doc.page_setup(), s);
    assert!(doc.even_and_odd_headers());
}

#[test]
fn a_document_without_sect_pr_has_one_default_section() {
    for off in ["", r#"<w:evenAndOddHeaders w:val="false"/>"#] {
        let doc = doc(
            &para("only"),
            &rel("rId7", "settings", "settings.xml"),
            &[(SETTINGS, settings(off))],
        );
        assert_eq!(doc.sections().len(), 1);
        assert_eq!(doc.sections()[0].end_para_path, None);
        assert_eq!(doc.page_setup().width_twips, 11906);
        assert!(!doc.even_and_odd_headers());
    }
}

#[test]
fn a_bom_before_the_main_part_does_not_shift_sections() {
    let sect = r#"<w:sectPr><w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/></w:sectPr>"#;
    let plain = package(
        &format!("{W} {R}"),
        &format!("{}{sect}", para("x")),
        "",
        &[],
    );
    let with_bom = [&[0xEF, 0xBB, 0xBF], part(&plain, DOC).unwrap().as_bytes()].concat();
    let mut patch = PackagePatch::default();
    patch.replace(DOC, with_bom);
    let package = OpcPackage::from_bytes(plain, OpcConfig::default()).unwrap();
    let doc = open(package.save_patched_to_bytes(&patch).unwrap());
    assert!(doc.page_setup().landscape);

    let bytes = apply(&doc, setup!(landscape: Some(false)));
    let xml = part(&bytes, DOC).unwrap();
    assert!(xml.starts_with('\u{feff}'));
    assert!(xml.contains(r#"<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>"#));
}

// ---- SetPageSetup ----

const KEPT: [&str; 4] = [
    r#"<w:headerReference w:type="default" r:id="rId9"/>"#,
    r#"<w:cols w:space="708"/>"#,
    r#"<w:docGrid w:linePitch="360"/>"#,
    r#"<w:sectPrChange w:id="4" w:author="a"><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:sectPrChange>"#,
];

fn rich_sect_pr() -> String {
    format!(
        r#"<w:sectPr w:rsidR="00AB12CD">{}<w:pgSz w:w="11906" w:h="16838" w:code="9"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/><w:pgNumType w:fmt="decimal" w:start="5" w:chapStyle="1"/>{}{}{}</w:sectPr>"#,
        KEPT[0], KEPT[1], KEPT[2], KEPT[3]
    )
}

#[test]
fn set_page_setup_patches_only_what_changed() {
    let doc = doc(&format!("{}{}", para("x"), rich_sect_pr()), "", &[]);
    let bytes = apply(
        &doc,
        setup!(
            landscape: Some(true),
            margin_top_twips: Some(-200),
            margin_left_twips: Some(2000),
            page_num_start: PropChange::Set(7),
        ),
    );
    let xml = part(&bytes, DOC).unwrap();
    assert!(xml.contains(r#"<w:sectPr w:rsidR="00AB12CD">"#));
    assert!(xml.contains(r#"<w:pgSz w:w="16838" w:h="11906" w:code="9" w:orient="landscape"/>"#));
    assert!(xml.contains(r#"<w:pgMar w:top="-200" w:right="1440" w:bottom="1440" w:left="2000" w:header="708" w:footer="708" w:gutter="0"/>"#));
    assert!(xml.contains(r#"<w:pgNumType w:fmt="decimal" w:start="7" w:chapStyle="1"/>"#));
    for kept in KEPT {
        assert!(xml.contains(kept), "{kept} was not preserved");
    }
    let doc = open(bytes);
    let s = doc.page_setup();
    assert!(s.landscape);
    assert_eq!((s.width_twips, s.height_twips), (16838, 11906));
    assert_eq!(s.paper_code, Some(9));
    assert_eq!((s.margins.top_twips, s.margins.left_twips), (-200, 2000));
    assert_eq!(s.page_num_start, Some(7));

    let bytes = apply(
        &doc,
        setup!(
            landscape: Some(false),
            different_first_page: Some(true),
            page_num_start: PropChange::Clear,
            page_num_fmt: PropChange::Clear,
        ),
    );
    let xml = part(&bytes, DOC).unwrap();
    assert!(xml.contains(r#"<w:pgSz w:w="11906" w:h="16838" w:code="9"/>"#));
    assert!(xml.contains(r#"<w:pgNumType w:chapStyle="1"/>"#));
    assert!(xml.contains(r#"<w:cols w:space="708"/><w:titlePg/><w:docGrid w:linePitch="360"/>"#));
    for kept in KEPT {
        assert!(xml.contains(kept), "{kept} was not preserved");
    }

    let doc = open(bytes);
    let bytes = apply(
        &doc,
        setup!(
            width_twips: Some(5000),
            different_first_page: Some(false),
            page_num_fmt: PropChange::Set("upperRoman".into()),
        ),
    );
    let xml = part(&bytes, DOC).unwrap();
    assert!(xml.contains(r#"<w:pgSz w:w="5000" w:h="16838" w:code="9"/>"#));
    assert!(xml.contains(r#"<w:pgNumType w:chapStyle="1" w:fmt="upperRoman"/>"#));
    assert!(!xml.contains("titlePg"));
}

#[test]
fn set_page_setup_drops_an_emptied_page_num_type_and_keeps_bytes_when_nothing_is_asked() {
    let sect = r#"<w:sectPr><w:pgNumType w:start="2"/><w:cols w:space="708"/></w:sectPr>"#;
    let doc = doc(&format!("{}{sect}", para("x")), "", &[]);
    let before = part(&apply(&doc, setup!()), DOC).unwrap();
    assert!(before.contains(sect));

    let bytes = apply(&doc, setup!(page_num_start: PropChange::Clear));
    let xml = part(&bytes, DOC).unwrap();
    assert!(xml.contains(r#"<w:sectPr><w:cols w:space="708"/></w:sectPr>"#));
}

#[test]
fn set_page_setup_targets_one_section_and_creates_a_missing_final_sect_pr() {
    let body = format!(
        r#"<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr></w:p>{}"#,
        para("two")
    );
    let doc = doc(&body, "", &[]);
    assert_eq!(doc.sections().len(), 2);

    let bytes = apply(&doc, setup!(margin_top_twips: Some(100)));
    let xml = part(&bytes, DOC).unwrap();
    assert!(xml.contains(r#"<w:sectPr><w:pgMar w:top="100" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body>"#));
    assert!(
        xml.contains(r#"<w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr>"#)
    );

    let bytes = apply(&doc, setup!(section_index: Some(0), landscape: Some(true)));
    let reopened = open(bytes);
    assert!(reopened.sections()[0].landscape);
    assert!(!reopened.sections()[1].landscape);

    let too_far = setup!(section_index: Some(2), landscape: Some(true));
    assert!(doc
        .apply_edits_bytes(&[too_far], &EditOptions::default())
        .is_err());
}

// ---- SetHeaderFooter ----

#[test]
fn set_on_a_section_sharing_a_header_writes_a_new_part() {
    let doc = shared_header_doc(&format!("{W} {R}"));
    let original = part(&apply(&doc, setup!()), "word/header1.xml").unwrap();
    let bytes = apply(
        &doc,
        set_hf(
            Some(1),
            HeaderFooterKind::Header,
            HeaderFooterSlot::Default,
            set_text("new", None),
        ),
    );
    assert_eq!(part(&bytes, "word/header1.xml").unwrap(), original);
    let types = part(&bytes, "[Content_Types].xml").unwrap();
    assert!(types.contains(&format!(
        r#"<Override PartName="/word/header2.xml" ContentType="{CT}.header+xml"/>"#
    )));

    let doc = open(bytes);
    let [first, second] = doc.sections() else {
        panic!("expected two sections");
    };
    assert_eq!(first.header_refs.len(), 1);
    assert_eq!(first.header_refs[0].part_path, "word/header1.xml");
    assert_eq!(story_text(&first.header_refs[0]), "shared");
    assert_eq!(second.header_refs.len(), 1);
    assert_eq!(second.header_refs[0].part_path, "word/header2.xml");
    assert_eq!(story_text(&second.header_refs[0]), "new");
}

#[test]
fn clear_blanks_a_later_section_while_inherit_drops_its_reference() {
    let doc = shared_header_doc(&format!("{W} {R}"));
    let edit = |section, action| {
        let (kind, slot) = (HeaderFooterKind::Header, HeaderFooterSlot::Default);
        apply(&doc, set_hf(section, kind, slot, action))
    };

    let cleared = open(edit(Some(1), HeaderFooterAction::Clear));
    let [first, second] = cleared.sections() else {
        panic!("expected two sections");
    };
    assert_eq!(story_text(&first.header_refs[0]), "shared");
    assert_eq!(second.header_refs.len(), 1);
    assert_eq!(second.header_refs[0].part_path, "word/header2.xml");
    assert_eq!(story_text(&second.header_refs[0]), "");

    let bytes = edit(None, HeaderFooterAction::Inherit);
    assert_eq!(part(&bytes, "word/header2.xml"), None);
    let inherited = open(bytes);
    assert_eq!(inherited.sections()[0].header_refs.len(), 1);
    assert!(inherited.sections()[1].header_refs.is_empty());
    let xml = part(&edit(None, HeaderFooterAction::Inherit), DOC).unwrap();
    assert!(xml.ends_with("<w:sectPr></w:sectPr></w:body></w:document>"));

    // the first section inherits from nothing, so clearing it just removes the reference
    let bytes = edit(Some(0), HeaderFooterAction::Clear);
    assert_eq!(part(&bytes, "word/header2.xml"), None);
    let cleared = open(bytes);
    assert!(cleared.sections()[0].header_refs.is_empty());
    assert_eq!(cleared.sections()[1].header_refs.len(), 1);
}

#[test]
fn references_are_matched_by_tag_and_type() {
    let doc = shared_header_doc(&format!("{W} {R}"));
    let footer = set_hf(
        Some(0),
        HeaderFooterKind::Footer,
        HeaderFooterSlot::Default,
        set_text("foot", None),
    );
    let doc = open(apply(&doc, footer));
    let first = set_hf(
        Some(0),
        HeaderFooterKind::Header,
        HeaderFooterSlot::First,
        set_text("cover", None),
    );
    let bytes = apply(&doc, first);
    let xml = part(&bytes, DOC).unwrap();
    // schema order: every headerReference, then every footerReference, then the rest
    assert!(xml.contains(
        r#"<w:sectPr><w:headerReference w:type="default" r:id="rId5"/><w:headerReference w:type="first" r:id="rId2"/><w:footerReference w:type="default" r:id="rId1"/><w:titlePg/></w:sectPr>"#
    ));

    let doc = open(bytes);
    let [first, second] = doc.sections() else {
        panic!("expected two sections");
    };
    let slots: Vec<_> = first.header_refs.iter().map(|h| h.slot).collect();
    assert_eq!(slots, [HeaderFooterSlot::Default, HeaderFooterSlot::First]);
    assert_eq!(story_text(&first.header_refs[0]), "shared");
    assert_eq!(story_text(&first.header_refs[1]), "cover");
    assert_eq!(story_text(&first.footer_refs[0]), "foot");
    assert_eq!(first.footer_refs[0].part_path, "word/footer1.xml");
    // titlePg is local to the section that got the first-page header
    assert!(first.different_first_page);
    assert!(!second.different_first_page);
    assert!(second.footer_refs.is_empty());
}

#[test]
fn even_slot_turns_on_even_and_odd_headers_and_declares_the_r_prefix() {
    // no settings part, no xmlns:r on the root, and no final <w:sectPr>
    let bare = open(package(W, &para("x"), "", &[]));
    assert!(!bare.even_and_odd_headers());
    let even = |action| {
        set_hf(
            None,
            HeaderFooterKind::Footer,
            HeaderFooterSlot::Even,
            action,
        )
    };
    let bytes = apply(
        &bare,
        even(set_text("Draft", Some(PageNumberStyle::PageOfTotal))),
    );
    let xml = part(&bytes, DOC).unwrap();
    assert!(xml.contains(&format!("<w:document {W} {R}>")));
    assert!(xml.contains(
        r#"<w:sectPr><w:footerReference w:type="even" r:id="rId1"/></w:sectPr></w:body>"#
    ));
    assert!(part(&bytes, SETTINGS)
        .unwrap()
        .contains("<w:evenAndOddHeaders/>"));

    let reopened = open(bytes);
    assert!(reopened.even_and_odd_headers());
    let footer = &reopened.page_setup().footer_refs[0];
    assert_eq!(footer.slot, HeaderFooterSlot::Even);
    assert_eq!(story_text(footer), "Draft Page  of ");
    assert_eq!(
        page_fields(footer),
        [PageFieldKind::Page, PageFieldKind::NumPages]
    );

    // an existing settings part: an explicit "off" is replaced, a missing element goes in order
    let cases = [
        r#"<w:zoom w:percent="100"/><w:evenAndOddHeaders w:val="0"/><w:compat/>"#,
        r#"<w:zoom w:percent="100"/><w:compat/>"#,
    ];
    for inner in cases {
        let doc = doc(
            &para("x"),
            &rel("rId7", "settings", "settings.xml"),
            &[(SETTINGS, settings(inner))],
        );
        let bytes = apply(&doc, even(set_text("", Some(PageNumberStyle::PlainCenter))));
        assert!(part(&bytes, SETTINGS)
            .unwrap()
            .contains(r#"<w:zoom w:percent="100"/><w:evenAndOddHeaders/><w:compat/>"#));
        let doc = open(bytes);
        assert!(doc.even_and_odd_headers());
        let footer = &doc.page_setup().footer_refs[0];
        assert_eq!(page_fields(footer), [PageFieldKind::Page]);
        assert_eq!(story_text(footer), "");
        let footer_xml = part(&apply(&doc, setup!()), &footer.part_path).unwrap();
        assert!(footer_xml.contains(r#"<w:pPr><w:jc w:val="center"/></w:pPr>"#));
    }
}

// ---- header/footer stories ----

fn complex_field(instr_runs: &[&str], cached: &str) -> String {
    let instr: String = instr_runs
        .iter()
        .map(|i| format!(r#"<w:r><w:instrText xml:space="preserve">{i}</w:instrText></w:r>"#))
        .collect();
    format!(
        r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>{instr}<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>{cached}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#
    )
}

#[test]
fn page_fields_replace_their_cached_text_and_other_fields_keep_it() {
    let story = format!(
        r#"<w:p><w:r><w:t>p</w:t></w:r><w:fldSimple w:instr=" PAGE \* MERGEFORMAT "><w:r><w:t>7</w:t></w:r></w:fldSimple><w:r><w:t>/</w:t></w:r>{}<w:r><w:t>/</w:t></w:r>{}<w:r><w:t> on </w:t></w:r>{}</w:p>"#,
        complex_field(&[" NUM", r"PAGES \* ARABIC "], "9"),
        complex_field(&[" sectionpages "], "8"),
        complex_field(&[r#" DATE \@ "yyyy" "#], "2026"),
    );
    let sect = r#"<w:sectPr><w:headerReference w:type="default" r:id="rId5"/></w:sectPr>"#;
    let doc = doc(
        &format!("{}{sect}", para("x")),
        &rel("rId5", "header", "header1.xml"),
        &[("word/header1.xml", header(&story))],
    );
    let header = &doc.page_setup().header_refs[0];
    assert_eq!(
        page_fields(header),
        [
            PageFieldKind::Page,
            PageFieldKind::NumPages,
            PageFieldKind::SectionPages
        ]
    );
    assert_eq!(story_text(header), "p// on 2026");
}

#[test]
fn a_header_resolves_hyperlinks_through_its_own_rels() {
    let story = r#"<w:p><w:hyperlink r:id="rId1"><w:r><w:t>site</w:t></w:r></w:hyperlink></w:p>"#;
    let header_rels = format!(
        r#"{HEAD}<Relationships xmlns="{RELS_NS}">{}</Relationships>"#,
        external("rId1", "https://header.example/")
    );
    let sect = r#"<w:sectPr><w:headerReference w:type="default" r:id="rId5"/></w:sectPr>"#;
    let doc = doc(
        &format!("{}{sect}", para("x")),
        &format!(
            "{}{}",
            external("rId1", "https://document.example/"),
            rel("rId5", "header", "header1.xml")
        ),
        &[
            ("word/header1.xml", header(story)),
            ("word/_rels/header1.xml.rels", header_rels),
        ],
    );
    let links: Vec<_> = segments(&doc.page_setup().header_refs[0])
        .into_iter()
        .filter_map(|s| match s {
            InlineSegment::Text { hyperlink, .. } => hyperlink,
            _ => None,
        })
        .collect();
    assert_eq!(links, ["https://header.example/"]);
}
