//! Section boundaries, inherited stories and page decorations.
use bitefoundry_docx::*;
use bitefoundry_opc::{OpcConfig, OpcPackage, PackagePatch};
use PropChange::{Clear, Keep, Set};
use SectionBreakType::*;

const DOC: &str = "word/document.xml";
const RELS: &str = "word/_rels/document.xml.rels";
const SETTINGS: &str = "word/settings.xml";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NS: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:x="urn:extra""#;
const H1: &str = r#"<w:headerReference w:type="default" r:id="h1"/>"#;
const H2: &str = r#"<w:headerReference w:type="default" r:id="h2" x:keep="1"/>"#;
const LOGO: &str = "word/media/logo.png";
const HEADER: &str = "word/header1.xml";
const HEADER_RELS: &str = "word/_rels/header1.xml.rels";

fn rel(id: &str, kind: &str, target: &str) -> String {
    format!(r#"<Relationship Id="{id}" Type="{REL}/{kind}" Target="{target}"/>"#)
}

fn rels(inner: &str) -> String {
    format!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{inner}</Relationships>"#
    )
}

fn fixture(background: &str, body: &str, links: &str, parts: &[(&str, &str)]) -> DocxDocument {
    let blank = DocxDocument::create_blank().unwrap();
    let pkg = OpcPackage::from_bytes(blank.source_bytes().to_vec(), OpcConfig::default()).unwrap();
    let mut patch = PackagePatch::default();
    let body = if body.is_empty() {
        "<w:body/>".into()
    } else {
        format!("<w:body>{body}</w:body>")
    };
    let main = format!("\u{feff}<w:document {NS}>{background}{body}</w:document>");
    patch.replace(DOC, main.into_bytes());
    patch.replace(RELS, rels(links).into_bytes());
    for &(name, text) in parts {
        patch.add(name, text.as_bytes().to_vec());
    }
    open(pkg.save_patched_to_bytes(&patch).unwrap())
}

fn open(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

fn doc(body: &str) -> DocxDocument {
    fixture("", body, "", &[])
}

fn xml(doc: &DocxDocument, name: &str) -> String {
    String::from_utf8(doc.read_part_bytes(name).unwrap()).unwrap()
}

fn apply(doc: &DocxDocument, edits: &[DocEdit]) -> DocxDocument {
    let (bytes, outcome) = doc
        .apply_edits_bytes(edits, &EditOptions::default())
        .unwrap();
    assert_eq!(outcome.applied, edits.len());
    open(bytes)
}

fn invalid(doc: &DocxDocument, edit: DocEdit) {
    let err = doc
        .apply_edits_bytes(&[edit], &EditOptions::default())
        .unwrap_err();
    assert!(matches!(err, DocxError::InvalidEdit(_)), "{err:?}");
}

fn insert(n: usize, break_type: SectionBreakType) -> DocEdit {
    DocEdit::InsertSectionBreak {
        after_path: format!("/body/p[{n}]"),
        break_type,
    }
}

fn delete(section_index: usize) -> DocEdit {
    DocEdit::DeleteSectionBreak { section_index }
}

fn end(refs: &str) -> String {
    format!("<w:p><w:pPr><w:sectPr>{refs}</w:sectPr></w:pPr></w:p>")
}

#[test]
fn all_break_types_expand_empty_paragraph_and_create_missing_final_section() {
    let source = doc(r#"<w:p x:key="a"/><w:p/>"#);
    for kind in [NextPage, Continuous, EvenPage, OddPage, NextColumn] {
        let d = apply(&source, &[insert(1, kind)]);
        assert_eq!(d.sections().len(), 2);
        assert_eq!(d.sections()[0].end_para_path.as_deref(), Some("/body/p[1]"));
        assert_eq!(d.sections()[0].break_type, NextPage);
        assert_eq!(d.page_setup().break_type, kind);
        let main = xml(&d, DOC);
        assert!(main.starts_with('\u{feff}'));
        assert!(main.contains(
            r#"<w:p x:key="a"><w:pPr><w:sectPr/></w:pPr></w:p><w:p/><w:sectPr><w:type "#
        ));
        assert!(main.ends_with("</w:sectPr></w:body></w:document>"));
    }
}

#[test]
fn split_inside_sdt_copies_only_current_setup_in_schema_order() {
    let sdt = r#"<w:sdt><w:sdtPr/><w:sdtContent><w:p><w:pPr><w:rPr/><w:pPrChange/></w:pPr><w:r><w:t>text</w:t></w:r></w:p></w:sdtContent></w:sdt>"#;
    let keep = r#"<w:pgSz w:w="111"/><x:extra><w:sectPrChange/></x:extra><x:sectPrChange/>"#;
    let history = r#"<w:sectPrChange w:id="42"><w:sectPr/></w:sectPrChange>"#;
    let setup =
        format!(r#"<w:sectPr x:attr="a"><w:type w:val="oddPage"/>{keep}{history}</w:sectPr>"#);
    let source = doc(&format!("{sdt}<w:p/>{setup}"));
    let split = apply(&source, &[insert(1, Continuous)]);
    let main = xml(&split, DOC);
    assert_eq!(main.matches(keep).count(), 2);
    assert_eq!(main.matches(history).count(), 1);
    assert!(main.contains(r#"<w:rPr/><w:sectPr x:attr="a"><w:type w:val="oddPage"/>"#));
    assert!(main.contains("</w:sectPr><w:pPrChange/>"));
    assert_eq!(split.sections()[0].break_type, OddPage);
    assert_eq!(split.page_setup().break_type, Continuous);
    let merged = apply(&split, &[delete(0)]);
    assert!(xml(&merged, DOC).contains(sdt));
}

#[test]
fn split_uses_byte_order_across_two_digit_paragraph_paths() {
    let first = end(r#"<w:pgSz w:w="1000"/>"#);
    let next = end(r#"<w:pgSz w:w="2000"/>"#);
    let source = doc(&format!(
        r#"<w:p/>{first}{}{next}<w:p/><w:sectPr><w:pgSz w:w="3000"/></w:sectPr>"#,
        "<w:p/>".repeat(7)
    ));
    let d = apply(&source, &[insert(3, EvenPage), insert(11, Continuous)]);
    let sizes: Vec<_> = d
        .sections()
        .iter()
        .map(|s| (s.width_twips, s.break_type))
        .collect();
    assert_eq!(
        sizes,
        [
            (1000, NextPage),
            (2000, NextPage),
            (2000, EvenPage),
            (3000, NextPage),
            (3000, Continuous)
        ]
    );
    assert!(xml(&d, DOC).contains(r#"<w:type w:val="evenPage"/><w:pgSz w:w="2000"/>"#));
}

#[test]
fn invalid_section_targets_are_rejected() {
    let source = doc(&format!(
        "{}<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>",
        end("")
    ));
    invalid(&source, insert(1, NextPage));
    for path in ["/body/tbl[1]/tr[1]/tc[1]/p[1]", "/body", "/hdr/p[1]"] {
        invalid(
            &source,
            DocEdit::InsertSectionBreak {
                after_path: path.into(),
                break_type: NextPage,
            },
        );
    }
    invalid(&source, delete(1));
    invalid(&source, delete(usize::MAX));
}

fn stories(body: &str) -> DocxDocument {
    let links = rel("h1", "header", "header1.xml")
        + &rel("h2", "header", "header2.xml")
        + &rel("f", "footer", "footer1.xml");
    let header = format!(
        r#"<w:hdr {NS}><w:p><w:r><w:pict><x:logo r:id="logo"/></w:pict></w:r></w:p></w:hdr>"#
    );
    fixture(
        "",
        body,
        &links,
        &[
            (HEADER, &header),
            (HEADER_RELS, &rels(&rel("logo", "image", "media/logo.png"))),
            (LOGO, "logo"),
            ("word/header2.xml", &format!("<w:hdr {NS}><w:p/></w:hdr>")),
            ("word/footer1.xml", &format!("<w:ftr {NS}><w:p/></w:ftr>")),
        ],
    )
}

#[test]
fn merging_pins_all_six_inherited_slots_and_keeps_logo_with_no_final_sect_pr() {
    let mut refs = String::new();
    for (kind, id) in [("header", "h1"), ("footer", "f")] {
        for slot in ["default", "even", "first"] {
            refs.push_str(&format!(
                r#"<w:{kind}Reference w:type="{slot}" r:id="{id}"/>"#
            ));
        }
    }
    let d = apply(&stories(&(end(&refs) + "<w:p/>")), &[delete(0)]);
    assert_eq!(d.sections().len(), 1);
    assert_eq!(d.page_setup().header_refs.len(), 3);
    assert_eq!(d.page_setup().footer_refs.len(), 3);
    assert!(xml(&d, DOC).contains(&format!("<w:p></w:p><w:p/><w:sectPr>{refs}</w:sectPr>")));
    assert_eq!(xml(&d, LOGO), "logo");
    assert!(xml(&d, HEADER_RELS).contains("media/logo.png"));
}

#[test]
fn merging_reclaims_old_header_and_logo_when_following_section_has_own_reference() {
    let source = stories(&format!("{}<w:p/><w:sectPr>{H2}</w:sectPr>", end(H1)));
    let d = apply(&source, &[delete(0)]);
    assert!(xml(&d, DOC).contains(H2));
    assert!(!xml(&d, RELS).contains("header1.xml"));
    for name in [HEADER, HEADER_RELS, LOGO] {
        assert!(d.read_part_bytes(name).is_err(), "{name}");
    }
    assert_eq!(d.page_setup().header_refs[0].part_path, "word/header2.xml");
}

#[test]
fn merge_pins_only_changed_inheritance_and_keeps_ppr_attributes() {
    let footer = r#"<w:footerReference w:type="even" r:id="f"/>"#;
    let first = end(&format!("{H2}{footer}"));
    let middle = format!(r#"<w:p><w:pPr x:a="1"><w:sectPr>{H1}{footer}</w:sectPr></w:pPr></w:p>"#);
    let source = stories(&format!("{first}{middle}{}<w:p/>", end("<w:pgMar/>")));
    let d = apply(&source, &[delete(1)]);
    let main = xml(&d, DOC);
    assert!(main.contains(r#"<w:pPr x:a="1"></w:pPr>"#));
    assert!(main.contains(&format!("<w:sectPr>{H1}<w:pgMar/>")));
    assert_eq!(main.matches(footer).count(), 1);
    assert_eq!(d.sections()[1].header_refs[0].rel_id, "h1");
    assert_eq!(xml(&d, LOGO), "logo");
}

fn decorate(
    page_borders: PropChange<PageBorders>,
    page_background: PropChange<String>,
    vertical_align: PropChange<PageVerticalAlign>,
    line_numbering: PropChange<LineNumbering>,
) -> DocEdit {
    DocEdit::SetPageDecorations {
        section_index: None,
        page_borders,
        page_background,
        vertical_align,
        line_numbering,
    }
}

fn background(color: PropChange<String>) -> DocEdit {
    decorate(Keep, color, Keep, Keep)
}

fn edge() -> BorderSpec {
    BorderSpec {
        style: "double".into(),
        size_eighths_pt: Some(8),
        color: Some("ABCDEF".into()),
    }
}

fn borders() -> PageBorders {
    PageBorders {
        offset_from: PageBorderOffset::Page,
        display: PageBorderDisplay::NotFirstPage,
        z_order: PageBorderZOrder::Back,
        space_pt: Some(31),
        top: Some(edge()),
        left: Some(edge()),
        bottom: Some(edge()),
        right: Some(edge()),
    }
}

fn numbering(count: u16, start: u16, restart: LineNumberRestart) -> LineNumbering {
    LineNumbering {
        count_by: Some(count),
        start: Some(start),
        distance_twips: Some(720),
        restart: Some(restart),
    }
}

#[test]
fn decorations_expand_a_self_closing_body_only_when_needed() {
    let source = doc("");
    let cleared = apply(&source, &[decorate(Clear, Clear, Clear, Clear)]);
    assert_eq!(xml(&source, DOC), xml(&cleared, DOC));
    let d = apply(
        &source,
        &[decorate(
            Keep,
            Set("ABC123".into()),
            Set(PageVerticalAlign::Top),
            Keep,
        )],
    );
    assert_eq!(d.page_background(), Some("ABC123"));
    assert_eq!(d.page_setup().vertical_align, Some(PageVerticalAlign::Top));
}

#[test]
fn page_decorations_round_trip_and_clear_in_schema_order() {
    let source = doc(
        r#"<w:p/><w:sectPr x:a="yes"><w:pgMar/><w:pgNumType w:start="9"/><w:cols/><w:titlePg/><x:extra/></w:sectPr>"#,
    );
    let n = numbering(100, 32768, LineNumberRestart::NewSection);
    let edit = decorate(
        Set(borders()),
        Set("#aabbcc".into()),
        Set(PageVerticalAlign::Both),
        Set(n.clone()),
    );
    let d = apply(&source, &[insert(1, Continuous), edit]);
    assert_eq!(d.page_background(), Some("AABBCC"));
    assert_eq!(d.sections()[0].page_borders, None);
    let section = d.page_setup();
    assert_eq!(section.page_borders, Some(borders()));
    assert_eq!(section.line_numbering, Some(n));
    assert_eq!(section.vertical_align, Some(PageVerticalAlign::Both));
    let main = xml(&d, DOC);
    assert!(main.contains(r#"<w:background w:color="AABBCC"/><w:body>"#));
    assert_eq!(main.matches(r#"w:space="31""#).count(), 4);
    assert!(main.contains(
        r#"<w:pgMar/><w:pgBorders w:offsetFrom="page" w:display="notFirstPage" w:zOrder="back">"#
    ));
    let border = main.split_once("<w:pgBorders").unwrap().1;
    let order = [
        "<w:top ",
        "<w:left ",
        "<w:bottom ",
        "<w:right ",
        "<w:lnNumType ",
        r#"w:start="32767""#,
        "<w:pgNumType ",
        "<w:cols/>",
        "<w:vAlign ",
        "<w:titlePg/>",
        "<x:extra/>",
    ];
    let mut rest = border;
    for tag in order {
        rest = rest.split_once(tag).unwrap().1;
    }
    assert!(xml(&d, SETTINGS).contains("<w:displayBackgroundShape/>"));
    let cleared = apply(&d, &[decorate(Clear, Clear, Clear, Clear)]);
    assert_eq!(cleared.page_background(), None);
    assert_eq!(cleared.page_setup().page_borders, None);
    assert_eq!(cleared.page_setup().line_numbering, None);
    assert_eq!(cleared.page_setup().vertical_align, None);
    assert_eq!(cleared.page_setup().page_num_start, Some(9));
    assert!(!xml(&cleared, SETTINGS).contains("displayBackgroundShape"));
    assert!(xml(&cleared, DOC).contains("<w:cols/><w:titlePg/><x:extra/>"));
}

#[test]
fn section_zero_uses_one_based_start_and_does_not_mutate_final_section() {
    let source = doc(&(end("") + "<w:p/>"));
    for (alignment, restart) in [
        (PageVerticalAlign::Top, LineNumberRestart::NewPage),
        (PageVerticalAlign::Center, LineNumberRestart::Continuous),
        (PageVerticalAlign::Bottom, LineNumberRestart::NewSection),
    ] {
        let n = numbering(1, 1, restart);
        let edit = DocEdit::SetPageDecorations {
            section_index: Some(0),
            page_borders: Keep,
            page_background: Keep,
            vertical_align: Set(alignment),
            line_numbering: Set(n.clone()),
        };
        let d = apply(&source, &[edit]);
        assert_eq!(d.sections()[0].vertical_align, Some(alignment));
        assert_eq!(d.sections()[0].line_numbering, Some(n));
        assert!(xml(&d, DOC).contains(r#"w:start="0""#));
        assert_eq!(d.page_setup(), source.page_setup());
        assert!(d.read_part_bytes(SETTINGS).is_err());
    }
}

#[test]
fn mixed_border_spacing_survives_other_changes() {
    let source = doc(
        r#"<w:p/><w:sectPr><w:pgBorders x:keep="a"><w:top w:space="0" w:val="single" x:keep="t"/><w:left w:space="5" w:val="dotted"/><x:extra/></w:pgBorders></w:sectPr>"#,
    );
    let mut b = source.page_setup().page_borders.clone().unwrap();
    assert_eq!(b.space_pt, None);
    b.top.as_mut().unwrap().style = "double".into();
    b.display = PageBorderDisplay::FirstPage;
    let d = apply(&source, &[decorate(Set(b.clone()), Keep, Keep, Keep)]);
    assert_eq!(d.page_setup().page_borders, Some(b));
    let main = xml(&d, DOC);
    for marker in [
        r#"w:space="0""#,
        r#"w:space="5""#,
        r#"x:keep="t""#,
        r#"x:keep="a""#,
        "<x:extra/>",
    ] {
        assert!(main.contains(marker), "{marker}");
    }
    let b = PageBorders {
        space_pt: Some(0),
        ..Default::default()
    };
    let d = apply(&d, &[decorate(Set(b), Keep, Keep, Keep)]);
    assert_eq!(
        d.page_setup().page_borders.as_ref().unwrap().space_pt,
        Some(0)
    );
    assert_eq!(xml(&d, DOC).matches(r#"w:space="0""#).count(), 2);
}

#[test]
fn background_preserves_vml_and_unknown_attributes_then_reclaims_removed_image() {
    let vml = r#"<v:background xmlns:v="urn:schemas-microsoft-com:vml"><v:fill r:id="logo"/></v:background>"#;
    let bg = format!(
        r#"<x:background/><w:background x:color="unchanged" w:color="auto" w:themeColor="accent1" w:themeTint="20" w:themeShade="AB" x:attr="keep">{vml}</w:background>"#
    );
    let nested = r#"<w:p/><x:extra><w:background w:color="FF0000"/></x:extra>"#;
    let source = fixture(
        &bg,
        nested,
        &rel("logo", "image", "media/logo.png"),
        &[(LOGO, "logo")],
    );
    assert_eq!(source.page_background(), None);
    let d = apply(&source, &[background(Set("12ab34".into()))]);
    let main = xml(&d, DOC);
    assert_eq!(d.page_background(), Some("12AB34"));
    assert!(!main.contains("w:theme"));
    assert!(main.contains(r#"<x:background/><w:background x:color="unchanged""#));
    assert!(main.contains(vml));
    assert!(main.contains(r#"x:attr="keep""#));
    assert_eq!(xml(&d, LOGO), "logo");
    let cleared = apply(&source, &[background(Clear)]);
    assert_eq!(cleared.page_background(), None);
    assert!(xml(&cleared, DOC).contains(nested));
    assert!(!xml(&cleared, RELS).contains("logo"));
    assert!(!xml(&cleared, RELS).contains("settings"));
    assert!(cleared.read_part_bytes(SETTINGS).is_err());
    assert!(cleared.read_part_bytes(LOGO).is_err());
    let empty = doc("<w:p/>");
    let no_op = apply(&empty, &[decorate(Clear, Clear, Clear, Clear)]);
    for part in [DOC, RELS, "[Content_Types].xml"] {
        assert_eq!(xml(&no_op, part), xml(&empty, part));
    }
}

fn with_settings(settings: &str) -> DocxDocument {
    fixture(
        "",
        "<w:p/><w:p/>",
        &rel("s", "settings", "settings.xml"),
        &[(SETTINGS, settings)],
    )
}

#[test]
fn display_setting_expands_empty_root_enables_explicit_false_and_preserves_bom_and_order() {
    let before = "<w:zoom/>";
    let after = "<w:trackRevisions/>";
    for mid in [
        "",
        r#"<w:displayBackgroundShape w:val="0"/>"#,
        r#"<w:displayBackgroundShape w:val="false"/>"#,
        "<w:displayBackgroundShape/>",
        "empty",
    ] {
        let head = format!("\u{feff}<?xml version=\"1.0\"?><w:settings {NS}");
        let root = if mid == "empty" {
            format!("{head}/>")
        } else {
            format!("{head}>{before}{mid}{after}</w:settings>")
        };
        let source = with_settings(&root);
        let set = background(Set("112233".into()));
        let d = apply(&source, std::slice::from_ref(&set));
        let inner = if mid == "empty" {
            "<w:displayBackgroundShape/>".into()
        } else {
            format!("{before}<w:displayBackgroundShape/>{after}")
        };
        assert_eq!(xml(&d, SETTINGS), format!("{head}>{inner}</w:settings>"));
        let cleared = apply(&source, &[set, background(Clear)]);
        assert!(!xml(&cleared, SETTINGS).contains("displayBackgroundShape"));
        assert_eq!(cleared.page_background(), None);
    }
}

#[test]
fn invalid_decoration_values_are_rejected_before_writing() {
    let source = doc("<w:p/>");
    for (count, start) in [(0, 1), (101, 1), (1, 0), (1, 32769)] {
        let n = numbering(count, start, LineNumberRestart::Continuous);
        invalid(&source, decorate(Keep, Keep, Keep, Set(n)));
    }
    for color in ["auto", "#xyz", "12345G", "FF00AA00"] {
        invalid(&source, background(Set(color.into())));
    }
    let mut b = borders();
    b.space_pt = Some(32);
    invalid(&source, decorate(Set(b), Keep, Keep, Keep));
    let mut b = borders();
    b.bottom.as_mut().unwrap().style = "invalid".into();
    invalid(&source, decorate(Set(b), Keep, Keep, Keep));
    let mut b = borders();
    b.right.as_mut().unwrap().color = Some("#gg0000".into());
    invalid(&source, decorate(Set(b), Keep, Keep, Keep));
}

#[test]
fn story_and_protection_classification() {
    let source = doc("<w:p/>");
    let set = background(Set("123456".into()));
    for edit in [insert(1, NextPage), delete(0), set.clone()] {
        invalid(
            &source,
            DocEdit::EditNoteStory {
                kind: NoteKind::Footnote,
                id: 1,
                edits: vec![edit],
            },
        );
    }
    let protected = with_settings(&format!(
        r#"<w:settings {NS}><w:documentProtection w:edit="none" w:enforcement="1" w:formatting="1"/></w:settings>"#
    ));
    apply(&protected, &[insert(1, OddPage), delete(0)]);
    assert!(matches!(
        protected.apply_edits_bytes(&[set], &EditOptions::default()),
        Err(DocxError::ProtectedDocument { .. })
    ));
}

#[cfg(feature = "serde")]
mod serde_shape {
    use super::*;
    use serde::de::value::{Error, MapDeserializer};
    use serde::de::{Deserialize, Deserializer, IntoDeserializer, Visitor};

    /// A JSON-like value: `serde_json` is not a dependency of this crate.
    enum Json {
        Str(&'static str),
        Number(u64),
        Object(Vec<(&'static str, Json)>),
    }

    impl<'de> IntoDeserializer<'de, Error> for Json {
        type Deserializer = Self;
        fn into_deserializer(self) -> Self {
            self
        }
    }

    impl<'de> Deserializer<'de> for Json {
        type Error = Error;
        fn deserialize_any<V: Visitor<'de>>(self, visitor: V) -> Result<V::Value, Error> {
            match self {
                Json::Number(n) => visitor.visit_u64(n),
                Json::Str(text) => visitor.visit_str(text),
                Json::Object(fields) => visitor.visit_map(MapDeserializer::new(fields.into_iter())),
            }
        }
        serde::forward_to_deserialize_any! {
            bool i8 i16 i32 i64 i128 u8 u16 u32 u64 u128 f32 f64 char str string bytes byte_buf
            option unit unit_struct newtype_struct seq tuple tuple_struct map struct enum
            identifier ignored_any
        }
    }

    fn read(op: &'static str, extra: Vec<(&'static str, Json)>) -> DocEdit {
        let mut fields = vec![("op", Json::Str(op))];
        fields.extend(extra);
        DocEdit::deserialize(Json::Object(fields)).unwrap()
    }

    #[test]
    fn tagged_edits_round_trip_through_docx_and_default_omitted_changes_to_keep() {
        use Json::{Number, Object, Str};
        fn both<T: serde::Serialize + serde::de::DeserializeOwned>() {}
        both::<DocEdit>();
        both::<SectionSetup>();
        let split = read(
            "insert_section_break",
            vec![
                ("after_path", Str("/body/p[1]")),
                ("break_type", Str("next_page")),
            ],
        );
        let merge = read("delete_section_break", vec![("section_index", Number(0))]);
        assert_eq!(split, insert(1, NextPage));
        assert_eq!(merge, delete(0));
        assert_eq!(read("set_page_decorations", vec![]), background(Keep));
        let set = |value| Object(vec![("op", Str("set")), ("value", value)]);
        let edit = read(
            "set_page_decorations",
            vec![
                ("vertical_align", set(Str("bottom"))),
                ("page_background", Object(vec![("op", Str("clear"))])),
                (
                    "page_borders",
                    set(Object(vec![("offset_from", Str("page"))])),
                ),
                ("line_numbering", set(Object(vec![("start", Number(3))]))),
            ],
        );
        assert_eq!(
            edit,
            decorate(
                Set(PageBorders {
                    offset_from: PageBorderOffset::Page,
                    ..Default::default()
                }),
                Clear,
                Set(PageVerticalAlign::Bottom),
                Set(LineNumbering {
                    start: Some(3),
                    ..Default::default()
                })
            )
        );
        let d = apply(&doc("<w:p/><w:p/>"), &[split, edit, merge]);
        assert_eq!(
            d.page_setup().vertical_align,
            Some(PageVerticalAlign::Bottom)
        );
        assert_eq!(
            d.page_setup().line_numbering.as_ref().unwrap().start,
            Some(3)
        );
    }
}
