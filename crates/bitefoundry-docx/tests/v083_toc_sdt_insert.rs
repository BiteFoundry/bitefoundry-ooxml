//! v0.8.3 authoring: `InsertToc` puts an empty TOC field in a paragraph of its own, and
//! `InsertSdt` puts a content control among the runs of a paragraph.

use bitefoundry_docx::{
    BodyBlock, DocEdit, DocxDocument, DocxError, EditOptions, ProtectionKind, SdtControl,
    SdtInsertKind, SdtKind, SdtLock, SdtOption, SdtValue, StyledRunInput, TocEntryInput,
};
use bitefoundry_opc::{OpcConfig, OpcPackage, PackagePatch};

const DOC: &str = "word/document.xml";
const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const W: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RELS_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml";

/// A document whose body is `body`, with `settings` as the children of its settings part.
fn document(body: &str, settings: &str) -> DocxDocument {
    let types = format!(
        r#"{HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="{CT}.document.main+xml"/><Override PartName="/word/settings.xml" ContentType="{CT}.settings+xml"/></Types>"#
    );
    let rels = |kind: &str, target: &str| {
        format!(
            r#"{HEAD}<Relationships xmlns="{RELS_NS}"><Relationship Id="rId1" Type="{REL}/{kind}" Target="{target}"/></Relationships>"#
        )
    };
    let (root, doc_rels) = (
        rels("officeDocument", "word/document.xml"),
        rels("settings", "settings.xml"),
    );
    let main = format!("{HEAD}<w:document {W}><w:body>{body}</w:body></w:document>");
    let settings = format!("{HEAD}<w:settings {W}>{settings}</w:settings>");
    let parts: [(&str, &[u8]); 5] = [
        ("[Content_Types].xml", types.as_bytes()),
        ("_rels/.rels", root.as_bytes()),
        ("word/_rels/document.xml.rels", doc_rels.as_bytes()),
        (DOC, main.as_bytes()),
        ("word/settings.xml", settings.as_bytes()),
    ];
    let package = OpcPackage::create(&parts).unwrap();
    open(
        package
            .save_patched_to_bytes(&PackagePatch::default())
            .unwrap(),
    )
}

fn open(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

fn para(text: &str) -> String {
    format!("<w:p><w:r><w:t>{text}</w:t></w:r></w:p>")
}

/// The document after `edits`, and the paths they created.
fn applied(doc: &DocxDocument, edits: &[DocEdit]) -> (DocxDocument, Vec<String>) {
    let (bytes, outcome) = doc
        .apply_edits_bytes(edits, &EditOptions::default())
        .unwrap();
    (open(bytes), outcome.created_paths)
}

#[track_caller]
fn refused(doc: &DocxDocument, edit: DocEdit) -> String {
    match doc.apply_edits_bytes(&[edit], &EditOptions::default()) {
        Err(DocxError::InvalidEdit(message)) => message,
        Err(other) => panic!("expected an invalid edit, got {other}"),
        Ok(_) => panic!("expected an invalid edit, got success"),
    }
}

fn main_part(doc: &DocxDocument) -> String {
    String::from_utf8(doc.read_part_bytes(DOC).unwrap()).unwrap()
}

/// The text of the body paragraph at `path`, as `blocks()` shows it.
fn text(doc: &DocxDocument, path: &str) -> String {
    let found = doc.blocks().iter().find_map(|b| match b {
        BodyBlock::Paragraph(p) if p.path == path => Some(p.text.clone()),
        _ => None,
    });
    found.unwrap_or_else(|| panic!("no paragraph at {path}"))
}

// ---- InsertToc ----

fn toc(after_path: Option<&str>, min_level: u8, max_level: u8, use_hyperlinks: bool) -> DocEdit {
    DocEdit::InsertToc {
        after_path: after_path.map(str::to_string),
        min_level,
        max_level,
        use_hyperlinks,
    }
}

#[test]
fn insert_toc_makes_a_field_that_toc_update_fills() {
    let blank = DocxDocument::create_blank().unwrap();
    let heading = DocEdit::InsertParagraphAfter {
        after_path: Some("/body/p[1]".to_string()),
        runs: vec![StyledRunInput {
            text: "Intro".to_string(),
            ..StyledRunInput::default()
        }],
        heading_level: Some(1),
        align: None,
        style_id: None,
        list: None,
    };
    let (doc, created) = applied(&blank, &[heading, toc(None, 1, 3, true)]);
    assert_eq!(created, ["/body/p[2]", "/body/p[1]"]);
    let main = main_part(&doc);
    assert!(main.contains(
        r#"<w:body><w:p w14:paraId="00000002"><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \o "1-3" \h \z \u </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#
    ));
    assert!(!main.contains("w:dirty") && !main.contains("<w:sdt"));
    let info = doc.inspect_toc().unwrap();
    assert_eq!(info.switches, r#"\o "1-3" \h \z \u"#);
    assert_eq!((info.min_level, info.max_level), (1, 3));
    assert!(info.use_hyperlinks && !info.sdt_wrapped);
    assert_eq!(info.existing_entries, 0);

    let entry = TocEntryInput {
        level: 1,
        text: "Intro".to_string(),
        bookmark: Some("_Toc1".to_string()),
        page_label: "1".to_string(),
        heading_path: Some("/body/p[3]".to_string()),
    };
    let (bytes, written) = doc
        .update_toc_bytes(&[entry], &EditOptions::default())
        .unwrap();
    assert_eq!(written, 1);
    let filled = open(bytes);
    assert_eq!(filled.inspect_toc().unwrap().existing_entries, 1);
    assert_eq!(filled.fields()[0].cached_result, "Intro\t1");

    // a second TOC is refused: toc update only ever sees the first
    let again = refused(&filled, toc(Some("/body/p[1]"), 1, 3, true));
    assert_eq!(
        again,
        "document already has a TOC field; use toc update instead"
    );
}

#[test]
fn insert_toc_takes_levels_a_cell_target_and_no_hyperlinks() {
    let doc = document(
        &format!(
            "<w:tbl><w:tr><w:tc>{}</w:tc></w:tr></w:tbl>{}",
            para("cell"),
            para("tail")
        ),
        "",
    );
    let cell = "/body/tbl[1]/tr[1]/tc[1]";
    let (made, created) = applied(&doc, &[toc(Some(&format!("{cell}/p[1]")), 2, 4, false)]);
    assert_eq!(created, [format!("{cell}/p[2]")]);
    assert!(main_part(&made).contains(r#"> TOC \o "2-4" \z \u </w:instrText>"#));
    let info = made.inspect_toc().unwrap();
    assert_eq!((info.min_level, info.max_level), (2, 4));
    assert!(!info.use_hyperlinks);

    for (min, max) in [(1, 12), (0, 3), (4, 2)] {
        let message = refused(&doc, toc(None, min, max, true));
        assert_eq!(
            message,
            format!("TOC levels {min}-{max} are not within 1..=9")
        );
    }
}

// ---- InsertSdt ----

fn sdt(kind: SdtInsertKind) -> DocEdit {
    DocEdit::InsertSdt {
        after_path: None,
        in_paragraph: None,
        at_char: None,
        kind,
        alias: None,
        tag: Some("new".to_string()),
        placeholder: None,
        lock: SdtLock::Unlocked,
        value: None,
    }
}

/// `edit` with the given placeholder and value.
fn with(edit: DocEdit, prompt: Option<&str>, initial: Option<SdtValue>) -> DocEdit {
    let DocEdit::InsertSdt {
        mut placeholder,
        mut value,
        after_path,
        in_paragraph,
        at_char,
        kind,
        alias,
        tag,
        lock,
    } = edit
    else {
        panic!("not an InsertSdt");
    };
    placeholder = prompt.map(str::to_string).or(placeholder);
    value = initial.or(value);
    DocEdit::InsertSdt {
        after_path,
        in_paragraph,
        at_char,
        kind,
        alias,
        tag,
        placeholder,
        lock,
        value,
    }
}

/// `edit` placed in the paragraph at `path`.
fn inside(edit: DocEdit, path: &str, at: Option<usize>) -> DocEdit {
    let DocEdit::InsertSdt {
        kind,
        alias,
        tag,
        placeholder,
        lock,
        value,
        ..
    } = edit
    else {
        panic!("not an InsertSdt");
    };
    DocEdit::InsertSdt {
        after_path: None,
        in_paragraph: Some(path.to_string()),
        at_char: at,
        kind,
        alias,
        tag,
        placeholder,
        lock,
        value,
    }
}

fn options() -> Vec<SdtOption> {
    let option = |display_text: &str, value: &str| SdtOption {
        display_text: display_text.to_string(),
        value: value.to_string(),
    };
    vec![option("골드 등급", "gold"), option("실버 & 등급", "silver")]
}

fn dropdown(combo_box: bool) -> SdtInsertKind {
    SdtInsertKind::Dropdown {
        options: options(),
        combo_box,
    }
}

fn date(full_date: &str) -> SdtValue {
    SdtValue::Date {
        full_date: full_date.to_string(),
        display_text: None,
    }
}

/// The one control `edit` adds to a blank document, checked against the path the edit reports
/// and the paragraph text around it.
fn inserted(edit: DocEdit) -> SdtControl {
    let blank = DocxDocument::create_blank().unwrap();
    let (doc, created) = applied(&blank, &[edit]);
    let [control] = doc.sdts() else {
        panic!("expected one control, got {:?}", doc.sdts());
    };
    assert_eq!(created, ["/body/p[1]/sdt[1]"]);
    assert_eq!(control.target, created[0]);
    assert_eq!(control.id.as_deref(), Some("1"));
    assert_eq!(control.tag.as_deref(), Some("new"));
    assert_eq!(text(&doc, "/body/p[1]"), control.text);
    assert_eq!(doc.blocks().len(), 2);
    control.clone()
}

#[test]
fn insert_sdt_makes_each_kind_of_control_in_a_paragraph_of_its_own() {
    let checkbox = inserted(with(sdt(SdtInsertKind::Checkbox), Some("ignored"), None));
    let unchecked = SdtKind::Checkbox {
        checked: false,
        checked_char: "☑".to_string(),
        unchecked_char: "☐".to_string(),
    };
    assert_eq!((checkbox.kind, checkbox.text.as_str()), (unchecked, "☐"));
    assert!(!checkbox.showing_placeholder);

    for combo_box in [false, true] {
        let list = inserted(with(sdt(dropdown(combo_box)), Some("고르세요"), None));
        let kind = SdtKind::Dropdown {
            options: options(),
            selected_value: None,
        };
        assert_eq!((list.kind, list.text.as_str()), (kind, "고르세요"));
        assert!(list.showing_placeholder);
    }
    let empty = SdtInsertKind::Dropdown {
        options: Vec::new(),
        combo_box: false,
    };
    assert_eq!(inserted(sdt(empty)).text, "");

    let picked = inserted(sdt(SdtInsertKind::Date { format: None }));
    let kind = SdtKind::Date {
        full_date: None,
        format: Some("yyyy-MM-dd".to_string()),
    };
    assert_eq!((picked.kind, picked.showing_placeholder), (kind, false));

    let plain = inserted(with(sdt(SdtInsertKind::PlainText), Some("이름"), None));
    assert_eq!(
        (plain.kind, plain.text.as_str()),
        (SdtKind::PlainText, "이름")
    );
    assert!(plain.showing_placeholder);
    let rich = inserted(sdt(SdtInsertKind::RichText));
    assert_eq!((rich.kind, rich.text.as_str()), (SdtKind::RichText, ""));
}

#[test]
fn insert_sdt_writes_sdt_pr_in_schema_order_and_declares_w14_on_the_checkbox() {
    let blank = DocxDocument::create_blank().unwrap();
    let edit = DocEdit::InsertSdt {
        after_path: Some("/body/p[1]".to_string()),
        in_paragraph: None,
        at_char: None,
        kind: SdtInsertKind::PlainText,
        alias: Some("고객 \"명\"".to_string()),
        tag: Some("a<b".to_string()),
        placeholder: Some("입력".to_string()),
        lock: SdtLock::SdtLocked,
        value: None,
    };
    let (doc, created) = applied(&blank, &[edit, sdt(SdtInsertKind::Checkbox)]);
    assert_eq!(created, ["/body/p[2]/sdt[1]", "/body/p[1]/sdt[1]"]);
    let main = main_part(&doc);
    assert!(main.contains(
        r#"<w:p w14:paraId="00000001"><w:sdt><w:sdtPr><w:alias w:val="고객 &quot;명&quot;"/><w:tag w:val="a&lt;b"/><w:id w:val="1"/><w:lock w:val="sdtLocked"/><w:showingPlcHdr/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t xml:space="preserve">입력</w:t></w:r></w:sdtContent></w:sdt></w:p>"#
    ));
    assert!(main.contains(
        r#"<w:id w:val="2"/><w14:checkbox xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w14:checked w14:val="0"/>"#
    ));
    // the root declares it once more, for the ids of the inserted paragraphs
    assert!(main[..main.find("<w:body>").unwrap()].contains("xmlns:w14"));
    let named = &doc.sdts()[1];
    assert_eq!(named.alias.as_deref(), Some("고객 \"명\""));
    assert_eq!(
        (named.tag.as_deref(), named.lock),
        (Some("a<b"), SdtLock::SdtLocked)
    );
}

#[test]
fn an_initial_value_leaves_the_control_as_set_sdt_value_would() {
    let cases = [
        (SdtInsertKind::Checkbox, SdtValue::Checkbox(true), "☑"),
        (
            dropdown(false),
            SdtValue::Dropdown("gold".into()),
            "골드 등급",
        ),
        (dropdown(true), SdtValue::Dropdown("부산".into()), "부산"),
        (
            SdtInsertKind::Date { format: None },
            date("2026-03-04"),
            "2026-03-04",
        ),
        (
            SdtInsertKind::Date {
                format: Some("dd.MM.yyyy".to_string()),
            },
            date("2026-03-04T05:06:07Z"),
            "04.03.2026",
        ),
        (
            SdtInsertKind::PlainText,
            SdtValue::Text("홍길동".into()),
            "홍길동",
        ),
        (
            SdtInsertKind::RichText,
            SdtValue::Text("본문".into()),
            "본문",
        ),
    ];
    let blank = DocxDocument::create_blank().unwrap();
    for (kind, value, shown) in cases {
        let control = inserted(with(sdt(kind.clone()), Some("prompt"), Some(value.clone())));
        assert_eq!(control.text, shown);
        assert!(!control.showing_placeholder);
        match &control.kind {
            SdtKind::Checkbox { checked, .. } => assert!(checked),
            SdtKind::Dropdown { selected_value, .. } if shown == "부산" => {
                assert_eq!(selected_value.as_deref(), Some("부산"));
            }
            SdtKind::Dropdown { selected_value, .. } => {
                assert_eq!(selected_value.as_deref(), Some("gold"));
            }
            SdtKind::Date { full_date, .. } if shown == "2026-03-04" => {
                assert_eq!(full_date.as_deref(), Some("2026-03-04T00:00:00Z"));
            }
            _ => {}
        }

        // the same main part as inserting the control with its prompt and setting it afterwards
        let at_once = with(sdt(kind.clone()), Some("prompt"), Some(value.clone()));
        let set = DocEdit::SetSdtValue {
            selector: "tag:new".to_string(),
            value,
        };
        let two_steps = [with(sdt(kind), Some("prompt"), None), set];
        assert_eq!(
            main_part(&applied(&blank, &[at_once]).0),
            main_part(&applied(&blank, &two_steps).0)
        );
    }

    let wrong = with(
        sdt(dropdown(false)),
        None,
        Some(SdtValue::Dropdown("bronze".into())),
    );
    assert!(refused(&blank, wrong).contains("is not an item of the drop-down list"));
    let mismatch = with(sdt(SdtInsertKind::Checkbox), None, Some(date("2026-03-04")));
    assert!(refused(&blank, mismatch).contains("cannot take"));
}

#[test]
fn a_content_locked_control_still_takes_its_initial_value() {
    let blank = DocxDocument::create_blank().unwrap();
    let edit = DocEdit::InsertSdt {
        after_path: None,
        in_paragraph: None,
        at_char: None,
        kind: SdtInsertKind::PlainText,
        alias: None,
        tag: None,
        placeholder: None,
        lock: SdtLock::SdtContentLocked,
        value: Some(SdtValue::Text("고정".into())),
    };
    let (doc, _) = applied(&blank, &[edit]);
    let control = &doc.sdts()[0];
    assert_eq!(
        (control.text.as_str(), control.lock),
        ("고정", SdtLock::SdtContentLocked)
    );
    assert!(
        main_part(&doc).contains(r#"<w:id w:val="1"/><w:lock w:val="sdtContentLocked"/><w:text/>"#)
    );
}

#[test]
fn insert_sdt_inside_a_paragraph_keeps_the_text_on_both_sides() {
    let existing = r#"<w:sdt><w:sdtPr><w:id w:val="-7"/></w:sdtPr><w:sdtContent><w:r><w:t>old</w:t></w:r></w:sdtContent></w:sdt>"#;
    let body = format!(
        r#"<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Hello world</w:t></w:r></w:p><w:p>{existing}<w:r><w:t>!</w:t></w:r></w:p><w:p/><w:tbl><w:tr><w:tc>{}</w:tc></w:tr></w:tbl><w:sdt><w:sdtPr><w:id w:val="41"/></w:sdtPr><w:sdtContent>{}</w:sdtContent></w:sdt>"#,
        para("cell"),
        para("block")
    );
    let doc = document(&body, "");
    let name = || {
        with(
            sdt(SdtInsertKind::PlainText),
            None,
            Some(SdtValue::Text("X".into())),
        )
    };
    let cell = "/body/tbl[1]/tr[1]/tc[1]/p[1]";
    let edits = [
        inside(name(), "/body/p[1]", Some(5)),
        inside(sdt(SdtInsertKind::Checkbox), "/body/p[2]", None),
        inside(name(), "/body/p[3]", None),
        inside(name(), cell, Some(0)),
    ];
    let (made, created) = applied(&doc, &edits);
    let paths = [
        "/body/p[1]/sdt[1]".to_string(),
        "/body/p[2]/sdt[2]".to_string(),
        "/body/p[3]/sdt[1]".to_string(),
        format!("{cell}/sdt[1]"),
    ];
    assert_eq!(created, paths);
    assert_eq!(text(&made, "/body/p[1]"), "HelloX world");
    assert_eq!(text(&made, "/body/p[2]"), "old!☐");
    assert_eq!(text(&made, "/body/p[3]"), "X");
    assert_eq!(made.blocks().len(), doc.blocks().len());
    // both halves of the cut run keep its formatting
    let main = main_part(&made);
    assert!(main.contains(
        r#"<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Hello</w:t></w:r><w:sdt>"#
    ));
    assert!(main.contains(
        r#"</w:sdt><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve"> world</w:t></w:r></w:p>"#
    ));
    // ids go on from the largest one there is
    let id = |path: &str| {
        let control = made.sdts().iter().find(|s| s.target == path).unwrap();
        (control.id.clone().unwrap(), control.text.clone())
    };
    assert_eq!(id(&paths[0]), ("42".to_string(), "X".to_string()));
    assert_eq!(id(&paths[1]), ("43".to_string(), "☐".to_string()));
    assert_eq!(id(&paths[3]), ("45".to_string(), "X".to_string()));

    let outside = refused(&doc, inside(name(), "/body/p[1]", Some(12)));
    assert!(outside.contains("character offset 12 is outside paragraph text"));
    let table = refused(&doc, inside(name(), "/body/tbl[1]", None));
    assert_eq!(table, "/body/tbl[1] is not a paragraph");
}

#[test]
fn insert_sdt_checks_where_it_goes_and_what_it_is_called() {
    let blank = DocxDocument::create_blank().unwrap();
    let place = |after: Option<&str>, within: Option<&str>, at_char| DocEdit::InsertSdt {
        after_path: after.map(str::to_string),
        in_paragraph: within.map(str::to_string),
        at_char,
        kind: SdtInsertKind::RichText,
        alias: None,
        tag: None,
        placeholder: None,
        lock: SdtLock::Unlocked,
        value: None,
    };
    let both = refused(&blank, place(Some("/body/p[1]"), Some("/body/p[1]"), None));
    assert_eq!(both, "pass after_path or in_paragraph, not both");
    let adrift = refused(&blank, place(Some("/body/p[1]"), None, Some(0)));
    assert_eq!(adrift, "at_char needs in_paragraph");
    assert_eq!(refused(&blank, place(None, None, Some(0))), adrift);

    let bad = "a\u{b}b";
    let option = SdtInsertKind::Dropdown {
        options: vec![SdtOption {
            display_text: "ok".to_string(),
            value: bad.to_string(),
        }],
        combo_box: false,
    };
    let picture = SdtInsertKind::Date {
        format: Some(bad.to_string()),
    };
    let named = with(sdt(SdtInsertKind::PlainText), Some(bad), None);
    for edit in [sdt(option), sdt(picture), named] {
        assert!(refused(&blank, edit).contains("U+000B is not allowed in XML 1.0"));
    }
}

#[test]
fn forms_protection_refuses_insert_sdt_and_insert_toc() {
    let protection = r#"<w:documentProtection w:edit="forms" w:enforcement="1"/>"#;
    let doc = document(&para("양식"), protection);
    assert_eq!(
        doc.protection().map(|p| p.kind),
        Some(ProtectionKind::Forms)
    );
    for edit in [sdt(SdtInsertKind::Checkbox), toc(None, 1, 3, true)] {
        let result = doc.apply_edits_bytes(&[edit], &EditOptions::default());
        let forms = ProtectionKind::Forms;
        assert!(matches!(result, Err(DocxError::ProtectedDocument { kind, .. }) if kind == forms));
    }
}

#[cfg(feature = "serde")]
mod serde_shape {
    use super::*;
    use serde::de::value::{Error, MapDeserializer};
    use serde::de::{Deserialize, Deserializer, IntoDeserializer, Visitor};

    /// A JSON-like value: `serde_json` is not a dependency of this crate.
    enum Json {
        Str(&'static str),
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
    fn insert_toc_and_insert_sdt_read_with_their_defaults() {
        assert_eq!(read("insert_toc", Vec::new()), toc(None, 1, 3, true));

        let kind = |name| ("kind", Json::Object(vec![("kind", Json::Str(name))]));
        let bare = |kind| DocEdit::InsertSdt {
            after_path: None,
            in_paragraph: None,
            at_char: None,
            kind,
            alias: None,
            tag: None,
            placeholder: None,
            lock: SdtLock::Unlocked,
            value: None,
        };
        let list = SdtInsertKind::Dropdown {
            options: Vec::new(),
            combo_box: false,
        };
        assert_eq!(read("insert_sdt", vec![kind("dropdown")]), bare(list));
        let picked = SdtInsertKind::Date { format: None };
        assert_eq!(read("insert_sdt", vec![kind("date")]), bare(picked));
        for (name, made) in [
            ("checkbox", SdtInsertKind::Checkbox),
            ("plain_text", SdtInsertKind::PlainText),
            ("rich_text", SdtInsertKind::RichText),
        ] {
            assert_eq!(read("insert_sdt", vec![kind(name)]), bare(made));
        }

        let locked = vec![kind("plain_text"), ("lock", Json::Str("content_locked"))];
        let DocEdit::InsertSdt { lock, .. } = read("insert_sdt", locked) else {
            panic!("expected an insert");
        };
        assert_eq!(lock, SdtLock::ContentLocked);
    }
}
