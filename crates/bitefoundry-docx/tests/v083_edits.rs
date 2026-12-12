//! v0.8.3 structural edits: `DeleteParagraph` keeps section breaks, cell tails and the package
//! clean; `DeleteTable`; `InsertParagraphAfter` with a style and a list in one edit.

use bitefoundry_docx::{
    BodyBlock, DocEdit, DocxDocument, DocxError, EditOptions, ListKind, ListSpec, ProtectionKind,
    StyledRunInput,
};
use bitefoundry_opc::{OpcConfig, OpcPackage, PackagePatch};

const DOC: &str = "word/document.xml";
const DOC_RELS: &str = "word/_rels/document.xml.rels";
const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RELS_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const NS: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
const DML: &str = "http://schemas.openxmlformats.org/drawingml/2006";
const SECT: &str = r#"<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>"#;

/// A package whose body is `body`, whose main part has the relationships `rels`, and which
/// carries the `extra` parts as written.
fn package(body: &str, rels: &str, extra: &[(&str, &str)]) -> Vec<u8> {
    let settings = r#"<Override PartName="/word/settings.xml" ContentType="{CT}.settings+xml"/>"#;
    let settings = match extra.iter().any(|(name, _)| *name == "word/settings.xml") {
        true => settings.replace("{CT}", CT),
        false => String::new(),
    };
    let types = format!(
        r#"{HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="{CT}.document.main+xml"/>{settings}</Types>"#
    );
    let root = format!(
        r#"{HEAD}<Relationships xmlns="{RELS_NS}"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>"#
    );
    let rels = rels_part(rels);
    let main = main(body);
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

fn main(body: &str) -> String {
    format!("{HEAD}<w:document {NS}><w:body>{body}</w:body></w:document>")
}

fn rels_part(rels: &str) -> String {
    format!(r#"{HEAD}<Relationships xmlns="{RELS_NS}">{rels}</Relationships>"#)
}

fn rel(id: &str, kind: &str, target: &str) -> String {
    format!(r#"<Relationship Id="{id}" Type="{REL}/{kind}" Target="{target}"/>"#)
}

fn para(text: &str) -> String {
    format!("<w:p><w:r><w:t>{text}</w:t></w:r></w:p>")
}

/// A paragraph that ends a section.
fn section_end(text: &str) -> String {
    format!("<w:p><w:pPr>{SECT}</w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>")
}

fn table(cell: &str) -> String {
    format!("<w:tbl><w:tr><w:tc>{cell}</w:tc></w:tr></w:tbl>")
}

/// A paragraph holding one inline picture whose blip embeds `rel_id`.
fn picture(rel_id: &str) -> String {
    format!(
        r#"<w:p><w:r><w:drawing><wp:inline xmlns:wp="{DML}/wordprocessingDrawing"><wp:extent cx="10" cy="10"/><wp:docPr id="1" name="p"/><a:graphic xmlns:a="{DML}/main"><a:graphicData uri="{DML}/picture"><pic:pic xmlns:pic="{DML}/picture"><pic:blipFill><a:blip r:embed="{rel_id}"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>"#
    )
}

fn open(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

fn part(bytes: &[u8], name: &str) -> Option<String> {
    let package = OpcPackage::from_bytes(bytes.to_vec(), OpcConfig::default()).unwrap();
    package
        .has_part(name)
        .then(|| String::from_utf8(package.read_part(name).unwrap()).unwrap())
}

fn delete_paragraph(path: &str) -> DocEdit {
    let path = path.to_string();
    DocEdit::DeleteParagraph { path }
}

fn delete_table(path: &str) -> DocEdit {
    let path = path.to_string();
    DocEdit::DeleteTable { path }
}

fn try_apply(body: &str, edit: DocEdit) -> Result<Vec<u8>, DocxError> {
    let doc = open(package(body, "", &[]));
    let saved = doc.apply_edits_bytes(&[edit], &EditOptions::default());
    saved.map(|(bytes, _)| bytes)
}

/// The main part after `edit` ran on a document whose body is `body`; the result opens again.
fn edited(body: &str, edit: DocEdit) -> String {
    let saved = try_apply(body, edit).unwrap();
    open(saved.clone());
    part(&saved, DOC).unwrap()
}

#[track_caller]
fn refused(body: &str, edit: DocEdit) -> String {
    match try_apply(body, edit) {
        Err(DocxError::InvalidEdit(message)) => message,
        Err(other) => panic!("expected an invalid edit, got {other}"),
        Ok(_) => panic!("expected an invalid edit, got success"),
    }
}

// ---- DeleteParagraph ----

#[test]
fn deleting_the_paragraph_after_a_nested_table_leaves_the_cell_ending_with_a_paragraph() {
    let nested = table(&para("inner"));
    let cell = format!("{}{nested}{}", para("first"), para("last"));
    let body = format!("{}{}", table(&cell), para("after"));
    let out = edited(&body, delete_paragraph("/body/tbl[1]/tr[1]/tc[1]/p[2]"));
    let cell = format!("{}{nested}<w:p/>", para("first"));
    assert_eq!(out, main(&format!("{}{}", table(&cell), para("after"))));
}

#[test]
fn a_deleted_section_end_hands_its_section_break_to_the_paragraph_before_it() {
    let body = format!("{}{}", para("kept"), section_end("gone"));
    let out = edited(&body, delete_paragraph("/body/p[2]"));
    assert_eq!(out, main(&section_end("kept")));

    // an empty paragraph before it is rewritten once, with the break in it
    let body = format!("<w:p/>{}", section_end("gone"));
    let out = edited(&body, delete_paragraph("/body/p[2]"));
    assert_eq!(out, main(&format!("<w:p><w:pPr>{SECT}</w:pPr></w:p>")));
}

#[test]
fn a_section_end_with_no_paragraph_right_before_it_is_not_deleted() {
    let after_table = format!("{}{}{}", para("a"), table(&para("c")), section_end("b"));
    let two_ends = format!("{}{}", section_end("a"), section_end("b"));
    for (body, path) in [
        (after_table.as_str(), "/body/p[2]"),
        (section_end("only").as_str(), "/body/p[1]"),
        (two_ends.as_str(), "/body/p[2]"),
    ] {
        let source = package(body, "", &[]);
        let doc = open(source.clone());
        let message = refused(body, delete_paragraph(path));
        assert!(message.contains(r#"set --text """#), "{message}");
        assert_eq!(doc.source_bytes(), source.as_slice());
        // the same paragraph without the break goes
        let plain = body.replace(&format!("<w:pPr>{SECT}</w:pPr>"), "");
        try_apply(&plain, delete_paragraph(path)).unwrap();
    }
}

// ---- orphaned media ----

#[test]
fn deleting_a_paragraph_or_a_table_with_an_image_drops_the_image_part_and_its_relationship() {
    let rels = format!(
        "{}{}",
        rel("rId5", "image", "media/image1.png"),
        rel("rId6", "image", "media/image2.png")
    );
    let extra = [
        ("word/media/image1.png", "one"),
        ("word/media/image2.png", "two"),
    ];
    let in_table = format!("{}{}", table(&picture("rId5")), picture("rId6"));
    let last_row = DocEdit::TableDeleteRow {
        table_path: "/body/tbl[1]".to_string(),
        row: 1,
    };
    for (body, edit) in [
        (
            format!("{}{}", picture("rId5"), picture("rId6")),
            delete_paragraph("/body/p[1]"),
        ),
        (in_table.clone(), delete_table("/body/tbl[1]")),
        (in_table, last_row),
    ] {
        let doc = open(package(&body, &rels, &extra));
        let (saved, _) = doc
            .apply_edits_bytes(&[edit], &EditOptions::default())
            .unwrap();
        assert_eq!(part(&saved, "word/media/image1.png"), None);
        assert_eq!(
            part(&saved, "word/media/image2.png").as_deref(),
            Some("two")
        );
        let kept = rels_part(&rel("rId6", "image", "media/image2.png"));
        assert_eq!(part(&saved, DOC_RELS).unwrap(), kept);
        assert_eq!(part(&saved, DOC).unwrap(), main(&picture("rId6")));
    }
}

// ---- DeleteTable ----

#[test]
fn delete_table_removes_the_table_and_keeps_a_paragraph_in_an_emptied_body() {
    let body = format!("{}{}", para("kept"), table(&para("cell")));
    let out = edited(&body, delete_table("/body/tbl[1]"));
    assert_eq!(out, main(&para("kept")));

    let out = edited(&table(&para("cell")), delete_table("/body/tbl[1]"));
    assert_eq!(out, main("<w:p/>"));

    let message = refused(&body, delete_table("/body/p[1]"));
    assert!(message.contains("not a table"), "{message}");
}

#[test]
fn delete_table_is_refused_on_a_read_only_document_and_tracked_under_tracked_changes() {
    let body = format!("{}{}", para("kept"), table(&para("cell")));
    let rels = rel("rId9", "settings", "settings.xml");
    let protected = |edit: &str| {
        let settings = format!(
            r#"{HEAD}<w:settings {NS}><w:documentProtection w:edit="{edit}" w:enforcement="1"/></w:settings>"#
        );
        open(package(&body, &rels, &[("word/settings.xml", &settings)]))
    };
    let delete_col = DocEdit::TableDeleteCol {
        table_path: "/body/tbl[1]".to_string(),
        col: 1,
    };
    for (edit, kind, op) in [
        (
            "readOnly",
            ProtectionKind::ReadOnly,
            delete_table("/body/tbl[1]"),
        ),
        ("trackedChanges", ProtectionKind::TrackedChanges, delete_col),
    ] {
        match protected(edit).apply_edits_bytes(&[op], &EditOptions::default()) {
            Err(DocxError::ProtectedDocument { kind: got, .. }) => assert_eq!(got, kind),
            Err(other) => panic!("expected a protection refusal, got {other}"),
            Ok(_) => panic!("expected a protection refusal, got success"),
        }
    }

    // under trackedChanges the table stays, its row a tracked deletion, and so does the protection
    let options = EditOptions {
        timestamp_utc: Some("2026-02-02T00:00:00Z".to_string()),
        ..EditOptions::default()
    };
    let edits = [delete_table("/body/tbl[1]")];
    let doc = protected("trackedChanges");
    let (saved, outcome) = doc.apply_edits_bytes(&edits, &options).unwrap();
    assert_eq!(outcome.tracked_revisions_added, 1);
    let del = r#"<w:trPr><w:del w:id="1" w:author="user" w:date="2026-02-02T00:00:00Z"/></w:trPr>"#;
    let row = format!(
        "<w:tbl><w:tr>{del}<w:tc>{}</w:tc></w:tr></w:tbl>",
        para("cell")
    );
    assert_eq!(
        part(&saved, DOC).unwrap(),
        main(&format!("{}{row}", para("kept")))
    );
    let settings = part(&saved, "word/settings.xml").unwrap();
    assert!(settings.contains(r#"<w:documentProtection w:edit="trackedChanges""#));
    assert_eq!(
        open(saved).protection().map(|p| p.kind),
        Some(ProtectionKind::TrackedChanges)
    );
}

// ---- InsertParagraphAfter ----

#[test]
fn insert_paragraph_after_makes_a_styled_list_paragraph_in_one_edit() {
    let blank = DocxDocument::create_blank().unwrap();
    let insert = DocEdit::InsertParagraphAfter {
        after_path: Some("/body/p[1]".to_string()),
        runs: vec![StyledRunInput {
            text: "인용".to_string(),
            ..StyledRunInput::default()
        }],
        heading_level: None,
        align: None,
        style_id: Some("Quote".to_string()),
        list: Some(ListSpec {
            kind: ListKind::Bullet,
            level: 1,
            num_id: None,
            start_override: None,
        }),
    };
    let (saved, outcome) = blank
        .apply_edits_bytes(&[insert], &EditOptions::default())
        .unwrap();
    assert_eq!(outcome.created_paths, ["/body/p[2]"]);
    let doc = open(saved);
    let [BodyBlock::Paragraph(_), BodyBlock::Paragraph(new)] = doc.blocks() else {
        panic!("expected two paragraphs, got {:?}", doc.blocks());
    };
    assert_eq!(new.text, "인용");
    assert_eq!(new.style.as_deref(), Some("Quote"));
    let list = new.list.as_ref().expect("the new paragraph is a list item");
    assert_eq!((list.ilvl, list.ordered), (1, false));
}

#[test]
fn insert_paragraph_after_checks_its_style_and_list_before_anything_runs() {
    let insert = |style_id: Option<&str>, level| DocEdit::InsertParagraphAfter {
        after_path: None,
        runs: Vec::new(),
        heading_level: None,
        align: None,
        style_id: style_id.map(str::to_string),
        list: Some(ListSpec {
            kind: ListKind::Decimal,
            level,
            num_id: None,
            start_override: None,
        }),
    };
    let body = para("a");
    assert!(refused(&body, insert(Some(" "), 0)).contains("style id is empty"));
    assert!(refused(&body, insert(None, 9)).contains("0..=8"));
}

#[cfg(feature = "serde")]
mod serde_shape {
    use super::*;
    use serde::de::value::{Error, MapDeserializer, SeqDeserializer};
    use serde::de::{Deserialize, Deserializer, IntoDeserializer, Visitor};

    /// A JSON-like value: `serde_json` is not a dependency of this crate.
    enum Json {
        Str(&'static str),
        Array(Vec<Json>),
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
                Json::Array(items) => visitor.visit_seq(SeqDeserializer::new(items.into_iter())),
                Json::Object(fields) => visitor.visit_map(MapDeserializer::new(fields.into_iter())),
            }
        }
        serde::forward_to_deserialize_any! {
            bool i8 i16 i32 i64 i128 u8 u16 u32 u64 u128 f32 f64 char str string bytes byte_buf
            option unit unit_struct newtype_struct seq tuple tuple_struct map struct enum
            identifier ignored_any
        }
    }

    fn insert(extra: Vec<(&'static str, Json)>) -> DocEdit {
        let mut fields = vec![
            ("op", Json::Str("insert_paragraph_after")),
            ("runs", Json::Array(Vec::new())),
        ];
        fields.extend(extra);
        DocEdit::deserialize(Json::Object(fields)).unwrap()
    }

    #[test]
    fn insert_paragraph_after_reads_with_and_without_the_new_fields() {
        let legacy = DocEdit::InsertParagraphAfter {
            after_path: None,
            runs: Vec::new(),
            heading_level: None,
            align: None,
            style_id: None,
            list: None,
        };
        assert_eq!(insert(Vec::new()), legacy);

        let list = Json::Object(vec![("kind", Json::Str("bullet"))]);
        let styled = insert(vec![("style_id", Json::Str("Quote")), ("list", list)]);
        let DocEdit::InsertParagraphAfter { style_id, list, .. } = styled else {
            panic!("expected an insert, got {styled:?}");
        };
        assert_eq!(style_id.as_deref(), Some("Quote"));
        let (kind, level, num_id) = (ListKind::Bullet, 0, None);
        assert_eq!(
            list,
            Some(ListSpec {
                kind,
                level,
                num_id,
                start_override: None,
            })
        );

        let delete = vec![
            ("op", Json::Str("delete_table")),
            ("path", Json::Str("/body/tbl[1]")),
        ];
        let delete = DocEdit::deserialize(Json::Object(delete)).unwrap();
        assert_eq!(delete, delete_table("/body/tbl[1]"));
    }
}
