//! v0.10.0 review and metadata edits: EditComment keeps a comment's ids and thread, the core
//! properties part is written and created, and <w:trackRevisions> and <w:documentProtection> are
//! set in the settings part, also on a protected document that is being unprotected.

use bitefoundry_docx::{
    CoreProperties, DocEdit, DocumentProtection, DocxDocument, DocxError, EditOptions,
    ProtectionKind,
};
use bitefoundry_opc::{OpcConfig, OpcPackage};

const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const W: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
const W14: &str = r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml""#;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG_REL: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const CORE_CT: &str = "application/vnd.openxmlformats-package.core-properties+xml";
const CP: &str = r#"xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/""#;
const MAIN: &str = "word/document.xml";
const SETTINGS: &str = "word/settings.xml";
const COMMENTS: &str = "word/comments.xml";
const EXTENDED: &str = "word/commentsExtended.xml";
const IDS: &str = "word/commentsIds.xml";
const EXTENSIBLE: &str = "word/commentsExtensible.xml";
const CORE: &str = "docProps/core.xml";
const ROOT_RELS: &str = "_rels/.rels";
const TYPES: &str = "[Content_Types].xml";
const OLD: &str = "2026-12-06T00:00:00Z";
const NEW: &str = "2026-12-12T09:30:00Z";

fn open(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

/// A one-paragraph document. main_rels are the relationships of the main part and root_rels
/// further ones of the package, both as (type suffix, target); parts are stored as written.
fn doc(
    main_rels: &[(&str, &str)],
    root_rels: &[(&str, &str)],
    parts: &[(&str, &[u8])],
) -> DocxDocument {
    let rels = |base: &str, list: &[(&str, &str)], first: usize| {
        let mut out = String::new();
        for (i, (kind, target)) in list.iter().enumerate() {
            out += &format!(
                r#"<Relationship Id="rId{}" Type="{base}/{kind}" Target="{target}"/>"#,
                first + i
            );
        }
        out
    };
    let types = format!(
        r#"{HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="{CT}.document.main+xml"/></Types>"#
    );
    let root = format!(
        r#"{HEAD}<Relationships xmlns="{PKG_REL}"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/>{}</Relationships>"#,
        rels(PKG_REL, root_rels, 2)
    );
    let main_rels = format!(
        r#"{HEAD}<Relationships xmlns="{PKG_REL}">{}</Relationships>"#,
        rels(REL, main_rels, 1)
    );
    let body = r#"<w:p><w:commentRangeStart w:id="3"/><w:r><w:t>제1조 목적</w:t></w:r><w:commentRangeEnd w:id="3"/><w:r><w:commentReference w:id="3"/></w:r></w:p>"#;
    let main = format!("{HEAD}<w:document {W}><w:body>{body}</w:body></w:document>");
    let mut entries: Vec<(&str, &[u8])> = vec![
        (TYPES, types.as_bytes()),
        (ROOT_RELS, root.as_bytes()),
        ("word/_rels/document.xml.rels", main_rels.as_bytes()),
        (MAIN, main.as_bytes()),
    ];
    entries.extend(parts.iter().copied());
    open(
        OpcPackage::create(&entries)
            .unwrap()
            .source_bytes()
            .to_vec(),
    )
}

fn part(doc: &DocxDocument, name: &str) -> String {
    String::from_utf8(doc.read_part_bytes(name).unwrap()).unwrap()
}

fn stamped() -> EditOptions {
    EditOptions {
        timestamp_utc: Some(NEW.to_string()),
        ..EditOptions::default()
    }
}

fn force() -> EditOptions {
    EditOptions {
        force_unprotect: true,
        ..EditOptions::default()
    }
}

fn apply(doc: &DocxDocument, edits: &[DocEdit], opts: &EditOptions) -> DocxDocument {
    let (bytes, outcome) = doc.apply_edits_bytes(edits, opts).unwrap();
    assert_eq!(outcome.applied, edits.len());
    open(bytes)
}

fn some(text: &str) -> Option<String> {
    Some(text.to_string())
}

// ---- EditComment ----

/// Comment 3 (two paragraphs, resolved, with a durable id) and its reply 4.
fn commented() -> DocxDocument {
    let comments = format!(
        r#"{HEAD}<w:comments {W} {W14}><w:comment w:id="3" w:author="박편집" w:date="{OLD}" w:initials="박"><w:p w14:paraId="0000000A"><w:r><w:t>첫 줄</w:t></w:r></w:p><w:p w14:paraId="1A2B3C4D"><w:r><w:t>옛 의견</w:t></w:r></w:p></w:comment><w:comment w:id="4" w:author="김검토" w:date="{OLD}"><w:p w14:paraId="2B3C4D5E"><w:r><w:t>답글</w:t></w:r></w:p></w:comment></w:comments>"#
    );
    let extended = format!(
        r#"{HEAD}<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w15:commentEx w15:paraId="1A2B3C4D" w15:done="1"/><w15:commentEx w15:paraId="2B3C4D5E" w15:paraIdParent="1A2B3C4D" w15:done="0"/></w15:commentsEx>"#
    );
    let ids = format!(
        r#"{HEAD}<w16cid:commentsIds xmlns:w16cid="http://schemas.microsoft.com/office/word/2016/wordml/cid"><w16cid:commentId w16cid:paraId="1A2B3C4D" w16cid:durableId="5E6F7081"/><w16cid:commentId w16cid:paraId="2B3C4D5E" w16cid:durableId="6F708192"/></w16cid:commentsIds>"#
    );
    let extensible = format!(
        r#"{HEAD}<w16cex:commentsExtensible xmlns:w16cex="http://schemas.microsoft.com/office/word/2018/wordml/cex"><w16cex:commentExtensible w16cex:durableId="5E6F7081" w16cex:dateUtc="{OLD}"/><w16cex:commentExtensible w16cex:durableId="6F708192" w16cex:dateUtc="{OLD}"/></w16cex:commentsExtensible>"#
    );
    doc(
        &[("comments", "comments.xml")],
        &[],
        &[
            (COMMENTS, comments.as_bytes()),
            (EXTENDED, extended.as_bytes()),
            (IDS, ids.as_bytes()),
            (EXTENSIBLE, extensible.as_bytes()),
        ],
    )
}

fn edit_comment(id: &str, text: &str) -> DocEdit {
    DocEdit::EditComment {
        id: id.to_string(),
        text: text.to_string(),
    }
}

#[test]
fn edit_comment_keeps_ids_and_thread_and_takes_the_given_date() {
    let before = commented();
    let after = apply(
        &before,
        &[edit_comment("3", "새 의견 <1>\n둘째 줄")],
        &stamped(),
    );

    let c = after.comments().iter().find(|c| c.id == "3").unwrap();
    assert_eq!(c.text, "새 의견 <1>\n둘째 줄");
    assert_eq!(c.para_id.as_deref(), Some("1A2B3C4D"));
    assert_eq!(c.durable_id.as_deref(), Some("5E6F7081"));
    assert_eq!(c.author.as_deref(), Some("박편집"));
    assert_eq!(c.initials.as_deref(), Some("박"));
    assert_eq!(c.date.as_deref(), Some(NEW));
    assert!(c.resolved);
    assert_eq!(c.anchor_path.as_deref(), Some("/body/p[1]"));
    let reply = after.comments().iter().find(|c| c.id == "4").unwrap();
    assert_eq!(reply.parent_id.as_deref(), Some("3"));
    assert_eq!(
        (reply.text.as_str(), reply.date.as_deref()),
        ("답글", Some(OLD))
    );

    let comments = part(&after, COMMENTS);
    assert!(comments.contains(&format!(
        r#"<w:comment w:id="3" w:author="박편집" w:date="{NEW}" w:initials="박"><w:p>"#
    )));
    assert_eq!(comments.matches("w14:paraId=").count(), 2);
    assert!(!comments.contains("0000000A") && !comments.contains("옛 의견"));
    assert_eq!(
        part(&after, EXTENSIBLE),
        part(&before, EXTENSIBLE).replacen(OLD, NEW, 1)
    );
    for untouched in [EXTENDED, IDS, MAIN] {
        assert_eq!(part(&after, untouched), part(&before, untouched));
    }
}

#[test]
fn edit_comment_without_a_timestamp_leaves_both_dates() {
    let before = commented();
    let after = apply(
        &before,
        &[edit_comment("4", "고친 답글")],
        &EditOptions::default(),
    );
    let reply = after.comments().iter().find(|c| c.id == "4").unwrap();
    assert_eq!(
        (reply.text.as_str(), reply.date.as_deref()),
        ("고친 답글", Some(OLD))
    );
    assert_eq!(reply.durable_id.as_deref(), Some("6F708192"));
    assert_eq!(part(&after, EXTENSIBLE), part(&before, EXTENSIBLE));
}

#[test]
fn edit_comment_dates_a_comment_that_had_no_date_and_no_para_id() {
    let comments =
        format!(r#"{HEAD}<w:comments {W}><w:comment w:id="3" w:author="박편집"/></w:comments>"#);
    let before = doc(
        &[("comments", "comments.xml")],
        &[],
        &[(COMMENTS, comments.as_bytes())],
    );
    let after = apply(&before, &[edit_comment("3", "메모")], &stamped());
    assert!(part(&after, COMMENTS).contains(&format!(
        r#"<w:comment w:id="3" w:author="박편집" w:date="{NEW}"><w:p><w:r><w:t xml:space="preserve">메모</w:t></w:r></w:p></w:comment>"#
    )));
    assert_eq!(after.comments()[0].text, "메모");
}

#[test]
fn edit_comment_refuses_an_unknown_or_empty_id_and_illegal_text() {
    let doc = commented();
    let run = |edit: DocEdit| doc.apply_edits_bytes(&[edit], &EditOptions::default());
    assert!(matches!(
        run(edit_comment("9", "x")),
        Err(DocxError::TargetNotFound(_))
    ));
    assert!(matches!(
        run(edit_comment(" ", "x")),
        Err(DocxError::InvalidEdit(_))
    ));
    assert!(matches!(
        run(edit_comment("3", "\u{1}")),
        Err(DocxError::InvalidEdit(_))
    ));
}

// ---- core properties ----

fn full() -> CoreProperties {
    CoreProperties {
        title: some("용역 계약서 & 부속서"),
        creator: some("홍길동"),
        subject: some("2026년 유지보수"),
        description: some("갑 <-> 을"),
        keywords: some("계약; 유지보수"),
        last_modified_by: some("김변호사"),
        category: some("계약"),
        content_status: some("초안"),
        created: some("2026-12-01T09:00:00Z"),
        modified: some(NEW),
        revision: some("7"),
    }
}

#[test]
fn set_core_properties_creates_the_part_with_its_relationship_and_content_type() {
    let before = doc(&[], &[], &[]);
    assert_eq!(before.core_properties(), CoreProperties::default());
    let set = DocEdit::SetCoreProperties(full());
    // the second edit of the batch finds what the first one staged
    let after = apply(&before, &[set.clone(), set], &EditOptions::default());
    assert_eq!(after.core_properties(), full());

    let rel = format!(
        r#"<Relationship Id="rId2" Type="{PKG_REL}/metadata/core-properties" Target="docProps/core.xml"/>"#
    );
    assert_eq!(part(&after, ROOT_RELS).matches(&rel).count(), 1);
    assert_eq!(part(&after, ROOT_RELS).matches("<Relationship ").count(), 2);
    let over = format!(r#"<Override PartName="/docProps/core.xml" ContentType="{CORE_CT}"/>"#);
    assert_eq!(part(&after, TYPES).matches(&over).count(), 1);
    let core = part(&after, CORE);
    assert!(core.contains("<dc:title>용역 계약서 &amp; 부속서</dc:title>"));
    assert!(core.contains(&format!(
        r#"<dcterms:modified xsi:type="dcterms:W3CDTF">{NEW}</dcterms:modified>"#
    )));
    assert_eq!(core.matches("<dc:title>").count(), 1);
}

#[test]
fn set_core_properties_updates_in_place_and_keeps_what_it_does_not_model() {
    let core = format!(
        "\u{FEFF}{HEAD}<cp:coreProperties {CP}><dc:title xml:lang=\"ko\">옛 제목</dc:title><dc:creator/><cp:version>1.0</cp:version><cp:keywords>옛</cp:keywords><cp:keywords>더 옛</cp:keywords><dc:language>ko-KR</dc:language></cp:coreProperties>"
    );
    let before = doc(
        &[],
        &[("metadata/core-properties", "docProps/core.xml")],
        &[(CORE, core.as_bytes())],
    );
    let wanted = CoreProperties {
        title: some("새 제목"),
        creator: some("홍길동"),
        created: some("2026-12-01"),
        ..CoreProperties::default()
    };
    let after = apply(
        &before,
        &[DocEdit::SetCoreProperties(wanted.clone())],
        &EditOptions::default(),
    );
    assert_eq!(after.core_properties(), wanted);
    let expected = format!(
        "\u{FEFF}{HEAD}<cp:coreProperties {CP}><dc:title xml:lang=\"ko\">새 제목</dc:title><dc:creator>홍길동</dc:creator><cp:version>1.0</cp:version><dc:language>ko-KR</dc:language><dcterms:created xmlns:dcterms=\"http://purl.org/dc/terms/\" xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\" xsi:type=\"dcterms:W3CDTF\">2026-12-01</dcterms:created></cp:coreProperties>"
    );
    assert_eq!(part(&after, CORE), expected);
    assert_eq!(part(&after, ROOT_RELS), part(&before, ROOT_RELS));

    let cleared = apply(
        &after,
        &[DocEdit::SetCoreProperties(CoreProperties::default())],
        &EditOptions::default(),
    );
    assert_eq!(cleared.core_properties(), CoreProperties::default());
    assert!(part(&cleared, CORE).contains(
        "<cp:version>1.0</cp:version><dc:language>ko-KR</dc:language></cp:coreProperties>"
    ));
}

#[test]
fn set_core_properties_fills_a_self_closing_root_and_refuses_a_bad_date() {
    let core = format!("{HEAD}<cp:coreProperties {CP}/>");
    let before = doc(
        &[],
        &[("metadata/core-properties", "docProps/core.xml")],
        &[(CORE, core.as_bytes())],
    );
    let wanted = CoreProperties {
        keywords: some("계약"),
        ..CoreProperties::default()
    };
    let after = apply(
        &before,
        &[DocEdit::SetCoreProperties(wanted.clone())],
        &EditOptions::default(),
    );
    assert_eq!(after.core_properties(), wanted);
    assert!(part(&after, CORE).ends_with("<cp:keywords>계약</cp:keywords></cp:coreProperties>"));

    let bad = CoreProperties {
        modified: some("어제"),
        ..CoreProperties::default()
    };
    let refused =
        before.apply_edits_bytes(&[DocEdit::SetCoreProperties(bad)], &EditOptions::default());
    assert!(matches!(refused, Err(DocxError::InvalidEdit(_))));
}

// ---- track revisions ----

fn with_settings(inner: &str) -> DocxDocument {
    let settings = format!("{HEAD}<w:settings {W}>{inner}</w:settings>");
    doc(
        &[("settings", "settings.xml")],
        &[],
        &[(SETTINGS, settings.as_bytes())],
    )
}

fn track(enabled: bool) -> DocEdit {
    DocEdit::SetTrackRevisions { enabled }
}

#[test]
fn track_revisions_is_read_and_written_at_its_schema_position() {
    let tail = r#"<w:defaultTabStop w:val="800"/><w:compat/>"#;
    let before = with_settings(&format!(r#"<w:zoom w:percent="100"/>{tail}"#));
    assert!(!before.track_revisions());
    let on = apply(&before, &[track(true)], &EditOptions::default());
    assert!(on.track_revisions());
    assert!(part(&on, SETTINGS).contains(&format!(
        r#"<w:zoom w:percent="100"/><w:trackRevisions/>{tail}</w:settings>"#
    )));
    let off = apply(&on, &[track(false)], &EditOptions::default());
    assert!(!off.track_revisions());
    assert_eq!(part(&off, SETTINGS), part(&before, SETTINGS));

    for off in ["0", "false"] {
        let explicit = with_settings(&format!(r#"<w:trackRevisions w:val="{off}"/>{tail}"#));
        assert!(!explicit.track_revisions());
        let on = apply(&explicit, &[track(true)], &EditOptions::default());
        assert!(part(&on, SETTINGS).contains(&format!("<w:settings {W}><w:trackRevisions/>{tail}")));
    }
}

#[test]
fn track_revisions_creates_the_settings_part_of_a_document_without_one() {
    let before = doc(&[], &[], &[]);
    assert!(!before.track_revisions());
    let after = apply(&before, &[track(true)], &EditOptions::default());
    assert!(after.track_revisions());
    assert!(part(&after, SETTINGS).ends_with("<w:trackRevisions/></w:settings>"));
    assert!(part(&after, TYPES).contains(r#"PartName="/word/settings.xml""#));
}

// ---- document protection ----

const HASHED: &str = r#"<w:documentProtection w:edit="readOnly" w:enforcement="1" w:cryptSpinCount="100000" w:hash="q1w2e3r4t5y6u7i8o9p0==" w:salt="c2FsdHNhbHQ="/>"#;

fn read_only() -> DocxDocument {
    with_settings(&format!(
        r#"<w:zoom w:percent="100"/>{HASHED}<w:defaultTabStop w:val="800"/>"#
    ))
}

fn protect(kind: ProtectionKind, formatting: bool) -> DocEdit {
    DocEdit::SetDocumentProtection {
        protection: Some(DocumentProtection {
            kind,
            enforced: true,
            formatting,
        }),
    }
}

#[test]
fn forced_set_document_protection_on_a_read_only_document_leaves_exactly_the_new_one() {
    let before = read_only();
    let edits = [protect(ProtectionKind::TrackedChanges, false)];
    let after = apply(&before, &edits, &force());
    assert_eq!(
        after.protection(),
        Some(&DocumentProtection {
            kind: ProtectionKind::TrackedChanges,
            enforced: true,
            formatting: false,
        })
    );
    let settings = part(&after, SETTINGS);
    assert_eq!(settings.matches("<w:documentProtection").count(), 1);
    assert!(settings.contains(
        r#"<w:zoom w:percent="100"/><w:documentProtection w:edit="trackedChanges" w:enforcement="1"/><w:defaultTabStop w:val="800"/>"#
    ));
    assert!(!settings.contains("w:hash"));
}

#[test]
fn enforced_protection_refuses_protection_and_tracking_edits_without_force() {
    let none_enforced = with_settings(r#"<w:documentProtection w:edit="none" w:enforcement="1"/>"#);
    for doc in [read_only(), none_enforced] {
        let kind = doc.protection().unwrap().kind;
        let unset = DocEdit::SetDocumentProtection { protection: None };
        for edit in [
            protect(ProtectionKind::Comments, false),
            unset,
            track(false),
        ] {
            match doc.apply_edits_bytes(&[edit], &EditOptions::default()) {
                Err(DocxError::ProtectedDocument { kind: refused, .. }) => {
                    assert_eq!(refused, kind)
                }
                other => panic!(
                    "expected a protection refusal, got {:?}",
                    other.map(|r| r.1)
                ),
            }
        }
    }
}

#[test]
fn forced_removal_and_forced_tracking_both_drop_the_old_protection() {
    let before = read_only();
    let unset = DocEdit::SetDocumentProtection { protection: None };
    let bare = part(&before, SETTINGS).replace(HASHED, "");
    let after = apply(&before, &[unset], &force());
    assert!(after.protection().is_none());
    assert_eq!(part(&after, SETTINGS), bare);

    let tracked = apply(&before, &[track(true)], &force());
    assert!(tracked.protection().is_none() && tracked.track_revisions());
    assert_eq!(
        part(&tracked, SETTINGS),
        bare.replace("<w:defaultTabStop", "<w:trackRevisions/><w:defaultTabStop")
    );
}

#[test]
fn an_unprotected_document_takes_a_protection_and_then_obeys_it() {
    let before = doc(&[], &[], &[]);
    let after = apply(
        &before,
        &[protect(ProtectionKind::Comments, true)],
        &EditOptions::default(),
    );
    assert_eq!(
        after.protection(),
        Some(&DocumentProtection {
            kind: ProtectionKind::Comments,
            enforced: true,
            formatting: true,
        })
    );
    assert!(part(&after, SETTINGS).contains(
        r#"<w:documentProtection w:edit="comments" w:formatting="1" w:enforcement="1"/>"#
    ));
    let refused = after.apply_edits_bytes(&[track(true)], &EditOptions::default());
    assert!(matches!(refused, Err(DocxError::ProtectedDocument { .. })));
    // core properties are not a comment edit
    let props = DocEdit::SetCoreProperties(full());
    let refused = after.apply_edits_bytes(&[props], &EditOptions::default());
    assert!(matches!(refused, Err(DocxError::ProtectedDocument { .. })));
}

#[cfg(feature = "serde")]
#[test]
fn the_new_edits_deserialize_from_their_tagged_form() {
    use serde::de::value::{Error, MapDeserializer};
    use serde::Deserialize;

    // the crate has no JSON dependency: this map stands for
    // {"op": "set_core_properties", "title": "제목"}
    let map = [("op", "set_core_properties"), ("title", "제목")];
    let edit = DocEdit::deserialize(MapDeserializer::<_, Error>::new(map.into_iter())).unwrap();
    let wanted = CoreProperties {
        title: some("제목"),
        ..CoreProperties::default()
    };
    assert_eq!(edit, DocEdit::SetCoreProperties(wanted));
    let map = [("op", "edit_comment"), ("id", "3"), ("text", "메모")];
    let edit = DocEdit::deserialize(MapDeserializer::<_, Error>::new(map.into_iter())).unwrap();
    assert_eq!(edit, edit_comment("3", "메모"));
    let map = [("op", "set_document_protection")];
    let edit = DocEdit::deserialize(MapDeserializer::<_, Error>::new(map.into_iter())).unwrap();
    assert_eq!(edit, DocEdit::SetDocumentProtection { protection: None });
}
