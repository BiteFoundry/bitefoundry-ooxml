//! v0.9.0 tracked formatting: <w:pPrChange> from SetParagraphProps / SetParagraphStyle /
//! SetParagraphList / SetParagraph and <w:rPrChange> from SetParagraph, each of which a reject
//! undoes, plus the tracking a pending record switches on and trackedChanges protection.

use bitefoundry_docx::{
    DocEdit, DocxDocument, DocxError, EditOptions, ListKind, ListSpec, ParagraphAlign, PropChange,
    ProtectionKind, RevisionKind, StyledRunInput,
};
use bitefoundry_opc::{OpcConfig, OpcPackage};

const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const W: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RELS_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const MAIN: &str = "word/document.xml";
const STYLES: &str = r#"<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="MyQuote"><w:name w:val="My Quote"/><w:basedOn w:val="Normal"/></w:style>"#;
const NUMBERING: &str = r#"<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>"#;
const SECT: &str = r#"<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>"#;
const BY: &str = r#"w:author="reviewer" w:date="2026-01-01T00:00:00Z""#;

/// A document with body, a styles and a numbering part, and settings (the inside of its root).
fn doc(body: &str, settings: &str) -> DocxDocument {
    let files = [
        ("styles", format!("{HEAD}<w:styles {W}>{STYLES}</w:styles>")),
        (
            "numbering",
            format!("{HEAD}<w:numbering {W}>{NUMBERING}</w:numbering>"),
        ),
        (
            "settings",
            format!("{HEAD}<w:settings {W}>{settings}</w:settings>"),
        ),
    ];
    let rel = |(i, f): (usize, &(&str, String))| {
        let (id, kind) = (i + 1, f.0);
        format!(r#"<Relationship Id="rId{id}" Type="{REL}/{kind}" Target="{kind}.xml"/>"#)
    };
    let rels: String = files.iter().enumerate().map(rel).collect();
    let types = format!(
        r#"{HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="{CT}.document.main+xml"/></Types>"#
    );
    let root = format!(
        r#"{HEAD}<Relationships xmlns="{RELS_NS}"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>"#
    );
    let rels = format!(r#"{HEAD}<Relationships xmlns="{RELS_NS}">{rels}</Relationships>"#);
    let main = format!("{HEAD}<w:document {W}><w:body>{body}</w:body></w:document>");
    let names: Vec<String> = files.iter().map(|f| format!("word/{}.xml", f.0)).collect();
    let mut all: Vec<(&str, &[u8])> = vec![
        ("[Content_Types].xml", types.as_bytes()),
        ("_rels/.rels", root.as_bytes()),
        ("word/_rels/document.xml.rels", rels.as_bytes()),
        (MAIN, main.as_bytes()),
    ];
    all.extend(
        names
            .iter()
            .zip(&files)
            .map(|(n, f)| (n.as_str(), f.1.as_bytes())),
    );
    open(OpcPackage::create(&all).unwrap().source_bytes().to_vec())
}

fn open(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

fn part(doc: &DocxDocument, name: &str) -> String {
    String::from_utf8(doc.read_part_bytes(name).unwrap()).unwrap()
}

/// The inside of <w:body>.
fn body(doc: &DocxDocument) -> String {
    let main = part(doc, MAIN);
    let (from, to) = (
        main.find("<w:body>").unwrap() + 8,
        main.rfind("</w:body>").unwrap(),
    );
    main[from..to].to_string()
}

fn tracked() -> EditOptions {
    EditOptions {
        track_all_changes: true,
        ..EditOptions::default()
    }
}

/// Applies edits, recording them as tracked changes when track is set, and reopens the result.
fn apply(doc: &DocxDocument, edits: &[DocEdit], track: bool) -> DocxDocument {
    let opts = if track {
        tracked()
    } else {
        EditOptions::default()
    };
    open(doc.apply_edits_bytes(edits, &opts).unwrap().0)
}

fn count(doc: &DocxDocument, needle: &str) -> usize {
    body(doc).matches(needle).count()
}

/// The ids of the pending revisions of kind, in document order.
fn ids(doc: &DocxDocument, kind: RevisionKind) -> Vec<String> {
    let of_kind = doc.revisions().iter().filter(|r| r.kind == kind);
    of_kind.map(|r| r.id.clone()).collect()
}

fn reject(id: &str) -> DocEdit {
    DocEdit::RejectRevision { id: id.to_string() }
}

fn props(path: &str, align: ParagraphAlign) -> DocEdit {
    DocEdit::SetParagraphProps {
        path: path.to_string(),
        align: Some(align),
        spacing: None,
        indent: None,
        page_break_before: None,
        keep_next: None,
        keep_lines: None,
        widow_control: None,
        tabs: PropChange::Keep,
        borders: PropChange::Keep,
        shading: PropChange::Keep,
    }
}

fn style(path: &str) -> DocEdit {
    DocEdit::SetParagraphStyle {
        path: path.to_string(),
        style_id: "MyQuote".to_string(),
    }
}

fn list(path: &str) -> DocEdit {
    let list = Some(ListSpec {
        kind: ListKind::Decimal,
        level: 0,
        num_id: Some(1),
        start_override: None,
    });
    let path = path.to_string();
    DocEdit::SetParagraphList { path, list }
}

fn run(text: &str) -> StyledRunInput {
    StyledRunInput {
        text: text.to_string(),
        ..StyledRunInput::default()
    }
}

/// SetParagraph of /body/p[1]; preserve is preserve_base_style, as the canvas sets it.
fn set(runs: Vec<StyledRunInput>, preserve: bool) -> DocEdit {
    DocEdit::SetParagraph {
        path: "/body/p[1]".to_string(),
        runs,
        align: None,
        spacing: None,
        indent: None,
        page_break_before: None,
        edit_hyperlinks: false,
        preserve_base_style: preserve,
    }
}

fn insert(style_id: Option<&str>, with_list: bool) -> DocEdit {
    DocEdit::InsertParagraphAfter {
        after_path: Some("/body/p[1]".to_string()),
        runs: vec![run("new")],
        heading_level: None,
        align: None,
        style_id: style_id.map(str::to_string),
        list: with_list.then_some(ListSpec {
            kind: ListKind::Decimal,
            level: 0,
            num_id: Some(1),
            start_override: None,
        }),
    }
}

/// A run of text with the run properties rpr (the inside of its <w:rPr>).
fn r(rpr: &str, text: &str) -> String {
    let rpr = match rpr {
        "" => String::new(),
        rpr => format!("<w:rPr>{rpr}</w:rPr>"),
    };
    format!(r#"<w:r>{rpr}<w:t xml:space="preserve">{text}</w:t></w:r>"#)
}

/// Every w:id of the body's revisions, which must all differ.
#[track_caller]
fn assert_unique_ids(doc: &DocxDocument) {
    let all: Vec<String> = doc.revisions().iter().map(|r| r.id.clone()).collect();
    let mut unique = all.clone();
    unique.sort();
    unique.dedup();
    assert_eq!(unique.len(), all.len(), "{all:?}\n{}", body(doc));
}

// ---- <w:pPrChange> ----

#[test]
fn props_style_and_list_edits_record_a_ppr_change_that_reject_undoes() {
    let ppr = format!(r#"<w:keepNext/><w:jc w:val="left"/><w:rPr><w:b/></w:rPr>{SECT}"#);
    let source = doc(
        &format!("<w:p><w:pPr>{ppr}</w:pPr>{}</w:p><w:p/>", r("", "one")),
        "",
    );
    let cases = [
        (
            props("/body/p[1]", ParagraphAlign::Right),
            r#"<w:jc w:val="right"/>"#,
        ),
        (style("/body/p[1]"), r#"<w:pStyle w:val="MyQuote"/>"#),
        (list("/body/p[1]"), r#"<w:numId w:val="1"/>"#),
    ];
    for (edit, new) in cases {
        let out = apply(&source, &[edit], true);
        let xml = body(&out);
        assert_eq!(
            ids(&out, RevisionKind::ParagraphPropsChange).len(),
            1,
            "{xml}"
        );
        // the mark's <w:rPr> and the <w:sectPr> stay live, in schema order, and are not recorded
        let recorded = r#"<w:pPr><w:keepNext/><w:jc w:val="left"/></w:pPr></w:pPrChange></w:pPr>"#;
        assert!(xml.contains(recorded) && xml.contains(new), "{xml}");
        assert!(
            xml.contains(&format!("<w:rPr><w:b/></w:rPr>{SECT}<w:pPrChange ")),
            "{xml}"
        );

        let rejected = apply(&out, &[DocEdit::RejectAllRevisions], false);
        assert_eq!(body(&rejected), body(&source));
        for shared in ["word/styles.xml", "word/numbering.xml"] {
            assert_eq!(part(&rejected, shared), part(&source, shared));
        }
        let accepted = apply(&out, &[DocEdit::AcceptAllRevisions], false);
        let xml = body(&accepted);
        assert!(xml.contains(new) && !xml.contains("pPrChange"), "{xml}");
    }

    // a paragraph without properties records an empty <w:pPr/>
    let out = apply(
        &source,
        &[props("/body/p[2]", ParagraphAlign::Center)],
        true,
    );
    let xml = body(&out);
    assert!(
        xml.contains(r#"<w:p><w:pPr><w:jc w:val="center"/><w:pPrChange "#),
        "{xml}"
    );
    assert!(
        xml.ends_with("<w:pPr/></w:pPrChange></w:pPr></w:p>"),
        "{xml}"
    );
    let rejected = apply(&out, &[DocEdit::RejectAllRevisions], false);
    assert!(
        body(&rejected).ends_with("<w:p></w:p>"),
        "{}",
        body(&rejected)
    );

    // untracked, the same edit records nothing
    let out = apply(
        &source,
        &[props("/body/p[1]", ParagraphAlign::Right)],
        false,
    );
    assert_eq!(count(&out, "pPrChange"), 0);
}

#[test]
fn a_pending_inserted_paragraph_takes_properties_without_a_ppr_change() {
    let source = doc(&format!("<w:p>{}</w:p>", r("", "one")), "");
    let later = [
        props("/body/p[2]", ParagraphAlign::Right),
        style("/body/p[2]"),
        list("/body/p[2]"),
    ];
    let shown = |out: &DocxDocument| {
        let xml = body(out);
        assert_eq!(count(out, "pPrChange"), 0, "{xml}");
        assert_eq!(
            ids(out, RevisionKind::ParagraphMarkInsert).len(),
            1,
            "{xml}"
        );
        for new in ["MyQuote", r#"<w:numId w:val="1"/>"#] {
            assert!(xml.contains(new), "{xml}");
        }
    };
    // style and list given with the insertion itself
    shown(&apply(&source, &[insert(Some("MyQuote"), true)], true));
    // as separate edits of the same batch
    let mut batch = vec![insert(None, false)];
    batch.extend(later.iter().cloned());
    let out = apply(&source, &batch, true);
    shown(&out);
    assert!(body(&out).contains(r#"<w:jc w:val="right"/>"#));
    // and on the saved document
    let saved = apply(&source, &[insert(None, false)], true);
    shown(&apply(&saved, &later, true));
}

#[test]
fn a_tracked_paragraph_deletion_records_no_ppr_change() {
    let ppr = r#"<w:pPr><w:jc w:val="right"/></w:pPr>"#;
    let source = doc(&format!("<w:p>{ppr}{}</w:p><w:p/>", r("", "one")), "");
    let edit = DocEdit::DeleteParagraph {
        path: "/body/p[1]".to_string(),
    };
    let out = apply(&source, &[edit], true);
    assert_eq!(count(&out, "pPrChange"), 0, "{}", body(&out));
    assert_eq!(ids(&out, RevisionKind::ParagraphMarkDelete).len(), 1);
}

#[test]
fn a_second_edit_keeps_the_first_record_and_going_back_removes_it() {
    let ppr = r#"<w:pPr><w:jc w:val="left"/></w:pPr>"#;
    let source = doc(&format!("<w:p>{ppr}{}</w:p>", r("", "one")), "");
    let to = |align| props("/body/p[1]", align);
    let out = apply(
        &source,
        &[to(ParagraphAlign::Right), to(ParagraphAlign::Center)],
        true,
    );
    let xml = body(&out);
    assert_eq!(count(&out, "<w:pPrChange "), 1, "{xml}");
    let live = r#"<w:pPr><w:jc w:val="center"/><w:pPrChange "#;
    let recorded = r#"<w:pPr><w:jc w:val="left"/></w:pPr></w:pPrChange>"#;
    assert!(xml.contains(live) && xml.contains(recorded), "{xml}");

    // another reviewer's record stays as written while the live properties move on
    let theirs =
        format!(r#"<w:pPrChange w:id="7" {BY}><w:pPr><w:jc w:val="left"/></w:pPr></w:pPrChange>"#);
    let pending = format!(r#"<w:pPr><w:jc w:val="right"/>{theirs}</w:pPr>"#);
    let foreign = doc(&format!("<w:p>{pending}{}</w:p>", r("", "one")), "");
    let moved = apply(&foreign, &[to(ParagraphAlign::Center)], true);
    assert!(body(&moved).contains(&format!(r#"<w:jc w:val="center"/>{theirs}"#)));

    // back to what the record holds, in the same batch or on the saved document: no record
    for back in [
        apply(
            &source,
            &[to(ParagraphAlign::Right), to(ParagraphAlign::Left)],
            true,
        ),
        apply(&out, &[to(ParagraphAlign::Left)], true),
        apply(&foreign, &[to(ParagraphAlign::Left)], true),
    ] {
        assert_eq!(body(&back), body(&source));
    }
}

// ---- <w:rPrChange> ----

#[test]
fn restyling_kept_text_records_an_rpr_change_and_a_no_op_records_nothing() {
    let source = doc(&format!("<w:p>{}</w:p>", r("<w:i/>", "Hello")), "");
    let bold = StyledRunInput {
        bold: true,
        ..run("Hello")
    };
    // set --text Hello --bold: every run is written anew
    let out = apply(&source, &[set(vec![bold], false)], true);
    let xml = body(&out);
    let wanted = r#"<w:r><w:rPr><w:b/><w:rPrChange "#;
    let recorded = "<w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr>";
    assert!(xml.contains(wanted) && xml.contains(recorded), "{xml}");
    assert_eq!(ids(&out, RevisionKind::RunPropsChange).len(), 1);
    assert_eq!(count(&out, "<w:ins ") + count(&out, "<w:del "), 0, "{xml}");
    let rejected = apply(&out, &[DocEdit::RejectAllRevisions], false);
    assert_eq!(body(&rejected), body(&source));
    let accepted = apply(&out, &[DocEdit::AcceptAllRevisions], false);
    assert_eq!(
        body(&accepted),
        format!("<w:p>{}</w:p>", r("<w:b/>", "Hello"))
    );

    // the same look sent back, as the canvas does and as set --text does: nothing is recorded
    let italic = StyledRunInput {
        italic: true,
        ..run("Hello")
    };
    for preserve in [true, false] {
        let opts = tracked();
        let edit = [set(vec![italic.clone()], preserve)];
        let (bytes, outcome) = source.apply_edits_bytes(&edit, &opts).unwrap();
        assert_eq!(outcome.tracked_revisions_added, 0);
        assert_eq!(body(&open(bytes)), body(&source));
    }

    // a run without properties records an empty <w:rPr/>
    let plain = doc(&format!("<w:p>{}</w:p>", r("", "Hello")), "");
    let bold = StyledRunInput {
        bold: true,
        ..run("Hello")
    };
    let out = apply(&plain, &[set(vec![bold], true)], true);
    assert!(
        body(&out).contains("<w:rPr/></w:rPrChange></w:rPr>"),
        "{}",
        body(&out)
    );
    let rejected = apply(&out, &[DocEdit::RejectAllRevisions], false);
    assert_eq!(body(&rejected), body(&plain));
}

#[test]
fn neighbouring_runs_keep_their_own_recorded_look() {
    let runs = format!("{}{}", r("<w:b/>", "bold"), r("<w:i/>", "ital"));
    let source = doc(&format!("<w:p>{runs}</w:p>"), "");
    let underlined = |text: &str| StyledRunInput {
        underline: true,
        ..run(text)
    };
    let edit = set(vec![underlined("bold"), underlined("ital")], true);
    let out = apply(&source, &[edit], true);
    let changes = ids(&out, RevisionKind::RunPropsChange);
    assert_eq!(changes.len(), 2, "{}", body(&out));
    assert_unique_ids(&out);

    let first = apply(&out, &[reject(&changes[0])], false);
    let xml = body(&first);
    assert!(
        xml.starts_with(&format!("<w:p>{}", r("<w:b/>", "bold"))),
        "{xml}"
    );
    assert!(xml.contains("<w:rPr><w:i/></w:rPr></w:rPrChange>"), "{xml}");
    let second = apply(&out, &[reject(&changes[1])], false);
    let xml = body(&second);
    assert!(
        xml.ends_with(&format!("{}</w:p>", r("<w:i/>", "ital"))),
        "{xml}"
    );
    assert!(xml.contains("<w:rPr><w:b/></w:rPr></w:rPrChange>"), "{xml}");
    let both = apply(&first, &[reject(&changes[1])], false);
    assert_eq!(body(&both), body(&source));
}

#[test]
fn splitting_a_run_with_a_pending_rpr_change_gives_each_piece_its_own_id() {
    let change = format!(r#"<w:rPrChange w:id="5" {BY}><w:rPr><w:i/></w:rPr></w:rPrChange>"#);
    let source = doc(
        &format!("<w:p>{}</w:p>", r(&format!("<w:b/>{change}"), "abcd")),
        "",
    );
    let bold = |text: &str| StyledRunInput {
        bold: true,
        ..run(text)
    };
    let both = |text: &str| StyledRunInput {
        underline: true,
        ..bold(text)
    };
    // text put into the middle, text taken out of it, and a new look for its second half
    // (newly inserted "X" inherits live <w:b/> without copying the host's <w:rPrChange>).
    for (runs, pieces, remaining_bold) in [
        (vec![bold("abXcd")], 2, 1),
        (vec![bold("abd")], 3, 0),
        (vec![bold("ab"), both("cd")], 2, 0),
    ] {
        // no tracking asked for: the pending record switches it on
        let out = apply(&source, &[set(runs, true)], false);
        let xml = body(&out);
        let changes = ids(&out, RevisionKind::RunPropsChange);
        assert_eq!(changes.len(), pieces, "{xml}");
        assert_eq!(changes[0], "5", "{xml}");
        assert_eq!(xml.matches(BY).count(), pieces, "{xml}");
        assert_unique_ids(&out);
        // each piece goes back to the recorded italic on its own
        let mut doc = out;
        for (done, id) in changes.iter().enumerate() {
            doc = apply(&doc, &[reject(id)], false);
            assert_eq!(count(&doc, "<w:rPrChange "), pieces - done - 1);
            assert_eq!(
                count(&doc, "<w:rPr><w:i/></w:rPr><w:"),
                done + 1,
                "{}",
                body(&doc)
            );
        }
        assert_eq!(count(&doc, "<w:b/>"), remaining_bold, "{}", body(&doc));
    }

    // back to the recorded look: the record goes
    let italic = StyledRunInput {
        italic: true,
        ..run("abcd")
    };
    let out = apply(&source, &[set(vec![italic], true)], false);
    assert_eq!(body(&out), format!("<w:p>{}</w:p>", r("<w:i/>", "abcd")));
}

#[test]
fn text_changes_are_insertions_and_deletions_and_only_kept_text_records_its_look() {
    let source = doc(&format!("<w:p>{}</w:p>", r("", "Hello world")), "");
    let bold = StyledRunInput {
        bold: true,
        ..run("Hello there")
    };
    let out = apply(&source, &[set(vec![bold], false)], true);
    let xml = body(&out);
    assert!(!ids(&out, RevisionKind::Insert).is_empty(), "{xml}");
    assert!(!ids(&out, RevisionKind::Delete).is_empty(), "{xml}");
    assert!(!ids(&out, RevisionKind::RunPropsChange).is_empty(), "{xml}");
    assert_unique_ids(&out);
    for (open, close) in [("<w:ins ", "</w:ins>"), ("<w:del ", "</w:del>")] {
        for piece in xml.split(open).skip(1) {
            let inside = piece.split(close).next().unwrap();
            assert!(!inside.contains("rPrChange"), "{xml}");
        }
    }
    let rejected = apply(&out, &[DocEdit::RejectAllRevisions], false);
    let xml = body(&rejected);
    assert_eq!(
        xml.matches("<w:r>").count(),
        xml.matches(r#"<w:r><w:t xml"#).count()
    );
    let text: Vec<&str> = xml
        .split("</w:t>")
        .filter_map(|s| s.rsplit('>').next())
        .collect();
    assert_eq!(text.concat(), "Hello world", "{xml}");
    assert_eq!(count(&rejected, "<w:b/>"), 0);
}

#[test]
fn a_pending_formatting_record_alone_switches_tracking_on_for_a_text_edit() {
    let ppr = format!(
        r#"<w:pPr><w:jc w:val="right"/><w:pPrChange w:id="3" {BY}><w:pPr/></w:pPrChange></w:pPr>"#
    );
    let rpr = format!(r#"<w:b/><w:rPrChange w:id="3" {BY}><w:rPr/></w:rPrChange>"#);
    for content in [format!("{ppr}{}", r("", "text")), r(&rpr, "text")] {
        let source = doc(&format!("<w:p>{content}</w:p>"), "");
        let out = apply(&source, &[set(vec![run("text more")], true)], false);
        assert_eq!(ids(&out, RevisionKind::Insert).len(), 1, "{}", body(&out));
        assert_unique_ids(&out);
    }
    // without one, the same edit is not recorded
    let source = doc(&format!("<w:p>{}</w:p>", r("", "text")), "");
    let out = apply(&source, &[set(vec![run("text more")], true)], false);
    assert!(out.revisions().is_empty());
}

// ---- protection ----

#[test]
fn tracked_changes_protection_with_restricted_formatting_refuses_formatting_edits() {
    let body = format!("<w:p>{}</w:p>", r("", "one"));
    let protection = |attrs: &str| {
        format!(r#"<w:documentProtection w:edit="trackedChanges" {attrs} w:enforcement="1"/>"#)
    };
    let opts = EditOptions::default();
    let both = doc(&body, &protection(r#"w:formatting="1""#));
    for edit in [
        style("/body/p[1]"),
        props("/body/p[1]", ParagraphAlign::Right),
        list("/body/p[1]"),
    ] {
        match both.apply_edits_bytes(&[edit], &opts) {
            Err(DocxError::ProtectedDocument { kind, .. }) => {
                assert_eq!(kind, ProtectionKind::TrackedChanges)
            }
            other => panic!(
                "expected a protection refusal, got {:?}",
                other.map(|o| o.1)
            ),
        }
    }
    let out = apply(&both, &[set(vec![run("one more")], true)], false);
    assert_eq!(ids(&out, RevisionKind::Insert).len(), 1);

    // without the formatting restriction they are recorded
    let tracked_only = doc(&body, &protection(""));
    let edits = [
        style("/body/p[1]"),
        props("/body/p[1]", ParagraphAlign::Right),
        list("/body/p[1]"),
    ];
    let out = apply(&tracked_only, &edits, false);
    assert_eq!(ids(&out, RevisionKind::ParagraphPropsChange).len(), 1);
    let table = DocEdit::InsertTable {
        after_path: None,
        rows: 1,
        cols: 1,
    };
    assert!(matches!(
        tracked_only.apply_edits_bytes(&[table], &opts),
        Err(DocxError::ProtectedDocument { .. })
    ));
}
