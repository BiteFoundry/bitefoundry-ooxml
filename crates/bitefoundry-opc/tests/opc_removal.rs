//! Surgical removal helpers for `[Content_Types].xml` and `.rels` parts.

use bitefoundry_opc::{
    ensure_content_type_override, parse_relationships, remove_content_type_default,
    remove_content_type_override, remove_relationship_by_id, remove_relationship_by_target,
    remove_relationships_by_resolved_target,
};

const DOC_CT: &str =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";
const TEMPLATE_CT: &str =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml";

fn text(bytes: Option<Vec<u8>>) -> String {
    String::from_utf8(bytes.expect("expected a change")).unwrap()
}

fn ids(rels: &str) -> Vec<String> {
    let rels = parse_relationships("rels", rels.as_bytes()).unwrap();
    rels.into_iter().map(|r| r.id).collect()
}

#[test]
fn override_replacement_ignores_part_name_case() {
    let ct = format!(
        r#"<Types xmlns="x"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/Word/Document.xml" ContentType="{DOC_CT}"/><Override PartName="/word/styles.xml" ContentType="s"/></Types>"#
    );
    let out = text(
        ensure_content_type_override(ct.as_bytes(), "word/document.xml", TEMPLATE_CT).unwrap(),
    );
    assert_eq!(out.matches("<Override").count(), 2);
    assert_eq!(
        out.to_ascii_lowercase()
            .matches("/word/document.xml")
            .count(),
        1
    );
    assert!(out.contains(TEMPLATE_CT) && !out.contains(DOC_CT));
    assert!(out.contains(r#"<Override PartName="/word/styles.xml" ContentType="s"/>"#));
}

#[test]
fn remove_override_cuts_every_case_variant() {
    let ct = r#"<Types><Override PartName="/Word/Document.xml" ContentType="a"/><Override PartName="/word/styles.xml" ContentType="s"/><Override PartName="/word/document.xml" ContentType="b"/></Types>"#;
    let out = text(remove_content_type_override(ct.as_bytes(), "/WORD/document.xml").unwrap());
    assert_eq!(
        out,
        r#"<Types><Override PartName="/word/styles.xml" ContentType="s"/></Types>"#
    );
    assert_eq!(
        remove_content_type_override(out.as_bytes(), "word/document.xml").unwrap(),
        None
    );
}

#[test]
fn remove_default_cuts_only_that_extension() {
    let ct = r#"<Types><Default Extension="rels" ContentType="r"/><Default Extension="BIN" ContentType="application/vnd.ms-office.vbaProject"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/vbaData.bin" ContentType="v"/></Types>"#;
    let expected = r#"<Types><Default Extension="rels" ContentType="r"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/vbaData.bin" ContentType="v"/></Types>"#;
    assert_eq!(
        text(remove_content_type_default(ct.as_bytes(), ".bin").unwrap()),
        expected
    );
    assert_eq!(
        text(remove_content_type_default(ct.as_bytes(), "bin").unwrap()),
        expected
    );
    assert_eq!(
        remove_content_type_default(expected.as_bytes(), "bin").unwrap(),
        None
    );
}

#[test]
fn remove_by_id_cuts_only_that_relationship() {
    let rels = r#"<Relationships><Relationship Id="rId1" Type="t" Target="a.xml"/><Relationship Id="rId10" Type="t" Target="b.xml"></Relationship><Relationship Id="rId2" Type="t" Target="a.xml"/></Relationships>"#;
    let out = text(remove_relationship_by_id(rels.as_bytes(), "rId1").unwrap());
    assert_eq!(
        out,
        r#"<Relationships><Relationship Id="rId10" Type="t" Target="b.xml"></Relationship><Relationship Id="rId2" Type="t" Target="a.xml"/></Relationships>"#
    );
    assert_eq!(
        text(remove_relationship_by_id(rels.as_bytes(), "rId10").unwrap())
            .matches("<Relationship ")
            .count(),
        2
    );
    assert_eq!(
        remove_relationship_by_id(rels.as_bytes(), "rid1").unwrap(),
        None
    );
}

#[test]
fn remove_by_target_cuts_all_and_normalizes_dot_slash() {
    let rels = r#"<Relationships><Relationship Id="rId1" Type="t" Target="foo.xml"/><Relationship Id="rId2" Type="t" Target="./foo.xml"/><Relationship Id="rId3" Type="t" Target="bar/foo.xml"/><Relationship Id="rId4" Type="h" Target="http://example.com/foo.xml" TargetMode="External"/></Relationships>"#;
    for spelling in ["foo.xml", "./foo.xml"] {
        let out = text(remove_relationship_by_target(rels.as_bytes(), spelling).unwrap());
        assert_eq!(ids(&out), ["rId3", "rId4"], "{spelling}");
    }
    let out =
        text(remove_relationship_by_target(rels.as_bytes(), "http://example.com/foo.xml").unwrap());
    assert_eq!(ids(&out), ["rId1", "rId2", "rId3"]);
    assert_eq!(
        remove_relationship_by_target(rels.as_bytes(), "./http://example.com/foo.xml").unwrap(),
        None
    );
    assert_eq!(
        remove_relationship_by_target(rels.as_bytes(), "Foo.xml").unwrap(),
        None
    );
}

#[test]
fn remove_by_resolved_target_matches_every_spelling() {
    for spelling in [
        "vbaProject.bin",
        "./vbaProject.bin",
        "/word/vbaProject.bin",
        "../word/VBAProject.bin",
    ] {
        let rels = format!(
            r#"<Relationships><Relationship Id="rId1" Type="s" Target="styles.xml"/><Relationship Id="rId2" Type="v" Target="{spelling}"/><Relationship Id="rId3" Type="h" Target="vbaProject.bin" TargetMode="External"/><Relationship Id="rId4" Type="m" Target="media/vbaProject.bin"/></Relationships>"#
        );
        let out = text(
            remove_relationships_by_resolved_target(
                rels.as_bytes(),
                "word/document.xml",
                "word/vbaProject.bin",
            )
            .unwrap(),
        );
        assert_eq!(ids(&out), ["rId1", "rId3", "rId4"], "{spelling}");
        assert_eq!(
            out,
            rels.replace(
                &format!(r#"<Relationship Id="rId2" Type="v" Target="{spelling}"/>"#),
                ""
            )
        );
        assert_eq!(
            remove_relationships_by_resolved_target(
                out.as_bytes(),
                "word/document.xml",
                "/word/vbaProject.bin"
            )
            .unwrap(),
            None
        );
    }
}

#[test]
fn remove_by_resolved_target_cuts_duplicates_and_skips_unresolvable() {
    let rels = r#"<Relationships><Relationship Id="rId1" Type="v" Target="word/vbaProject.bin"/><Relationship Id="rId2" Type="x" Target="../../escape.bin"/><Relationship Id="rId3" Type="v" Target="/word/vbaProject.bin"/></Relationships>"#;
    let out = text(
        remove_relationships_by_resolved_target(rels.as_bytes(), "", "word/vbaProject.bin")
            .unwrap(),
    );
    assert_eq!(ids(&out), ["rId2"]);
}
