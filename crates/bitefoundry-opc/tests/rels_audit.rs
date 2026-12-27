//! `OpcPackage::audit_relationships`: broken relationships and references are found, and valid
//! packages, external links and PowerPoint's empty action ids are not reported.

use bitefoundry_opc::{OpcPackage, RelationshipIssueKind as Kind};

const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const TYPES: &str = r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>"#;

fn rels(list: &[(&str, &str, bool)]) -> String {
    let item = |(id, target, external): &(&str, &str, bool)| {
        let mode = if *external {
            r#" TargetMode="external""#
        } else {
            ""
        };
        format!(r#"<Relationship Id="{id}" Type="{REL}/x" Target="{target}"{mode}/>"#)
    };
    let list: String = list.iter().map(item).collect();
    format!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{list}</Relationships>"#
    )
}

/// `(kind, source part, relationship id)` of every issue of a package whose slide is `slide`.
fn audit(slide: &str, slide_rels: &str, extra: &[&str]) -> Vec<(Kind, String, String)> {
    let root = rels(&[("rId1", "ppt/slides/slide1.xml", false)]);
    let slide =
        format!(r#"<p:sld xmlns:p="urn:p" xmlns:a="urn:a" xmlns:r="{REL}">{slide}</p:sld>"#);
    let mut parts: Vec<(&str, &[u8])> = vec![
        ("[Content_Types].xml", TYPES.as_bytes()),
        ("_rels/.rels", root.as_bytes()),
        ("ppt/slides/slide1.xml", slide.as_bytes()),
        ("ppt/slides/_rels/slide1.xml.rels", slide_rels.as_bytes()),
    ];
    parts.extend(extra.iter().map(|name| (*name, b"x".as_slice())));
    let package = OpcPackage::create(&parts).unwrap();
    let issues = package.audit_relationships().unwrap();
    assert!(issues.iter().all(|i| !i.to_string().is_empty()));
    let row = |i: bitefoundry_opc::RelationshipIssue| (i.kind, i.source_part, i.rel_id);
    issues.into_iter().map(row).collect()
}

fn issue(kind: Kind, id: &str) -> (Kind, String, String) {
    (kind, "ppt/slides/slide1.xml".into(), id.into())
}

#[test]
fn duplicate_ids_and_missing_targets_are_reported() {
    let list = rels(&[
        ("rId1", "../media/a.png", false),
        ("rId1", "../media/a.png", false),
        ("rId2", "../media/gone.png", false),
        ("rId3", "../../../outside.png", false),
    ]);
    assert_eq!(
        audit("", &list, &["ppt/media/a.png"]),
        [
            issue(Kind::DuplicateRelId, "rId1"),
            issue(Kind::MissingTargetPart, "rId2"),
            issue(Kind::MissingTargetPart, "rId3"),
        ]
    );
}

#[test]
fn every_reference_attribute_needs_a_declared_id() {
    let slide = r#"<a:blip r:embed="rId7" r:link="rId8"/><a:hlinkClick r:id="rId9"/><a:hlinkClick r:id="rId9"/><a:x id="rId10"/><q:y xmlns:q="http://schemas.openxmlformats.org/officeDocument/2006/relationships" q:id="rId11"/>"#;
    let ids = ["rId7", "rId8", "rId9", "rId11"];
    let expected = ids.map(|id| issue(Kind::UndeclaredRelRef, id));
    assert_eq!(audit(slide, &rels(&[]), &[]), expected);
}

#[test]
fn valid_references_give_no_issue() {
    let slide = r#"<a:hlinkClick r:id="" action="ppaction://media"/><a:hlinkClick r:id="rId1"/><a:blip r:embed="rId2"/><a:blip r:embed="rId3"/><a:hlinkClick r:id="rId4"/><a:hlinkClick r:id="rId5"/>"#;
    let list = rels(&[
        ("rId1", "https://example.com/a#b", true),
        ("rId2", "../media/My%20Image.PNG", false),
        ("rId3", "/ppt/media/b.png", false),
        ("rId4", "#Sheet2!A1", false),
        ("rId5", "slide1.xml#top", false),
    ]);
    let extra = ["ppt/media/my image.png", "ppt/media/b.png"];
    assert_eq!(audit(slide, &list, &extra), []);
}

#[test]
fn a_part_without_rels_and_real_fixtures() {
    let part = format!(r#"<w xmlns:r="{REL}" r:id="rId1"/>"#);
    let package = OpcPackage::create(&[("a.xml", part.as_bytes())]).unwrap();
    let issues = package.audit_relationships().unwrap();
    assert_eq!(issues.len(), 1);
    assert_eq!(issues[0].rels_part, "_rels/a.xml.rels");
    assert_eq!(issues[0].attribute.as_deref(), Some("r:id"));

    let dir = concat!(env!("CARGO_MANIFEST_DIR"), "/tests/fixtures");
    let mut opened = 0;
    for entry in std::fs::read_dir(dir).unwrap() {
        let Ok(package) = OpcPackage::open(entry.unwrap().path()) else {
            continue;
        };
        opened += 1;
        assert_eq!(package.audit_relationships().unwrap(), []);
    }
    assert!(opened > 0);
}

#[test]
fn an_absent_or_empty_target_is_missing_but_a_fragment_is_not() {
    let list = rels(&[
        ("rId1", "@", false),
        ("rId2", "", false),
        ("rId3", "#anchor", false),
        ("rId4", "", true),
    ]);
    let list = list.replace(r#" Target="@""#, "");
    assert_eq!(
        audit("", &list, &[]),
        [
            issue(Kind::MissingTargetPart, "rId1"),
            issue(Kind::MissingTargetPart, "rId2"),
        ]
    );
}

#[test]
fn legacy_vml_is_read_past_unclosed_html() {
    let vml = |inner: &str| {
        format!(
            r#"<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:r="{REL}"><v:shape><v:textbox>{inner}</v:textbox></v:shape><v:shape><v:imagedata r:id="rId9"/></v:shape></xml>"#
        )
    };
    for inner in [
        "<div>a<br>b</div>",
        "<font color=red size=1 size=2>a & b</font></br>",
        "<p>a<p>b",
    ] {
        let vml = vml(inner);
        let parts = [("xl/drawings/vmlDrawing1.vml", vml.as_bytes())];
        let issues = OpcPackage::create(&parts).unwrap().audit_relationships();
        let issues = issues.unwrap();
        assert_eq!(issues.len(), 1, "{inner}");
        assert_eq!(issues[0].kind, Kind::UndeclaredRelRef);
        assert_eq!(issues[0].rel_id, "rId9");
    }
    // any other part still has to be well-formed
    let xml = vml("<br>");
    let package = OpcPackage::create(&[("a.xml", xml.as_bytes())]).unwrap();
    assert!(package.audit_relationships().is_err());
}
