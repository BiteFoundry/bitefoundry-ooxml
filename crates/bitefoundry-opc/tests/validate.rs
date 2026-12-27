//! `validate_package`: valid packages give no error, and each kind of damage gives its own code.

use bitefoundry_opc::*;
use std::io::Write;

const TYPES: &str = r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/a%20b.bin" ContentType="x/y"/></Types>"#;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

fn zip(parts: &[(&str, &[u8])]) -> Vec<u8> {
    let mut writer = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
    for (name, bytes) in parts {
        let options = zip::write::SimpleFileOptions::default();
        writer.start_file(*name, options).unwrap();
        writer.write_all(bytes).unwrap();
    }
    writer.finish().unwrap().into_inner()
}

/// `(part, code)` of every error.
fn codes(report: &ValidationReport) -> Vec<(&str, &str)> {
    assert_eq!(report.valid, report.errors.is_empty());
    assert!(report.errors.iter().all(|e| !e.message.is_empty()));
    report
        .errors
        .iter()
        .map(|e| (e.part.as_str(), e.code.as_str()))
        .collect()
}

#[test]
fn the_fixtures_are_valid() {
    let dir = concat!(env!("CARGO_MANIFEST_DIR"), "/tests/fixtures");
    let mut seen = 0;
    for entry in std::fs::read_dir(dir).unwrap() {
        let path = entry.unwrap().path();
        if path.is_file() {
            let report = validate_package(&std::fs::read(&path).unwrap());
            assert_eq!(codes(&report), [], "{path:?}");
            seen += 1;
        }
    }
    assert!(seen >= 6);
}

#[test]
fn a_file_that_does_not_open_gives_one_error() {
    let good = zip(&[("[Content_Types].xml", TYPES.as_bytes())]);
    assert_eq!(codes(&validate_package(&good)), []);
    for bytes in [&b"PK not a zip"[..], &[], &good[..good.len() / 2]] {
        assert_eq!(codes(&validate_package(bytes)), [("", "invalid_zip")]);
    }
    let ole = b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1 and more";
    assert_eq!(
        codes(&validate_package(ole)),
        [("", "unsupported_container")]
    );
}

#[test]
fn every_fault_is_listed_even_beside_malformed_parts() {
    let rels = |body: &str| {
        format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{body}</Relationships>"#
        )
    };
    let a_rels = rels(&format!(
        r#"<Relationship Id="rId1" Type="{REL}/x" Target="b.xml"/><Relationship Id="rId1" Type="{REL}/x" Target="b.xml"/><Relationship Id="rId2" Type="{REL}/x" Target="gone.xml"/><Relationship Id="rId3" Type="{REL}/x" Target="http://x/" TargetMode="External"/>"#
    ));
    let user = format!(r#"<a xmlns:r="{REL}"><b r:id="rId3"/><b r:id=""/><b r:embed="rId9"/></a>"#);
    let utf16: Vec<u8> = "\u{feff}<a/>"
        .encode_utf16()
        .flat_map(u16::to_le_bytes)
        .collect();
    let bytes = zip(&[
        ("[Content_Types].xml", TYPES.as_bytes()),
        ("a.xml", user.as_bytes()),
        ("_rels/a.xml.rels", a_rels.as_bytes()),
        ("b.xml", b"<root><item></root>"),
        ("c.xml", b"<!DOCTYPE c><c/>"),
        ("d.xml", user.as_bytes()),
        ("_rels/d.xml.rels", b"<Relationships>"),
        ("customXml/item1.xml", &utf16),
        ("a b.bin", b"x"),
        ("e.png", b"x"),
    ]);
    let report = validate_package(&bytes);
    let want = [
        ("b.xml", "malformed_xml"),
        ("c.xml", "doctype"),
        ("_rels/d.xml.rels", "malformed_xml"),
        ("e.png", "missing_content_type"),
        ("_rels/a.xml.rels", "duplicate_rel_id"),
        ("_rels/a.xml.rels", "missing_target_part"),
        ("a.xml", "undeclared_rel_ref"),
    ];
    assert_eq!(codes(&report), want);
    assert!(report.errors[0].message.contains("at byte offset"));

    let report = validate_package(&zip(&[("a.xml", b"<a/>")]));
    assert_eq!(
        codes(&report),
        [("[Content_Types].xml", "missing_content_types")]
    );
}

#[test]
fn a_format_check_needs_a_main_part() {
    let bytes = zip(&[("[Content_Types].xml", TYPES.as_bytes())]);
    let report = validate_package_with(&bytes, "/a", |_, _, _| panic!("no main part"));
    assert_eq!(codes(&report), [("_rels/.rels", "missing_main_part")]);
}

#[test]
fn a_bogus_declaration_is_malformed() {
    for xml in ["<?xml bogus?><root/>", "<root><?123?></root>"] {
        let bytes = zip(&[
            ("[Content_Types].xml", TYPES.as_bytes()),
            ("a.xml", xml.as_bytes()),
        ]);
        assert_eq!(
            codes(&validate_package(&bytes)),
            [("a.xml", "malformed_xml")]
        );
    }
}
