//! Refreshing SEQ, DATE, REF, page and TOC results from a layout pass, and what stays untouched.

use bitefoundry_docx::*;
use bitefoundry_opc::{OpcConfig, OpcPackage, PackagePatch};
use std::collections::BTreeMap;

const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const MAIN: &str = "word/document.xml";

/// A document of `body`, the relationships `(id, type, target)` of its main part and the parts
/// they need.
fn document(body: &str, rels: &[(&str, &str, &str)], extra: &[(&str, &str)]) -> DocxDocument {
    let types = r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>"#;
    let list = |items: &[(&str, &str, &str)]| {
        let item = |(id, kind, target): &(&str, &str, &str)| {
            format!(r#"<Relationship Id="{id}" Type="{REL}/{kind}" Target="{target}"/>"#)
        };
        let items: String = items.iter().map(item).collect();
        format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{items}</Relationships>"#
        )
    };
    let root = list(&[("rId1", "officeDocument", MAIN)]);
    let rels = list(rels);
    let main = format!(
        r#"<w:document xmlns:w="{W}" xmlns:r="{REL}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex"><w:body>{body}</w:body></w:document>"#
    );
    let mut parts: Vec<(&str, &[u8])> = vec![
        ("[Content_Types].xml", types.as_bytes()),
        ("_rels/.rels", root.as_bytes()),
        ("word/_rels/document.xml.rels", rels.as_bytes()),
        (MAIN, main.as_bytes()),
    ];
    parts.extend(extra.iter().map(|(name, xml)| (*name, xml.as_bytes())));
    let package = OpcPackage::create(&parts).unwrap();
    let bytes = package.save_patched_to_bytes(&PackagePatch::default());
    DocxDocument::from_bytes(bytes.unwrap(), OpcConfig::default()).unwrap()
}

fn text(doc: &DocxDocument, part: &str) -> String {
    String::from_utf8(doc.read_part_bytes(part).unwrap()).unwrap()
}

fn opts() -> EditOptions {
    EditOptions {
        timestamp_utc: Some("2026-03-05T09:10:11Z".into()),
        ..EditOptions::default()
    }
}

/// A dirty complex field; `begin` is more attributes of its begin mark.
fn field(instr: &str, result: &str, begin: &str) -> String {
    format!(
        r#"<w:r><w:fldChar w:fldCharType="begin" w:dirty="true"{begin}/></w:r><w:r><w:instrText xml:space="preserve"> {instr} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>{result}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#
    )
}

fn para(inner: &str) -> String {
    format!("<w:p>{inner}</w:p>")
}

fn paras(fields: &[(&str, &str)]) -> String {
    fields.iter().map(|(i, r)| para(&field(i, r, ""))).collect()
}

fn refresh(doc: &DocxDocument, values: &LayoutFieldValues) -> (DocxDocument, LayoutRefreshOutcome) {
    let (bytes, outcome) = doc.refresh_layout_fields_bytes(values, &opts()).unwrap();
    let (live, same) = doc
        .refresh_layout_fields_in_memory(values, &opts())
        .unwrap();
    let out = DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap();
    assert_eq!(
        (text(&live, MAIN), same),
        (text(&out, MAIN), outcome.clone())
    );
    (out, outcome)
}

fn results(doc: &DocxDocument) -> Vec<(&str, bool)> {
    let fields = doc.fields().iter();
    fields
        .map(|f| (f.cached_result.as_str(), f.dirty))
        .collect()
}

#[test]
fn seq_switches_number_each_identifier_and_unsupported_ones_keep_their_result() {
    let doc = document(
        &paras(&[
            (r"SEQ Figure \* ARABIC", "9"),
            (r"SEQ Table", "9"),
            (r"SEQ figure \n", "9"),
            (r"SEQ Figure \c", "9"),
            (r"SEQ Figure \h", "9"),
            (r"SEQ Figure", "9"),
            (r"SEQ Figure \r 10", "9"),
            (r"SEQ Figure \* ROMAN", "XI"),
            (r"SEQ Figure", "9"),
            (r"SEQ Figure \s 1", "3"),
            (r"SEQ Figure", "9"),
            (r"SEQ Table \r5", "9"),
            (r"SEQ Figure \h \* MERGEFORMAT", "9"),
        ]),
        &[],
        &[],
    );
    let (out, outcome) = refresh(&doc, &LayoutFieldValues::default());
    let expected = [
        "1", "1", "2", "2", "", "4", "10", "XI", "12", "3", "4", "5", "5",
    ];
    let kept = ["XI", "3"];
    assert_eq!(results(&out), expected.map(|r| (r, kept.contains(&r))));
    assert_eq!(
        (outcome.updated, outcome.skipped, outcome.locked),
        (11, 2, 0)
    );
    let unsupported: Vec<_> = outcome
        .unsupported_switches
        .iter()
        .map(|u| (u.para_path.as_str(), u.switches[0].as_str()))
        .collect();
    assert_eq!(
        unsupported,
        [("/body/p[8]", r"\* ROMAN"), ("/body/p[10]", r"\s 1")]
    );
    // a second pass has nothing left to write
    let (again, outcome) = refresh(&out, &LayoutFieldValues::default());
    assert_eq!((outcome.updated, outcome.unchanged), (0, 11));
    assert_eq!(text(&again, MAIN), text(&out, MAIN));
}

#[test]
fn a_caption_repeated_in_a_fallback_counts_once() {
    let boxed = |tag: &str| {
        let caption = para(&field("SEQ Figure", "0", ""));
        format!("<mc:{tag}><w:txbxContent>{caption}</w:txbxContent></mc:{tag}>")
    };
    let both = boxed("Choice") + &boxed("Fallback");
    let alternate = para(&format!(
        "<w:r><mc:AlternateContent>{both}</mc:AlternateContent></w:r>"
    ));
    let body = alternate.clone() + &alternate + &para(&field("SEQ Figure", "0", ""));
    let (out, _) = refresh(&document(&body, &[], &[]), &LayoutFieldValues::default());
    let shown: Vec<_> = results(&out).into_iter().map(|r| r.0).collect();
    assert_eq!(shown, ["1", "1", "2", "2", "3"]);
}

#[test]
fn page_values_reach_body_fields_page_refs_and_shared_headers() {
    let header = format!(
        r#"<w:hdr xmlns:w="{W}"><w:p>{}{}</w:p></w:hdr>"#,
        field("PAGE", "0", ""),
        field("NUMPAGES", "0", "")
    );
    let caption = format!(
        r#"<w:bookmarkStart w:id="0" w:name="fig"/><w:r><w:t xml:space="preserve">Figure </w:t></w:r>{}<w:bookmarkEnd w:id="0"/>"#,
        field("SEQ Figure", "0", "")
    );
    let body = format!(
        r#"{}{}<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr>"#,
        paras(&[
            ("PAGE", "0"),
            ("NUMPAGES", "0"),
            (r"PAGEREF fig \h", "0"),
            (r"PAGEREF fig \p", "0"),
            ("PAGEREF gone", "0"),
            (r#"DATE \@ "yyyy""#, "0"),
            (r"REF fig \h", "0"),
        ]),
        para(&caption)
    );
    let doc = document(
        &body,
        &[("rId1", "header", "header1.xml")],
        &[("word/header1.xml", &header)],
    );
    let values = LayoutFieldValues {
        fields: BTreeMap::from([(0, "iv".into())]),
        page_refs: BTreeMap::from([("fig".into(), "7".into())]),
        num_pages: Some("12".into()),
        stories: BTreeMap::from([(
            "word/header1.xml".into(),
            StoryPageValues {
                page: Some("1".into()),
                num_pages: None,
            },
        )]),
        toc_entries: None,
    };
    let (out, outcome) = refresh(&doc, &values);
    let expected = [
        ("iv", false),
        ("12", false),
        ("7", false),
        ("0", true),
        ("0", true),
        ("2026", false),
        ("Figure 1", false),
        ("1", false),
        ("1", false),
        ("12", false),
    ];
    assert_eq!(results(&out), expected);
    assert_eq!((outcome.updated, outcome.skipped), (8, 2));

    let wrong = LayoutFieldValues {
        fields: BTreeMap::from([(5, "1".into())]),
        ..Default::default()
    };
    assert!(doc.refresh_layout_fields_bytes(&wrong, &opts()).is_err());
}

#[test]
fn locked_fields_and_controls_keep_their_xml_and_dirty_mark() {
    for lock in ["contentLocked", "sdtContentLocked"] {
        let sdt = |inner: &str| {
            format!(
                r#"<w:sdt><w:sdtPr><w:lock w:val="{lock}"/></w:sdtPr><w:sdtContent>{inner}</w:sdtContent></w:sdt>"#
            )
        };
        let seq = || field("SEQ Figure", "0", "");
        let kept = [
            sdt(&para(&seq())),
            para(&sdt(&seq())),
            para(&field("SEQ Figure", "0", r#" w:fldLock="1""#)),
        ];
        let doc = document(&(kept.concat() + &para(&seq())), &[], &[]);
        let (out, outcome) = refresh(&doc, &LayoutFieldValues::default());
        let main = text(&out, MAIN);
        assert!(kept.iter().all(|k| main.contains(k)));
        // the locked ones still count
        assert_eq!(results(&out)[3], ("4", false));
        assert_eq!((outcome.updated, outcome.locked), (1, 3));
        assert_eq!(out.fields().iter().filter(|f| f.locked).count(), 1);
    }
}

fn entry(text: &str, bookmark: &str, path: &str) -> TocEntryInput {
    TocEntryInput {
        level: 1,
        text: text.into(),
        bookmark: Some(bookmark.into()),
        page_label: "3".into(),
        heading_path: Some(path.into()),
    }
}

fn toc_values(entries: &[TocEntryInput]) -> LayoutFieldValues {
    LayoutFieldValues {
        toc_entries: Some(entries.to_vec()),
        ..Default::default()
    }
}

#[test]
fn a_locked_heading_is_never_bookmarked() {
    for lock in ["contentLocked", "sdtContentLocked"] {
        for hyperlinks in [true, false] {
            let instr = if hyperlinks {
                r#"TOC \o "1-3" \h"#
            } else {
                r#"TOC \o "1-3""#
            };
            let toc = para(&field(instr, "old", ""));
            let held = "<w:sdtContent><w:p><w:r><w:t>Heading</w:t></w:r></w:p></w:sdtContent>";
            let body = format!(
                r#"{toc}<w:sdt><w:sdtPr><w:lock w:val="{lock}"/></w:sdtPr>{held}</w:sdt>{}"#,
                para(&field("SEQ Figure", "0", ""))
            );
            let doc = document(&body, &[], &[]);
            let entries = [entry("Heading", "_Toc_bf_1", "/body/p[2]")];
            let (out, outcome) = refresh(&doc, &toc_values(&entries));
            let main = text(&out, MAIN);
            assert!(main.contains(held));
            assert!(!main.contains("bookmarkStart"));
            assert_eq!(*results(&out).last().unwrap(), ("1", false));
            assert_eq!(main.contains(&toc), hyperlinks);
            if hyperlinks {
                assert_eq!(outcome.toc_entries, None);
                assert_eq!(
                    outcome.preserved_tocs[0].reason,
                    PreservedTocReason::LockedHeading
                );
                assert!(doc.update_toc_bytes(&entries, &opts()).is_err());
            } else {
                assert_eq!(
                    (outcome.toc_entries, outcome.preserved_tocs.len()),
                    (Some(1), 0)
                );
                assert_eq!(results(&out)[0], ("Heading\t3", false));
            }
        }
    }
}

#[test]
fn a_toc_is_rewritten_unless_it_holds_something_protected() {
    let heading = r#"<w:p><w:bookmarkStart w:id="4" w:name="_Toc9"/><w:r><w:t>One</w:t></w:r><w:bookmarkEnd w:id="4"/></w:p><w:p><w:r><w:t>Two</w:t></w:r></w:p>"#;
    let entries = [
        entry("One", "_Toc9", "/body/p[2]"),
        entry("Two", "_Toc_bf_1", "/body/p[3]"),
    ];
    let toc = |result: &str, begin: &str| {
        let old = field(r"TOC \h", "@", begin);
        para(&old.replace("<w:r><w:t>@</w:t></w:r>", result)) + heading
    };
    let old_page = field(r"PAGEREF _Toc9 \h", "1", "");
    let doc = document(&toc(&old_page, ""), &[], &[]);
    let (out, outcome) = refresh(&doc, &toc_values(&entries));
    assert_eq!(
        (outcome.toc_entries, outcome.preserved_tocs.len()),
        (Some(2), 0)
    );
    assert!(!out.fields()[0].dirty);
    let names: Vec<_> = out.bookmarks().iter().map(|b| b.name.as_str()).collect();
    assert_eq!(names, ["_Toc9", "_Toc_bf_1"]);

    let sdt = r#"<w:sdt><w:sdtPr/><w:sdtContent><w:r><w:t>x</w:t></w:r></w:sdtContent></w:sdt>"#;
    let locked_page = field("PAGEREF _Toc9", "1", r#" w:fldLock="true""#);
    let kept = [
        (
            toc(&old_page, r#" w:fldLock="1""#),
            PreservedTocReason::Locked,
        ),
        (toc(&locked_page, ""), PreservedTocReason::ProtectedContent),
        (toc(sdt, ""), PreservedTocReason::ProtectedContent),
        (
            toc(&field("DATE", "1", ""), ""),
            PreservedTocReason::ProtectedContent,
        ),
    ];
    for (body, reason) in kept {
        let doc = document(&body, &[], &[]);
        let (out, outcome) = refresh(&doc, &toc_values(&entries));
        assert_eq!(outcome.preserved_tocs.len(), 1);
        assert_eq!(outcome.preserved_tocs[0].reason, reason);
        assert_eq!(text(&out, MAIN), text(&doc, MAIN));
    }
    let (_, outcome) = refresh(&doc, &LayoutFieldValues::default());
    assert_eq!(
        outcome.preserved_tocs[0].reason,
        PreservedTocReason::NoEntries
    );
}
