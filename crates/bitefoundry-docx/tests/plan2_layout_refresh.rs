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

#[test]
fn only_the_references_a_toc_generates_are_replaced() {
    let toc = |switches: &str, instr: &str| {
        let old = field(&format!("TOC {switches}"), "@", "");
        let old = old.replace("<w:r><w:t>@</w:t></w:r>", &field(instr, "1", ""));
        let marks = r#"<w:bookmarkStart w:id="4" w:name="Intro"/><w:r><w:t>One</w:t></w:r><w:bookmarkEnd w:id="4"/>"#;
        document(&(para(&old) + &para(marks)), &[], &[])
    };
    let generated = [
        r"PAGEREF _Toc9 \h",
        r#"HYPERLINK \l "_Toc9""#,
        r"PAGEREF Heading1 \h",
        r"PAGEREF _Toc9 \h \* MERGEFORMAT",
        r#"HYPERLINK \l "_Toc9" \* MERGEFORMAT"#,
    ];
    let manual = [
        "PAGEREF Intro",
        r"PAGEREF Intro \h",
        "PAGEREF _Toc9",
        r#"PAGEREF "_Toc9" \h"#,
        r"HYPERLINK \l _Toc9",
        r#"HYPERLINK \l "Intro""#,
        r#"HYPERLINK "https://example.com""#,
        r#"HYPERLINK "https://example.com" \l "_Toc9""#,
        r"PAGEREF _Toc9 \h \p",
        r"PAGEREF _Toc9 \p \h",
        r"PAGEREF _Toc9 \h \p \* MERGEFORMAT",
        r"PAGEREF _Toc9 \h \* ROMAN",
        r"PAGEREF _Toc9 \h \# 00",
        r#"HYPERLINK \l "_Toc9" \n"#,
        r#"HYPERLINK \l "_Toc9" \o "Tip""#,
        r#"HYPERLINK \l "_Toc9" \t "_blank" \* MERGEFORMAT"#,
    ];
    let values = toc_values(&[entry("One", "Heading1", "/body/p[2]")]);
    let all = generated.iter().chain(&manual);
    let cases = all.clone().map(|i| (r"\o", i));
    for (switches, instr) in cases.chain(all.map(|i| (r"\o \h", i))) {
        let doc = toc(switches, instr);
        let (out, outcome) = refresh(&doc, &values);
        if switches.contains(r"\h") && generated.contains(instr) {
            assert_eq!(outcome.toc_entries, Some(1), "{switches} {instr}");
            assert!(outcome.preserved_tocs.is_empty());
        } else {
            let [kept] = outcome.preserved_tocs.as_slice() else {
                panic!("{switches} {instr}")
            };
            assert_eq!(kept.reason, PreservedTocReason::ProtectedContent);
            assert_eq!(text(&out, MAIN), text(&doc, MAIN));
        }
    }
}

#[test]
fn a_header_with_another_prefix_gets_runs_it_declares() {
    // element and attribute prefix, with what declares them
    let spellings = [
        ("x:", "x:", format!(r#"xmlns:x="{W}""#)),
        ("", "a:", format!(r#"xmlns="{W}" xmlns:a="{W}""#)),
        ("", "", format!(r#"xmlns="{W}""#)),
    ];
    for (tag, attr, declared) in spellings {
        let respell = |xml: &str| {
            let xml = xml.replace("</w:", &format!("</{tag}"));
            let xml = xml.replace("<w:", &format!("<{tag}"));
            xml.replace(" w:", &format!(" {attr}"))
        };
        // no separate run, a complex field, and simple fields with and without content
        let bare = r#"<w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r><w:r><w:instrText>PAGE</w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#;
        let simple = r#"<w:fldSimple w:instr="PAGE" w:dirty="1"><w:r><w:t>0</w:t></w:r></w:fldSimple><w:fldSimple w:instr="PAGE" w:dirty="1"/>"#;
        let inner = para(&(field("PAGE", "0", "") + bare + simple));
        let header = respell(&format!("<w:hdr @>{inner}</w:hdr>")).replace('@', &declared);
        let doc = document(
            r#"<w:p/><w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr>"#,
            &[("rId1", "header", "header1.xml")],
            &[("word/header1.xml", &header)],
        );
        assert_eq!(doc.fields().iter().filter(|f| f.dirty).count(), 4);
        let page = StoryPageValues {
            page: Some("i\tv".into()),
            num_pages: None,
        };
        let values = LayoutFieldValues {
            stories: BTreeMap::from([("word/header1.xml".into(), page)]),
            ..Default::default()
        };
        let (out, outcome) = refresh(&doc, &values);
        assert_eq!(outcome.updated, 4);
        assert_eq!(results(&out), [("i\tv", false); 4]);
        let xml = text(&out, "word/header1.xml");
        assert!(!xml.contains("w:") && !xml.contains("dirty"), "{xml}");
        assert_eq!(xml.matches(&format!("<{tag}tab/>")).count(), 4);
        assert_eq!(xml.matches(r#"fldCharType="separate""#).count(), 2);
        let (_, outcome) = refresh(&out, &values);
        assert_eq!((outcome.updated, outcome.unchanged), (0, 4));
    }
}

#[test]
fn a_foreign_dirty_attribute_is_not_the_mark() {
    let page = r#"<w:fldSimple xmlns:q="urn:q" q:dirty="true" w:instr="NUMPAGES" w:dirty="false"><w:r><w:t>0</w:t></w:r></w:fldSimple>"#;
    let doc = document(&para(page), &[], &[]);
    assert!(!doc.fields()[0].dirty);
    let values = LayoutFieldValues {
        num_pages: Some("2".into()),
        ..Default::default()
    };
    let main = text(&refresh(&doc, &values).0, MAIN);
    assert!(main.contains(r#"q:dirty="true" w:instr="NUMPAGES"><w:r>"#));
}

#[test]
fn a_toc_is_rewritten_with_the_prefixes_of_its_parts() {
    let body = para(&field(r"TOC \o \h", "old", "")) + "<w:p><w:r><w:t>One</w:t></w:r></w:p>";
    let styles = format!(
        r#"<y:styles xmlns:y="{W}"><y:style y:type="paragraph" y:styleId="Mine"><y:name y:val="TOC 1"/></y:style></y:styles>"#
    );
    let doc = document(
        &body,
        &[("rId1", "styles", "styles.xml")],
        &[("word/styles.xml", &styles)],
    );
    let respelled = text(&doc, MAIN)
        .replace("xmlns:w=", "xmlns:x=")
        .replace("<w:", "<x:")
        .replace("</w:", "</x:")
        .replace(" w:", " x:");
    let doc = with_main(&doc, respelled);

    let mut entries = vec![entry("One", "_Toc_bf_1", "/body/p[2]"); 2];
    entries[1].level = 2;
    let (out, outcome) = refresh(&doc, &toc_values(&entries));
    assert_eq!(outcome.toc_entries, Some(2));
    let main = text(&out, MAIN);
    assert!(!main.contains("w:") && !main.contains("dirty"), "{main}");
    assert!(main.contains(r#"<x:pStyle x:val="Mine"/>"#));
    assert_eq!(results(&out)[0], ("One\t3\nOne\t3", false));
    assert_eq!(out.bookmarks()[0].text, "One");
    let styles = text(&out, "word/styles.xml");
    assert!(!styles.contains("w:"));
    assert!(styles.contains(r#"<y:style y:type="paragraph" y:styleId="TOC2">"#));
}

/// `doc` with `xml` as its main part.
fn with_main(doc: &DocxDocument, xml: String) -> DocxDocument {
    let mut patch = PackagePatch::default();
    patch.replace(MAIN, xml.into_bytes());
    let package = OpcPackage::from_bytes(doc.source_bytes().to_vec(), OpcConfig::default());
    let bytes = package.unwrap().save_patched_to_bytes(&patch).unwrap();
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

#[test]
fn a_reopened_toc_paragraph_keeps_the_namespaces_it_declares() {
    let respell = |xml: String| {
        let xml = xml.replace("<w:", "<x:").replace("</w:", "</x:");
        xml.replace(" w:", " x:")
    };
    let marks = field(r"TOC \o", "old", "");
    let (head, tail) = marks.split_at(marks.rfind("<w:r>").unwrap());
    let open = format!(r#"<x:p xmlns:x="{W}" xmlns:q='urn:"q"' x:rsidR="00AB" q:id="1">"#);
    let one = open.clone() + &respell(marks.clone()) + r#"<q:after q:v="1"/></x:p>"#;
    // the field ends in a paragraph of its own, which declares nothing
    let two = format!("{open}{}</x:p><w:p>{tail}</w:p>", respell(head.into()));
    let mut entries = vec![entry("One", "_Toc_bf_1", "/body/p[2]"); 3];
    entries[1].text = "Two".into();
    entries[2].text = "Three".into();
    for (toc, reopened) in [(one, 3), (two, 2)] {
        let doc = document(&(toc + "<w:p/>"), &[], &[]);
        let (out, outcome) = refresh(&doc, &toc_values(&entries));
        assert_eq!(outcome.toc_entries, Some(3));
        assert_eq!(results(&out), [("One\t3\nTwo\t3\nThree\t3", false)]);
        let main = text(&out, MAIN);
        assert_eq!(main.matches(&open).count(), 1);
        // only the declarations are repeated, not the paragraph's own attributes
        let again = format!(r#"</x:p><x:p xmlns:x="{W}" xmlns:q='urn:"q"'>"#);
        assert_eq!(main.matches(&again).count(), reopened, "{main}");
    }
}

#[test]
fn a_toc_paragraph_keeps_its_section_break_whatever_its_prefix() {
    let sect = r#"<w:sectPr><w:pgSz w:w="5000" w:h="6000"/></w:sectPr>"#;
    let toc = field(r"TOC \o", "old", "");
    let body = |ppr: &str| format!("<w:p><w:pPr>{ppr}</w:pPr>{toc}</w:p><w:p/>");
    let respell = |xml: String| {
        // the default namespace everywhere but in the section's properties
        let xml = xml.replace(sect, "@").replace("<w:", "<");
        let xml = xml.replace("</w:", "</").replace('@', sect);
        xml.replace("<document ", &format!(r#"<document xmlns="{W}" "#))
    };
    let foreign = r#"<sectPr xmlns="urn:q"/>"#;
    let entries = [entry("One", "_Toc_bf_1", "/body/p[2]")];
    for (ppr, sections) in [(sect, 2), (foreign, 1)] {
        for bom in ["", "\u{feff}"] {
            let doc = document(&body(ppr), &[], &[]);
            let doc = with_main(&doc, bom.to_string() + &respell(text(&doc, MAIN)));
            assert_eq!(doc.sections().len(), sections);
            let (out, outcome) = refresh(&doc, &toc_values(&entries));
            assert_eq!(outcome.toc_entries, Some(1));
            assert_eq!(results(&out), [("One\t3", false)]);
            let main = text(&out, MAIN);
            assert_eq!(out.sections().len(), sections, "{main}");
            assert_eq!(main.contains(sect), sections == 2);
            assert!(!main.contains(foreign));
        }
    }
}

#[test]
fn a_seq_switch_outside_ascii_is_reported() {
    let doc = document(
        &paras(&[(r"SEQ Figure \한", "7"), (r"SEQ Figure \한 é", "8")]),
        &[],
        &[],
    );
    let (out, outcome) = refresh(&doc, &LayoutFieldValues::default());
    assert_eq!(results(&out), [("7", true), ("8", true)]);
    assert_eq!(text(&out, MAIN), text(&doc, MAIN));
    let switches: Vec<_> = outcome
        .unsupported_switches
        .iter()
        .map(|u| u.switches.join("|"))
        .collect();
    assert_eq!(switches, [r"\한", r"\한 é"]);
}
