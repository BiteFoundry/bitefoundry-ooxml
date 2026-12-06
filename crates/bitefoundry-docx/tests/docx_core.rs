//! `bitefoundry-docx` core: reading (`outline`, `get`, revisions, comments) and boundary-safe
//! split-run `fill`. Golden fixtures are shared with `bitefoundry-opc` and only read; synthetic
//! documents are built in memory from `contract_kr.docx`.

use bitefoundry_docx::{
    DocTarget, DocxDocument, DocxError, FillChange, GetContent, InlineSegment, ParagraphData,
    RevisionKind,
};
use bitefoundry_opc::{OpcConfig, OpcError, OpcPackage, PackagePatch};
use std::collections::BTreeMap;
use std::fs;
use std::io::{Cursor, Read};
use std::path::{Component, Path, PathBuf};
use zip::ZipArchive;

const DOC: &str = "word/document.xml";
const NS: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wp="urn:test:wp" xmlns:wps="urn:test:wps""#;

fn fixture(name: &str) -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../bitefoundry-opc/tests/fixtures")
        .join(name)
}

fn scratch(test: &str) -> PathBuf {
    let dir = Path::new(env!("CARGO_TARGET_TMPDIR"))
        .join("docx_core")
        .join(test);
    let _ = fs::remove_dir_all(&dir);
    fs::create_dir_all(&dir).unwrap();
    dir
}

fn vars(pairs: &[(&str, &str)]) -> BTreeMap<String, String> {
    pairs
        .iter()
        .map(|(k, v)| (k.to_string(), v.to_string()))
        .collect()
}

fn change(token: &str, path: &str) -> FillChange {
    let (token, path) = (token.to_string(), path.to_string());
    FillChange { token, path }
}

/// A WordprocessingML main part whose `<w:body>` holds `inner`.
fn document(inner: &str) -> String {
    format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {NS}><w:body>{inner}<w:sectPr/></w:body></w:document>"#
    )
}

/// `contract_kr.docx` with parts replaced or added (`Some`) or removed (`None`).
fn synth(parts: &[(&str, Option<&[u8]>)]) -> Vec<u8> {
    let package = OpcPackage::open(fixture("contract_kr.docx")).unwrap();
    let mut patch = PackagePatch::default();
    for (name, bytes) in parts {
        match bytes {
            Some(b) if package.has_part(name) => patch.replace(*name, b.to_vec()),
            Some(b) => patch.add(*name, b.to_vec()),
            None => patch.remove(*name),
        };
    }
    package.save_patched_to_bytes(&patch).unwrap()
}

fn synth_doc(xml: &str) -> DocxDocument {
    open_bytes(synth(&[(DOC, Some(xml.as_bytes()))]))
}

fn open_bytes(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

fn part(package: &[u8], name: &str) -> String {
    let package = OpcPackage::from_bytes(package.to_vec(), OpcConfig::default()).unwrap();
    String::from_utf8(package.read_part(name).unwrap()).unwrap()
}

fn para(doc: &DocxDocument, path: &str) -> ParagraphData {
    match doc.get(&DocTarget::parse(path).unwrap()).unwrap() {
        GetContent::Paragraph(p) => p,
        other => panic!("{path}: {other:?}"),
    }
}

/// `(token, path, byte_offset, boundary)` of a `TokenCrossesBoundary` error.
fn crossing(err: DocxError) -> (String, String, usize, String) {
    match err {
        DocxError::TokenCrossesBoundary {
            token,
            path,
            byte_offset,
            boundary,
        } => (token, path, byte_offset, boundary),
        other => panic!("expected TokenCrossesBoundary, got {other:?}"),
    }
}

/// One ZIP entry as stored: name, CRC32 and the still-compressed bytes.
#[derive(Debug, PartialEq)]
struct RawEntry {
    name: String,
    crc32: u32,
    raw: Vec<u8>,
}

fn raw_entries(zip_bytes: &[u8]) -> Vec<RawEntry> {
    let mut zip = ZipArchive::new(Cursor::new(zip_bytes)).unwrap();
    (0..zip.len())
        .map(|i| {
            let mut entry = zip.by_index_raw(i).unwrap();
            let mut raw = Vec::new();
            entry.read_to_end(&mut raw).unwrap();
            let (name, crc32) = (entry.name().unwrap().into_owned(), entry.crc32());
            RawEntry { name, crc32, raw }
        })
        .collect()
}

/// Same entry names in the same order, and every entry not in `changed` raw-identical.
fn assert_raw_copied(before: &[u8], after: &[u8], changed: &[&str]) -> Vec<String> {
    let (before, after) = (raw_entries(before), raw_entries(after));
    let names = |e: &[RawEntry]| e.iter().map(|e| e.name.clone()).collect::<Vec<_>>();
    assert_eq!(names(&before), names(&after), "entries added or removed");
    let mut copied = Vec::new();
    for (old, new) in before.iter().zip(&after) {
        if !changed.contains(&new.name.as_str()) {
            assert_eq!(old, new, "{} was not raw-copied", new.name);
            copied.push(new.name.clone());
        }
    }
    copied
}

// ---- 1. golden read + get ----

#[test]
fn golden_contract_reads_outline_revisions_comments_and_paths() {
    let doc = DocxDocument::open(fixture("contract_kr.docx")).unwrap();
    assert_eq!(doc.main_part(), DOC);
    let o = doc.outline();
    let counts = (o.paragraph_count, o.body_paragraph_count, o.table_count);
    assert_eq!(counts, (6, 4, 1));
    assert_eq!((o.revision_count, o.comment_count), (3, 1));
    assert!(!o.digitally_signed);
    assert!(o.headings.is_empty());

    let p1 = para(&doc, "/body/p[1]");
    assert_eq!(p1.text, "본 계약은 {{회사명}}과(와) 체결합니다.");
    assert_eq!(p1.bookmark_names, ["bm_client"]);
    assert!(
        matches!(&p1.segments[1], InlineSegment::Text { text, bold: true, .. } if text == "{{")
    );
    assert!(matches!(
        &p1.segments[4],
        InlineSegment::Text { italic: true, .. }
    ));

    let p2 = para(&doc, "/body/p[2]");
    assert_eq!(p2.text, "지급 기한은 15일 이내입니다.");
    assert_eq!(p2.comment_ids, ["30"]);
    assert!(p2.segments.iter().any(|s| matches!(s,
        InlineSegment::Deleted { id, author: Some(a), text, .. } if id == "21" && a == "이검토" && text == "30일")));
    assert_eq!(para(&doc, "/body/p[3]").text, "경계 테스트: {{경계토큰}}");
    assert_eq!(
        para(&doc, "/body/p[4]").text,
        "",
        "mc:AlternateContent is not paragraph text"
    );

    let revisions: Vec<_> = doc
        .revisions()
        .iter()
        .map(|r| {
            (
                r.id.as_str(),
                r.kind,
                r.author.as_deref(),
                r.path.as_str(),
                r.text.as_str(),
            )
        })
        .collect();
    assert_eq!(
        revisions,
        [
            (
                "21",
                RevisionKind::Delete,
                Some("이검토"),
                "/body/p[2]",
                "30일"
            ),
            (
                "20",
                RevisionKind::Insert,
                Some("김법무"),
                "/body/p[2]",
                "15일"
            ),
            (
                "22",
                RevisionKind::Insert,
                Some("김법무"),
                "/body/p[3]",
                "토큰}}"
            ),
        ]
    );
    assert_eq!(
        doc.revisions()[0].date.as_deref(),
        Some("2026-12-02T10:00:00Z")
    );

    let c = &doc.comments()[0];
    let comment = (
        c.id.as_str(),
        c.author.as_deref(),
        c.date.as_deref(),
        c.initials.as_deref(),
    );
    assert_eq!(
        comment,
        ("30", Some("박PM"), Some("2026-12-02T12:00:00Z"), Some("PM"))
    );
    assert_eq!(c.text, "재무팀 승인 완료");
    assert_eq!(c.anchor_path.as_deref(), Some("/body/p[2]"));

    // get: body, table, cell, cell paragraph
    match doc.get(&DocTarget::Body).unwrap() {
        GetContent::Body { blocks } => assert_eq!(blocks.len(), 5),
        other => panic!("{other:?}"),
    }
    match doc.get(&DocTarget::parse("/body/tbl[1]").unwrap()).unwrap() {
        GetContent::Table(t) => {
            assert_eq!(t.path, "/body/tbl[1]");
            assert_eq!((t.rows.len(), t.rows[0].cells.len()), (1, 2));
        }
        other => panic!("{other:?}"),
    }
    match doc
        .get(&DocTarget::parse("/body/tbl[1]/tr[1]/tc[2]").unwrap())
        .unwrap()
    {
        GetContent::Cell(c) => assert_eq!(c.path, "/body/tbl[1]/tr[1]/tc[2]"),
        other => panic!("{other:?}"),
    }
    assert_eq!(para(&doc, "/body/tbl[1]/tr[1]/tc[1]/p[1]").text, "대표자");
    assert_eq!(
        para(&doc, "/body/tbl[1]/tr[1]/tc[2]/p[1]").text,
        "{{대표자}}"
    );

    // every emitted path can be passed back to `get`
    let emitted = doc.revisions().iter().map(|r| r.path.clone());
    for path in emitted.chain(doc.comments().iter().filter_map(|c| c.anchor_path.clone())) {
        doc.get(&DocTarget::parse(&path).unwrap()).unwrap();
    }

    // malformed syntax vs. well-formed but missing
    for bad in [
        "/body/x[1]",
        "/body/p[0]",
        "body/p[1]",
        "/body/tbl[1]/tr[1]",
    ] {
        assert!(
            matches!(DocTarget::parse(bad), Err(DocxError::InvalidPath(_))),
            "{bad}"
        );
    }
    for missing in [
        "/body/p[9]",
        "/body/tbl[2]",
        "/body/tbl[1]/tr[1]/tc[3]",
        "/body/tbl[1]/tr[1]/tc[1]/p[2]",
    ] {
        let err = doc.get(&DocTarget::parse(missing).unwrap()).unwrap_err();
        assert!(
            matches!(&err, DocxError::TargetNotFound(p) if p == missing),
            "{missing}: {err:?}"
        );
    }
}

// ---- 2. golden fill ----

#[test]
fn golden_contract_fill_splices_only_text_and_preserves_everything_else() {
    let source = fs::read(fixture("contract_kr.docx")).unwrap();
    let doc = DocxDocument::open(fixture("contract_kr.docx")).unwrap();
    let v = vars(&[
        ("회사명", "바이트파운드리"),
        ("대표자", "홍길동"),
        ("미사용", "x"),
    ]);
    let (bytes, outcome) = doc.fill_bytes(&v).unwrap();
    assert_eq!(
        outcome.replacements,
        [
            change("{{회사명}}", "/body/p[1]"),
            change("{{대표자}}", "/body/tbl[1]/tr[1]/tc[2]/p[1]"),
        ]
    );
    assert_eq!(outcome.unmatched_keys, ["미사용"]);

    // Exactly the five touched <w:t> spans changed; every other byte of the part is kept.
    let expected = part(&source, DOC)
        .replacen("<w:t>{{</w:t>", "<w:t>바이트파운드리</w:t>", 1)
        .replacen("<w:t>회사</w:t>", "<w:t></w:t>", 1)
        .replacen("<w:t>명}}</w:t>", "<w:t></w:t>", 1)
        .replacen("<w:t>{{대표</w:t>", "<w:t>홍길동</w:t>", 1)
        .replacen("<w:t>자}}</w:t>", "<w:t></w:t>", 1);
    let xml = part(&bytes, DOC);
    assert_eq!(xml, expected);
    assert!(xml.contains(r#"<w:bookmarkStart w:id="10" w:name="bm_client"/><w:r><w:rPr><w:b/><w:color w:val="1F4E79"/></w:rPr><w:t>바이트파운드리</w:t></w:r>"#));
    assert!(xml.contains("<mc:AlternateContent><mc:Choice Requires=\"bf\">"));

    // Untouched parts are raw-copied (compressed bytes + CRC), nothing is added or removed.
    let copied = assert_raw_copied(&source, &bytes, &[DOC]);
    assert!(copied.iter().any(|n| n == "word/fonts/existing.odttf"));
    let fonts = |b: &[u8]| {
        raw_entries(b)
            .iter()
            .filter(|e| e.name.starts_with("word/fonts/"))
            .count()
    };
    let added_font_parts = fonts(&bytes) - fonts(&source);
    assert_eq!(added_font_parts, 0);

    let out = open_bytes(bytes);
    let p1 = para(&out, "/body/p[1]");
    assert_eq!(p1.text, "본 계약은 바이트파운드리과(와) 체결합니다.");
    assert_eq!(p1.bookmark_names, ["bm_client"]);
    assert_eq!(para(&out, "/body/tbl[1]/tr[1]/tc[2]/p[1]").text, "홍길동");
    assert_eq!(out.revisions(), doc.revisions());
    assert_eq!(out.comments(), doc.comments());
    assert_eq!(out.outline(), doc.outline());
}

// ---- 3. golden atomic abort ----

#[test]
fn golden_contract_boundary_token_aborts_whole_fill_and_writes_nothing() {
    let doc = DocxDocument::open(fixture("contract_kr.docx")).unwrap();
    let v = vars(&[("회사명", "바이트파운드리"), ("경계토큰", "x")]);
    let expected = (
        "{{경계토큰}}".to_string(),
        "/body/p[3]".to_string(),
        1211,
        "<w:ins>".to_string(),
    );
    assert_eq!(crossing(doc.fill_bytes(&v).unwrap_err()), expected);

    let dir = scratch("boundary_abort");
    let dst = dir.join("out.docx");
    assert_eq!(crossing(doc.fill_save(&dst, &v).unwrap_err()), expected);
    assert!(!dst.exists());
    assert_eq!(
        fs::read_dir(&dir).unwrap().count(),
        0,
        "no temp file left behind"
    );
}

// ---- 4. negative fixtures ----

#[test]
fn signed_package_is_read_but_never_filled_and_dtd_is_refused() {
    let doc = DocxDocument::open(fixture("negative/signed_doc.docx")).unwrap();
    assert!(doc.outline().digitally_signed);
    let v = vars(&[("회사명", "x")]);
    let signed = |e: DocxError| matches!(e, DocxError::Opc(OpcError::DigitallySigned(_)));
    assert!(signed(doc.fill_bytes(&v).unwrap_err()));
    let dst = scratch("signed").join("out.docx");
    assert!(signed(doc.fill_save(&dst, &v).unwrap_err()));
    assert!(!dst.exists());

    let err = DocxDocument::open(fixture("negative/xxe_dtd.docx"))
        .err()
        .unwrap();
    assert!(
        matches!(&err, DocxError::Opc(OpcError::DtdForbidden(p)) if p == DOC),
        "{err:?}"
    );
}

// ---- 5. BOM, entities, comments, CDATA, merged matches ----

#[test]
fn bom_entities_comments_cdata_and_several_matches_per_text_node() {
    let inner = concat!(
        r#"<w:p><w:r><w:t>A&amp;앞{{a}}중<!--keep-->{{b}}뒤</w:t></w:r></w:p>"#,
        r#"<w:p><w:r><w:t>{{a</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>}}-{{</w:t></w:r><w:r><w:t>b}}</w:t></w:r></w:p>"#,
        r#"<w:p><w:r><w:t><![CDATA[x{{c}}y]]></w:t></w:r></w:p>"#,
        r#"<w:p><w:r><w:t>{{&#x61;}}&lt;{{b}}</w:t></w:r></w:p>"#,
        r#"<w:p><w:r><w:t>{{z</w:t></w:r><w:hyperlink><w:r><w:t>}}</w:t></w:r></w:hyperlink></w:p>"#,
    );
    let xml = format!("\u{feff}{}", document(inner));
    let doc = synth_doc(&xml);
    assert_eq!(para(&doc, "/body/p[1]").text, "A&앞{{a}}중{{b}}뒤");
    assert_eq!(para(&doc, "/body/p[3]").text, "x{{c}}y");
    assert_eq!(para(&doc, "/body/p[4]").text, "{{a}}<{{b}}");

    let v = vars(&[("a", "가&<"), ("b", "B"), ("c", "1]]>2&")]);
    let (bytes, outcome) = doc.fill_bytes(&v).unwrap();
    let paths: Vec<_> = outcome
        .replacements
        .iter()
        .map(|c| c.path.as_str())
        .collect();
    let expected_paths = [
        "/body/p[1]",
        "/body/p[1]",
        "/body/p[2]",
        "/body/p[2]",
        "/body/p[3]",
        "/body/p[4]",
        "/body/p[4]",
    ];
    assert_eq!(paths, expected_paths);
    assert!(outcome.unmatched_keys.is_empty());

    let expected = xml
        .replacen(
            "A&amp;앞{{a}}중<!--keep-->{{b}}뒤",
            "A&amp;앞가&amp;&lt;중<!--keep-->B뒤",
            1,
        )
        .replacen("<w:t>{{a</w:t>", "<w:t>가&amp;&lt;</w:t>", 1)
        .replacen("<w:t>}}-{{</w:t>", "<w:t>-B</w:t>", 1)
        .replacen("<w:t>b}}</w:t>", "<w:t></w:t>", 1)
        .replacen(
            "<![CDATA[x{{c}}y]]>",
            "<![CDATA[x]]>1]]&gt;2&amp;<![CDATA[y]]>",
            1,
        )
        .replacen("{{&#x61;}}&lt;{{b}}", "가&amp;&lt;&lt;B", 1);
    assert_eq!(
        part(&bytes, DOC),
        expected,
        "BOM kept and splice offsets exact"
    );

    let out = open_bytes(bytes);
    assert_eq!(para(&out, "/body/p[1]").text, "A&앞가&<중B뒤");
    assert_eq!(para(&out, "/body/p[2]").text, "가&<-B");
    assert_eq!(para(&out, "/body/p[3]").text, "x1]]>2&y");
    assert_eq!(para(&out, "/body/p[4]").text, "가&<<B");

    // byte offsets stay in original part coordinates (the 3 BOM bytes included)
    let (token, path, at, boundary) = crossing(doc.fill_bytes(&vars(&[("z", "Z")])).unwrap_err());
    assert_eq!((token.as_str(), path.as_str()), ("{{z}}", "/body/p[5]"));
    assert_eq!(
        (at, boundary.as_str()),
        (xml.find("{{z").unwrap(), "<w:hyperlink>")
    );
}

// ---- 6. multiline, tab, empty, xml:space, non-recursive, validation ----

#[test]
fn multiline_tab_empty_and_xml_space_values() {
    let inner = concat!(
        r#"<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>[{{m}}]</w:t></w:r></w:p>"#,
        r#"<w:p><w:r><w:t xml:space="default">x{{s}}</w:t></w:r><w:r><w:t xml:space='default'>{{s}}y</w:t></w:r><w:r><w:t>{{s}}</w:t></w:r></w:p>"#,
        r#"<w:p><w:r><w:t>a{{e}}b</w:t></w:r><w:r><w:t>{{r}}</w:t></w:r></w:p>"#,
    );
    let xml = document(inner);
    let doc = synth_doc(&xml);
    let v = vars(&[
        ("m", "줄1\r\n줄2\t탭"),
        ("s", " pad "),
        ("e", ""),
        ("r", "{{e}}"),
    ]);
    let (bytes, outcome) = doc.fill_bytes(&v).unwrap();
    assert_eq!(outcome.replacements.len(), 6);
    assert!(outcome.unmatched_keys.is_empty());

    let expected = xml
        .replacen(
            "<w:t>[{{m}}]</w:t>",
            "<w:t>[줄1</w:t><w:br/><w:t>줄2</w:t><w:tab/><w:t>탭]</w:t>",
            1,
        )
        .replacen(
            r#"<w:t xml:space="default">x{{s}}</w:t>"#,
            r#"<w:t xml:space="preserve">x pad </w:t>"#,
            1,
        )
        .replacen(
            "<w:t xml:space='default'>{{s}}y</w:t>",
            "<w:t xml:space='preserve'> pad y</w:t>",
            1,
        )
        .replacen(
            "<w:t>{{s}}</w:t>",
            r#"<w:t xml:space="preserve"> pad </w:t>"#,
            1,
        )
        .replacen("<w:t>a{{e}}b</w:t>", "<w:t>ab</w:t>", 1)
        .replacen("<w:t>{{r}}</w:t>", "<w:t>{{e}}</w:t>", 1);
    let got = part(&bytes, DOC);
    assert_eq!(got, expected);
    assert_eq!(
        got.matches("xml:space").count(),
        3,
        "no duplicate xml:space attribute"
    );

    let out = open_bytes(bytes);
    let p1 = para(&out, "/body/p[1]");
    assert_eq!(p1.text, "[줄1\n줄2\t탭]");
    assert!(matches!(p1.segments[1], InlineSegment::LineBreak));
    assert!(matches!(p1.segments[3], InlineSegment::Tab));
    let bold = |s: &InlineSegment| matches!(s, InlineSegment::Text { bold: true, .. });
    assert_eq!(
        p1.segments.iter().filter(|s| bold(s)).count(),
        3,
        "<w:rPr> kept for every piece"
    );
    assert_eq!(para(&out, "/body/p[2]").text, "x pad  pad y pad ");
    assert_eq!(
        para(&out, "/body/p[3]").text,
        "ab{{e}}",
        "values are not re-scanned"
    );
}

#[test]
fn invalid_keys_and_values_are_rejected_before_anything_else() {
    let doc = DocxDocument::open(fixture("contract_kr.docx")).unwrap();
    for key in ["", "a{b", "a}b", "a\nb", "a\rb", "a\0b"] {
        let err = doc.fill_bytes(&vars(&[(key, "v")])).unwrap_err();
        assert!(
            matches!(&err, DocxError::InvalidFillKey(k) if k == key),
            "{key:?}: {err:?}"
        );
    }
    for value in ["\u{1}", "a\u{b}", "\u{FFFE}", "x\u{FFFF}"] {
        let err = doc.fill_bytes(&vars(&[("k", value)])).unwrap_err();
        assert!(
            matches!(&err, DocxError::InvalidFillValue { key, .. } if key == "k"),
            "{value:?}: {err:?}"
        );
    }
    // checked before any token: a bad value fails even next to a boundary-crossing token
    let err = doc
        .fill_bytes(&vars(&[("경계토큰", "x"), ("k", "\u{2}")]))
        .unwrap_err();
    assert!(matches!(err, DocxError::InvalidFillValue { .. }));
    doc.fill_bytes(&vars(&[("k", "tab\tnew\nline\r")])).unwrap();
}

// ---- 7. nested containers, nested tables, fields, deletions ----

#[test]
fn nested_containers_tables_fields_and_deletions() {
    let inner = concat!(
        // p1: paragraphs inside a text box and mc:AlternateContent are not body paragraphs
        r#"<w:p><w:r><w:t>앞</w:t></w:r><w:r><w:drawing><wp:inline><wps:txbx><w:txbxContent>"#,
        r#"<w:p><w:r><w:t>{{상자}}</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>상자표</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>"#,
        r#"</w:txbxContent></wps:txbx></wp:inline></w:drawing></w:r><w:r><mc:AlternateContent><mc:Choice Requires="wps">"#,
        r#"<w:p><w:r><w:t>대체</w:t></w:r></w:p></mc:Choice><mc:Fallback><w:pict><w:p/></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>"#,
        // p2
        r#"<w:p><w:r><w:t>{{본문}}</w:t></w:r></w:p>"#,
        // tbl1 with a nested table
        r#"<w:tbl><w:tr><w:tc><w:p><w:r><w:t>바깥</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>{{안쪽}}</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/></w:tc></w:tr></w:tbl>"#,
        // p3 + p4: one field spanning two paragraphs
        r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> MERGEFIELD x </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>{{필드1}}</w:t></w:r></w:p>"#,
        r#"<w:p><w:r><w:t>{{필드2}}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t>{{뒤}}</w:t></w:r></w:p>"#,
        // p5: deletion inside the token
        r#"<w:p><w:r><w:t>{{회</w:t></w:r><w:del w:id="5" w:author="A"><w:r><w:delText>구</w:delText></w:r></w:del><w:r><w:t>사명}}</w:t></w:r></w:p>"#,
        // p6: deletion nested in an insertion
        r#"<w:p><w:ins w:id="6" w:author="I"><w:r><w:t>새</w:t></w:r><w:del w:id="7" w:author="D"><w:r><w:delText>헌</w:delText></w:r></w:del></w:ins></w:p>"#,
        // p7: deleted paragraph mark
        r#"<w:p><w:pPr><w:rPr><w:del w:id="8" w:author="M" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr><w:r><w:t>문단</w:t></w:r></w:p>"#,
        // p8: token wholly inside deleted text
        r#"<w:p><w:del w:id="9" w:author="A"><w:r><w:delText>{{삭제}}</w:delText></w:r></w:del></w:p>"#,
    );
    let xml = document(inner);
    let doc = synth_doc(&xml);
    let o = doc.outline();
    let counts = (o.paragraph_count, o.body_paragraph_count, o.table_count);
    assert_eq!(counts, (11, 8, 1));
    assert_eq!(para(&doc, "/body/p[1]").text, "앞");
    assert_eq!(para(&doc, "/body/p[2]").text, "{{본문}}");
    assert_eq!(para(&doc, "/body/tbl[1]/tr[1]/tc[1]/p[2]").text, "");
    let nested = "/body/tbl[1]/tr[1]/tc[1]/tbl[1]/tr[1]/tc[1]/p[1]";
    assert_eq!(para(&doc, nested).text, "{{안쪽}}");
    match doc
        .get(&DocTarget::parse("/body/tbl[1]/tr[1]/tc[1]/tbl[1]").unwrap())
        .unwrap()
    {
        GetContent::Table(t) => assert_eq!(
            t.rows[0].cells[0].path,
            "/body/tbl[1]/tr[1]/tc[1]/tbl[1]/tr[1]/tc[1]"
        ),
        other => panic!("{other:?}"),
    }
    assert_eq!(para(&doc, "/body/p[5]").text, "{{회사명}}");

    let p6 = para(&doc, "/body/p[6]");
    assert_eq!(p6.text, "새");
    assert!(matches!(&p6.segments[..], [
        InlineSegment::Inserted { id: i, text: t1, .. },
        InlineSegment::Deleted { id: d, text: t2, .. },
    ] if i == "6" && t1 == "새" && d == "7" && t2 == "헌"));
    let revisions: Vec<_> = doc
        .revisions()
        .iter()
        .map(|r| (r.id.as_str(), r.kind, r.path.as_str(), r.text.as_str()))
        .collect();
    assert_eq!(
        revisions,
        [
            ("5", RevisionKind::Delete, "/body/p[5]", "구"),
            ("6", RevisionKind::Insert, "/body/p[6]", "새"),
            ("7", RevisionKind::Delete, "/body/p[6]", "헌"),
            ("8", RevisionKind::ParagraphMarkDelete, "/body/p[7]", "¶"),
            ("9", RevisionKind::Delete, "/body/p[8]", "{{삭제}}"),
        ]
    );
    assert_eq!(doc.revisions()[3].author.as_deref(), Some("M"));
    assert_eq!(o.revision_count, 5);

    // fill targets are not shifted by the nested paragraphs and tables
    let (bytes, outcome) = doc
        .fill_bytes(&vars(&[("본문", "BODY"), ("안쪽", "IN"), ("뒤", "AFTER")]))
        .unwrap();
    let expected = [
        change("{{본문}}", "/body/p[2]"),
        change("{{안쪽}}", nested),
        change("{{뒤}}", "/body/p[4]"),
    ];
    assert_eq!(outcome.replacements, expected);
    let out = open_bytes(bytes);
    assert_eq!(para(&out, "/body/p[2]").text, "BODY");
    assert_eq!(para(&out, nested).text, "IN");
    assert_eq!(para(&out, "/body/p[4]").text, "{{필드2}}AFTER");

    let fail = |key: &str| crossing(doc.fill_bytes(&vars(&[(key, "x")])).unwrap_err());
    let at = |needle: &str| xml.find(needle).unwrap();
    assert_eq!(
        fail("필드1"),
        (
            "{{필드1}}".into(),
            "/body/p[3]".into(),
            at("{{필드1"),
            "<w:fldChar>".into()
        )
    );
    assert_eq!(
        fail("필드2"),
        (
            "{{필드2}}".into(),
            "/body/p[4]".into(),
            at("{{필드2"),
            "<w:fldChar>".into()
        )
    );
    assert_eq!(
        fail("회사명"),
        (
            "{{회사명}}".into(),
            "/body/p[5]".into(),
            at("{{회"),
            "<w:del>".into()
        )
    );
    assert_eq!(
        fail("삭제"),
        (
            "{{삭제}}".into(),
            "/body/p[8]".into(),
            at("{{삭제"),
            "<w:del>".into()
        )
    );
    assert_eq!(
        fail("상자"),
        (
            "{{상자}}".into(),
            "/body/p[1]".into(),
            at("{{상자"),
            "<w:drawing>".into()
        )
    );
}

// ---- 8. headings + comment anchors ----

#[test]
fn headings_follow_outline_levels_styles_and_names() {
    let styles = format!(
        r#"<?xml version="1.0" encoding="UTF-8"?><w:styles {NS}>{}</w:styles>"#,
        concat!(
            r#"<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style>"#,
            r#"<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/></w:style>"#,
            r#"<w:style w:type="paragraph" w:styleId="Base2"><w:pPr><w:outlineLvl w:val="1"/></w:pPr></w:style>"#,
            r#"<w:style w:type="paragraph" w:styleId="Custom"><w:basedOn w:val="Base2"/></w:style>"#,
            r#"<w:style w:type="paragraph" w:styleId="1"><w:name w:val="Heading 3"/></w:style>"#,
            r#"<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/></w:style>"#,
            r#"<w:style w:type="paragraph" w:styleId="CycA"><w:basedOn w:val="CycB"/></w:style>"#,
            r#"<w:style w:type="paragraph" w:styleId="CycB"><w:basedOn w:val="CycA"/></w:style>"#,
            r#"<w:style w:type="character" w:styleId="TitleChar"><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>"#,
        )
    );
    let p = |ppr: &str, text: &str| {
        format!("<w:p><w:pPr>{ppr}</w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>")
    };
    let style = |id: &str| format!(r#"<w:pStyle w:val="{id}"/>"#);
    let inner = [
        p(&style("Title"), "제목"),
        p(&style("Heading1"), "1장"),
        p(&style("Custom"), "1.1"),
        p(r#"<w:outlineLvl w:val="2"/>"#, "직접"),
        p(
            &format!(r#"{}<w:outlineLvl w:val="9"/>"#, style("Heading1")),
            "본문으로",
        ),
        p(&style("Heading2"), "2단계"),
        p(&style("CycA"), "순환"),
        p(&style("1"), "현지화"),
        p(&style("TitleChar"), "문자스타일"),
    ]
    .concat();
    let xml = document(&inner);
    let doc = open_bytes(synth(&[
        (DOC, Some(xml.as_bytes())),
        ("word/styles.xml", Some(styles.as_bytes())),
    ]));
    let headings: Vec<_> = doc
        .outline()
        .headings
        .iter()
        .map(|h| {
            (
                h.path.as_str(),
                h.level,
                h.style.as_deref(),
                h.text.as_str(),
            )
        })
        .collect();
    assert_eq!(
        headings,
        [
            ("/body/p[2]", 1, Some("Heading1"), "1장"),
            ("/body/p[3]", 2, Some("Custom"), "1.1"),
            ("/body/p[4]", 3, None, "직접"),
            ("/body/p[6]", 2, Some("Heading2"), "2단계"),
            ("/body/p[8]", 3, Some("1"), "현지화"),
        ]
    );
    assert_eq!(
        para(&doc, "/body/p[1]").heading_level,
        None,
        "Title is not promoted"
    );
    assert_eq!(
        para(&doc, "/body/p[5]").heading_level,
        None,
        "outlineLvl 9 overrides the style"
    );
}

#[test]
fn comment_anchor_prefers_range_start_over_reference() {
    let inner = concat!(
        r#"<w:p><w:commentRangeStart w:id="5"/><w:r><w:t>범위 시작</w:t></w:r></w:p>"#,
        r#"<w:p><w:r><w:t>끝</w:t></w:r><w:commentRangeEnd w:id="5"/><w:r><w:commentReference w:id="5"/></w:r><w:r><w:commentReference w:id="6"/></w:r></w:p>"#,
    );
    let comments = format!(
        r#"<?xml version="1.0" encoding="UTF-8"?><w:comments {NS}>{}</w:comments>"#,
        concat!(
            r#"<w:comment w:id="5" w:author="A"><w:p><w:r><w:t>첫 줄</w:t></w:r></w:p><w:p><w:r><w:t>둘째 &amp; 줄</w:t></w:r></w:p></w:comment>"#,
            r#"<w:comment w:id="6" w:author="B"><w:p><w:r><w:t>참조만</w:t></w:r></w:p></w:comment>"#,
            r#"<w:comment w:id="7" w:author="C"><w:p><w:r><w:t>고아</w:t></w:r></w:p></w:comment>"#,
        )
    );
    let xml = document(inner);
    let doc = open_bytes(synth(&[
        (DOC, Some(xml.as_bytes())),
        ("word/comments.xml", Some(comments.as_bytes())),
    ]));
    let got: Vec<_> = doc
        .comments()
        .iter()
        .map(|c| (c.id.as_str(), c.text.as_str(), c.anchor_path.as_deref()))
        .collect();
    assert_eq!(
        got,
        [
            ("5", "첫 줄\n둘째 & 줄", Some("/body/p[1]")),
            ("6", "참조만", Some("/body/p[2]")),
            ("7", "고아", None),
        ]
    );
    assert_eq!(para(&doc, "/body/p[2]").comment_ids, ["5", "6"]);
    assert_eq!(doc.outline().comment_count, 3);
}

// ---- 9. .docm + custom main part ----

#[test]
fn docm_keeps_vba_project_and_relationships_raw() {
    let rels = part(&fs::read(fixture("contract_kr.docx")).unwrap(), "word/_rels/document.xml.rels").replacen(
        "</Relationships>",
        r#"<Relationship Id="rIdVba" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>"#,
        1,
    );
    let types = part(
        &fs::read(fixture("contract_kr.docx")).unwrap(),
        "[Content_Types].xml",
    )
    .replacen("document.main+xml", "document.macroEnabled.main+xml", 1)
    .replacen(
        "</Types>",
        r#"<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>"#,
        1,
    );
    let vba: &[u8] = b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1 fake VBA storage \x00\x01\x02";
    let docm = synth(&[
        ("word/_rels/document.xml.rels", Some(rels.as_bytes())),
        ("[Content_Types].xml", Some(types.as_bytes())),
        ("word/vbaProject.bin", Some(vba)),
    ]);
    let dir = scratch("docm");
    let (src, dst) = (dir.join("contract.docm"), dir.join("filled.docm"));
    fs::write(&src, &docm).unwrap();

    let doc = DocxDocument::open(&src).unwrap();
    let outcome = doc
        .fill_save(&dst, &vars(&[("회사명", "매크로㈜")]))
        .unwrap();
    assert_eq!(outcome.replacements, [change("{{회사명}}", "/body/p[1]")]);
    let filled = fs::read(&dst).unwrap();
    let copied = assert_raw_copied(&docm, &filled, &[DOC]);
    for name in [
        "word/vbaProject.bin",
        "word/_rels/document.xml.rels",
        "[Content_Types].xml",
    ] {
        assert!(copied.iter().any(|n| n == name), "{name}");
    }
    let package = OpcPackage::open(&dst).unwrap();
    assert_eq!(package.read_part("word/vbaProject.bin").unwrap(), vba);
    assert_eq!(
        para(&open_bytes(filled), "/body/p[1]").text,
        "본 계약은 매크로㈜과(와) 체결합니다."
    );
}

#[test]
fn main_part_and_its_parts_are_resolved_through_relationships() {
    let source = fs::read(fixture("contract_kr.docx")).unwrap();
    let main = part(&source, DOC);
    let office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let package_rels = format!(
        r#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rExt" Type="{office}/officeDocument" Target="https://example.com/doc.xml" TargetMode="External"/><Relationship Id="rMain" Type="{office}/officeDocument" Target="custom/main-doc.xml"/></Relationships>"#
    );
    let main_rels = |comments_target: &str| {
        format!(
            r#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="{office}/styles" Target="/word/styles.xml"/><Relationship Id="r2" Type="{office}/comments" Target="https://example.com/c.xml" TargetMode="external"/><Relationship Id="r3" Type="{office}/comments" Target="{comments_target}"/></Relationships>"#
        )
    };
    let build = |rels: Option<String>| {
        let mut parts: Vec<(&str, Option<Vec<u8>>)> = vec![
            (DOC, None),
            ("custom/main-doc.xml", Some(main.clone().into_bytes())),
            ("_rels/.rels", Some(package_rels.clone().into_bytes())),
        ];
        parts.extend(rels.map(|r| ("custom/_rels/main-doc.xml.rels", Some(r.into_bytes()))));
        let parts: Vec<_> = parts.iter().map(|(n, b)| (*n, b.as_deref())).collect();
        synth(&parts)
    };

    let bytes = build(Some(main_rels("../word/comments.xml")));
    let doc = open_bytes(bytes.clone());
    assert_eq!(doc.main_part(), "custom/main-doc.xml");
    let o = doc.outline();
    assert_eq!(
        (o.paragraph_count, o.revision_count, o.comment_count),
        (6, 3, 1)
    );
    assert_eq!(doc.comments()[0].anchor_path.as_deref(), Some("/body/p[2]"));
    let (filled, _) = doc.fill_bytes(&vars(&[("대표자", "홍길동")])).unwrap();
    assert_raw_copied(&bytes, &filled, &["custom/main-doc.xml"]);
    assert!(part(&filled, "custom/main-doc.xml").contains("<w:t>홍길동</w:t>"));

    // no relationships part for the main part: no comments, still readable
    assert_eq!(open_bytes(build(None)).outline().comment_count, 0);

    // relationship present but its target part missing
    let missing =
        DocxDocument::from_bytes(build(Some(main_rels("comments.xml"))), OpcConfig::default());
    let err = missing.err().unwrap();
    assert!(
        matches!(&err, DocxError::Opc(OpcError::PartNotFound(p)) if p == "custom/comments.xml"),
        "{err:?}"
    );

    // the officeDocument target must be a WordprocessingML <w:document>
    let styles_root = r#"<?xml version="1.0"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>"#;
    let not_doc = synth(&[(DOC, Some(styles_root.as_bytes()))]);
    let err = DocxDocument::from_bytes(not_doc, OpcConfig::default())
        .err()
        .unwrap();
    assert!(
        matches!(&err, DocxError::Xml { part, .. } if part == DOC),
        "{err:?}"
    );
}

// ---- 10. English fixture + same-file refusal ----

fn english_docx() -> Vec<u8> {
    let inner = concat!(
        r#"<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Master Services Agreement</w:t></w:r></w:p>"#,
        r#"<w:p><w:r><w:t xml:space="preserve">This Agreement is made between </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>{{Client</w:t></w:r>"#,
        r#"<w:r><w:rPr><w:b/></w:rPr><w:t>Name}}</w:t></w:r><w:r><w:t xml:space="preserve"> and {{Vendor}}, effective {{Date}}.</w:t></w:r></w:p>"#,
    );
    synth(&[(DOC, Some(document(inner).as_bytes()))])
}

/// `path` relative to the current directory (`..` steps where needed).
fn relative_to_cwd(path: &Path) -> PathBuf {
    let cwd = std::env::current_dir().unwrap();
    let common = cwd
        .components()
        .zip(path.components())
        .take_while(|(a, b)| a == b)
        .count();
    let ups = cwd.components().skip(common).map(|_| Component::ParentDir);
    ups.chain(path.components().skip(common)).collect()
}

#[test]
fn english_contract_fills_and_same_file_output_is_refused() {
    let dir = scratch("english_same_file");
    let src = dir.join("template.docx");
    fs::write(&src, english_docx()).unwrap();
    fs::create_dir_all(dir.join("sub")).unwrap();
    let doc = DocxDocument::open(&src).unwrap();
    let heading = &doc.outline().headings[0];
    assert_eq!(
        (heading.level, heading.text.as_str()),
        (1, "Master Services Agreement")
    );

    let v = vars(&[
        ("ClientName", "Acme Corp"),
        ("Vendor", "BiteFoundry Inc."),
        ("Date", "2026-12-06"),
        ("Unused", "-"),
    ]);
    let before = fs::read(&src).unwrap();
    let mut same = vec![
        src.clone(),
        dir.join("sub").join("..").join("template.docx"),
        relative_to_cwd(&src),
    ];
    if cfg!(windows) {
        same.push(dir.join("TEMPLATE.DOCX"));
    }
    for dst in same {
        let err = doc.fill_save(&dst, &v).unwrap_err();
        assert!(
            matches!(&err, DocxError::SameSourceAndOutput(p) if *p == dst),
            "{dst:?}: {err:?}"
        );
    }
    assert_eq!(fs::read(&src).unwrap(), before, "template untouched");
    assert_eq!(
        fs::read_dir(&dir).unwrap().count(),
        2,
        "only template.docx and sub/"
    );

    let dst = dir.join("filled.docx");
    let outcome = doc.fill_save(&dst, &v).unwrap();
    let tokens: Vec<_> = outcome
        .replacements
        .iter()
        .map(|c| c.token.as_str())
        .collect();
    assert_eq!(tokens, ["{{ClientName}}", "{{Vendor}}", "{{Date}}"]);
    assert_eq!(outcome.unmatched_keys, ["Unused"]);
    let out = DocxDocument::open(&dst).unwrap();
    assert_eq!(
        para(&out, "/body/p[2]").text,
        "This Agreement is made between Acme Corp and BiteFoundry Inc., effective 2026-12-06."
    );
    assert!(matches!(&para(&out, "/body/p[2]").segments[1],
        InlineSegment::Text { text, bold: true, .. } if text == "Acme Corp"));

    // from_bytes has no source path: writing next to anything is allowed
    let detached = open_bytes(english_docx());
    detached.fill_save(dir.join("detached.docx"), &v).unwrap();
}
