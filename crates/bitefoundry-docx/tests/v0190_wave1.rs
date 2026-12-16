//! Wave 1: bounded diff and exports, overflow-safe ids, and edits that keep what they left alone.

use bitefoundry_docx::*;
use bitefoundry_opc::{OpcConfig, OpcPackage, PackagePatch};

const DOC: &str = "word/document.xml";
const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const NS: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const CT: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml";

fn opts() -> EditOptions {
    EditOptions {
        timestamp_utc: Some("2026-03-05T09:10:11Z".into()),
        ..Default::default()
    }
}

fn open(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

/// A document whose main part is `bom` then `body`; each `(kind, xml)` of `extra` is the part
/// `word/{kind}.xml`, related from the main part as `rId{index}`.
fn doc(bom: &str, body: &str, extra: &[(&str, String)]) -> DocxDocument {
    let mut types = format!(
        r#"{HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="{CT}.document.main+xml"/>"#
    );
    let mut rels = String::new();
    for (n, (kind, _)) in extra.iter().enumerate() {
        types +=
            &format!(r#"<Override PartName="/word/{kind}.xml" ContentType="{CT}.{kind}+xml"/>"#);
        rels += &format!(r#"<Relationship Id="rId{n}" Type="{REL}/{kind}" Target="{kind}.xml"/>"#);
    }
    types += "</Types>";
    let ns = "http://schemas.openxmlformats.org/package/2006/relationships";
    let root = format!(
        r#"{HEAD}<Relationships xmlns="{ns}"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>"#
    );
    let rels = format!(r#"{HEAD}<Relationships xmlns="{ns}">{rels}</Relationships>"#);
    let main = format!("{bom}{HEAD}<w:document {NS}><w:body>{body}</w:body></w:document>");
    let names: Vec<String> = extra.iter().map(|(k, _)| format!("word/{k}.xml")).collect();
    let mut parts: Vec<(&str, &[u8])> = vec![
        ("[Content_Types].xml", types.as_bytes()),
        ("_rels/.rels", root.as_bytes()),
        ("word/_rels/document.xml.rels", rels.as_bytes()),
        (DOC, main.as_bytes()),
    ];
    parts.extend(
        names
            .iter()
            .zip(extra)
            .map(|(n, (_, x))| (n.as_str(), x.as_bytes())),
    );
    let package = OpcPackage::create(&parts).unwrap();
    open(
        package
            .save_patched_to_bytes(&PackagePatch::default())
            .unwrap(),
    )
}

fn bookmark(path: &str, name: &str) -> DocEdit {
    DocEdit::AddBookmark {
        name: name.into(),
        start_path: path.into(),
        start_char: Some(0),
        end_path: None,
        end_char: Some(2),
    }
}

fn marked(id: u64, name: &str, text: &str) -> String {
    format!(
        r#"<w:p><w:bookmarkStart w:id="{id}" w:name="{name}"/><w:r><w:t>{text}</w:t></w:r><w:bookmarkEnd w:id="{id}"/></w:p>"#
    )
}

fn row(trpr: &str, cells: &str) -> String {
    format!("<w:tr>{trpr}{cells}</w:tr>")
}

fn cell(text: &str) -> String {
    format!("<w:tc><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:tc>")
}

#[test]
fn exports_write_at_most_max_table_cols_columns_and_saturate_widths() {
    let wide: String = (0..1500).map(|i| cell(&format!("c{i}"))).collect();
    let span = r#"<w:tc><w:tcPr><w:gridSpan w:val="65535"/></w:tcPr><w:p/></w:tc>"#;
    let before = r#"<w:trPr><w:gridBefore w:val="2000"/></w:trPr>"#;
    let max = u32::MAX;
    let grid: String = (0..1100)
        .map(|_| format!(r#"<w:gridCol w:w="{max}"/>"#))
        .collect();
    let border = format!(r#"<w:tblBorders><w:top w:val="single" w:sz="{max}"/></w:tblBorders>"#);
    let body = format!(
        r#"<w:tbl><w:tblPr>{border}</w:tblPr><w:tblGrid>{grid}</w:tblGrid>{}{}{}</w:tbl><w:p/><w:sectPr><w:pgMar w:left="{max}" w:right="{max}"/></w:sectPr>"#,
        row("", &wide),
        row(before, &cell("late")),
        row("", span),
    );
    let doc = doc("", &body, &[]);
    let md = doc.to_clean_markdown(&CleanMarkdownOptions::default());
    let pipes = md.lines().map(|l| l.matches('|').count()).max();
    assert_eq!(pipes, Some(MAX_TABLE_COLS + 1));
    assert!(md.contains("c1023") && !md.contains("c1024") && !md.contains("late"));
    let rtf = doc.to_rtf().unwrap();
    let cellx = rtf.matches("\\cellx").count();
    assert_eq!(cellx, rtf.matches("\\cell").count() - cellx);
    assert_eq!(cellx, MAX_TABLE_COLS + 1);
    assert!(rtf.contains(&format!("\\cellx{max}")) && rtf.contains("\\brdrw2147483647"));
}

#[test]
fn rtf_leaves_out_deleted_rows_and_tables_of_deleted_rows_only() {
    let del = r#"<w:trPr><w:del w:id="1" w:author="a" w:date="2026-01-01T00:00:00Z"/></w:trPr>"#;
    let body = format!(
        "<w:tbl>{}{}</w:tbl><w:p/><w:tbl>{}</w:tbl><w:p/>",
        row(del, &cell("gone")),
        row("", &cell("kept")),
        row(del, &cell("lost"))
    );
    let rtf = doc("", &body, &[]).to_rtf().unwrap();
    assert!(rtf.contains("kept") && !rtf.contains("gone") && !rtf.contains("lost"));
    assert_eq!(rtf.matches("\\trowd").count(), 1);
}

#[test]
fn an_edit_keeps_a_main_part_bom_only_when_there_was_one() {
    for bom in ["\u{feff}", ""] {
        let doc = doc(bom, &marked(1, "a", "text"), &[]);
        let (edited, _) = doc
            .apply_edits_in_memory(&[bookmark("/body/p[1]", "b")], &opts())
            .unwrap();
        let xml = edited.read_part_bytes(DOC).unwrap();
        assert_eq!(xml.starts_with("\u{feff}".as_bytes()), !bom.is_empty());
        assert_eq!(edited.bookmarks().len(), 2);
    }
}

#[test]
fn an_edit_needing_a_w_id_past_u64_max_is_refused_and_others_still_apply() {
    let doc = doc("", &marked(u64::MAX, "last", "text"), &[]);
    let err = doc.apply_edits_in_memory(&[bookmark("/body/p[1]", "next")], &opts());
    assert!(matches!(err, Err(DocxError::InvalidEdit(_))));
    let delete = DocEdit::DeleteBookmark {
        name: "last".into(),
    };
    let (edited, _) = doc.apply_edits_in_memory(&[delete], &opts()).unwrap();
    assert!(edited.bookmarks().is_empty());
}

#[test]
fn a_header_only_edit_reads_back_the_header_and_keeps_the_rest() {
    let sect = r#"<w:sectPr><w:headerReference w:type="default" r:id="rId0"/></w:sectPr>"#;
    let notes = format!(
        r#"<w:footnotes {NS}><w:footnote w:id="7">{}</w:footnote></w:footnotes>"#,
        marked(3, "fn", "note")
    );
    let header = format!("<w:hdr {NS}><w:p><w:r><w:t>old</w:t></w:r></w:p></w:hdr>");
    let body = format!("{}{sect}", marked(1, "main", "body"));
    let doc = doc("", &body, &[("header", header), ("footnotes", notes)]);
    let field = DocEdit::InsertField {
        path: "/hdr/p[1]".into(),
        at_char: None,
        instruction: " PAGE ".into(),
        cached_result: Some("1".into()),
    };
    let edits = [DocEdit::EditHeaderFooter {
        section_index: None,
        kind: HeaderFooterKind::Header,
        slot: HeaderFooterSlot::Default,
        edits: vec![bookmark("/hdr/p[1]", "hb"), field],
    }];
    let (fast, _, hf_only) = doc.apply_edits_in_memory_detail(&edits, &opts()).unwrap();
    assert!(hf_only);
    let full = open(doc.apply_edits_bytes(&edits, &opts()).unwrap().0);
    assert_ne!(fast.sections(), doc.sections());
    assert_eq!(fast.sections(), full.sections());
    assert_eq!(fast.fields(), full.fields());
    assert_eq!(fast.bookmarks(), full.bookmarks());
    let names: Vec<&str> = fast.bookmarks().iter().map(|b| b.name.as_str()).collect();
    assert_eq!(names, ["main", "hb", "fn"]);
    assert_eq!(fast.blocks(), doc.blocks());

    let body_edit = [bookmark("/body/p[1]", "b2")];
    assert!(
        !doc.apply_edits_in_memory_detail(&body_edit, &opts())
            .unwrap()
            .2
    );
    let (same, _, hf_only) = doc.apply_edits_in_memory_detail(&[], &opts()).unwrap();
    assert!(!hf_only && !same.has_overlay() && same.bookmarks() == doc.bookmarks());
}

#[test]
fn prepare_saved_edits_gives_the_saved_document_and_writes_nothing() {
    let dst = std::path::Path::new(env!("CARGO_TARGET_TMPDIR")).join("v0190-prepared.docx");
    let _ = std::fs::remove_file(&dst);
    let protect = r#"<w:documentProtection w:edit="readOnly" w:enforcement="1"/>"#;
    let settings = format!("<w:settings {NS}>{protect}</w:settings>");
    let base = doc("", &marked(1, "a", "text"), &[("settings", settings)]);
    let force = EditOptions {
        force_unprotect: true,
        ..opts()
    };
    let (edited, _) = base
        .apply_edits_in_memory(&[bookmark("/body/p[1]", "b")], &force)
        .unwrap();
    assert!(edited.has_overlay());

    let (saved, bytes, _, empty) = edited.prepare_saved_edits(&dst, &[], &opts()).unwrap();
    assert!(empty && !saved.has_overlay() && !dst.exists());
    assert_eq!(saved.bookmarks(), edited.bookmarks());
    assert_eq!(open(bytes.to_vec()).bookmarks(), edited.bookmarks());

    let (saved, bytes, _, empty) = base.prepare_saved_edits(&dst, &[], &force).unwrap();
    assert!(!empty && !saved.has_overlay() && !dst.exists());
    assert!(saved.protection().is_none() && base.protection().is_some());
    std::fs::write(&dst, &*bytes).unwrap();
    assert!(DocxDocument::open(&dst).unwrap().protection().is_none());
    // the prepared document has `dst` as its source
    assert!(matches!(
        saved.export_rtf_save(&dst),
        Err(DocxError::SameSourceAndOutput(_))
    ));
}

#[test]
fn all_table_formats_match_table_format_nested_tables_included() {
    let tcw = r#"<w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>"#;
    let table = |props: &str, inner: &str| {
        format!(
            r#"<w:tbl><w:tblPr>{props}</w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="400"/></w:trPr><w:tc>{tcw}{inner}<w:p/></w:tc>{}</w:tr></w:tbl>"#,
            cell("b")
        )
    };
    let nested = table(r#"<w:jc w:val="center"/>"#, "");
    let outer = table(r#"<w:tblInd w:w="100" w:type="dxa"/>"#, &nested);
    let doc = doc("", &format!("{outer}<w:p/>{}<w:p/>", table("", "")), &[]);
    let all = doc.all_table_formats().unwrap();
    assert_eq!(all.len(), 3, "{:?}", all.keys());
    for (path, format) in &all {
        assert_eq!(format, &doc.table_format(path).unwrap(), "{path}");
    }
    // the nested table's alignment stays out of the table that holds it
    let outer = &all["/body/tbl[1]"];
    assert!(outer.indent_dxa == Some(100) && outer.align.is_none());
    assert!(all.values().any(|t| t.align.is_some()));
    let empty = DocxDocument::create_blank().unwrap();
    assert!(empty.all_table_formats().unwrap().is_empty());
}
