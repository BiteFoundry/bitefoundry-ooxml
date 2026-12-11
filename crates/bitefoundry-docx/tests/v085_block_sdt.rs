//! v0.8.5 block content controls: a block-level <w:sdt> of the body or of a cell is transparent
//! to paragraph and table paths, section breaks inside one are seen, paragraph edits respect
//! what the control forbids, and a control never loses its last block.

use bitefoundry_docx::{
    BodyBlock, DocEdit, DocTarget, DocxDocument, DocxError, EditOptions, GetContent, SdtValue,
    StyledRunInput,
};
use bitefoundry_opc::{OpcConfig, OpcPackage, PackagePatch};

const DOC: &str = "word/document.xml";
const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const W: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
const PORTRAIT: &str = r#"<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>"#;
const LANDSCAPE: &str =
    r#"<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/></w:sectPr>"#;

fn open(body: &str) -> DocxDocument {
    let types = format!(
        r#"{HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#
    );
    let root = format!(
        r#"{HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#
    );
    let main = format!("{HEAD}<w:document {W}><w:body>{body}</w:body></w:document>");
    let parts: Vec<(&str, &[u8])> = vec![
        ("[Content_Types].xml", types.as_bytes()),
        ("_rels/.rels", root.as_bytes()),
        (DOC, main.as_bytes()),
    ];
    let package = OpcPackage::create(&parts).unwrap();
    let bytes = package
        .save_patched_to_bytes(&PackagePatch::default())
        .unwrap();
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

fn reopen(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

fn main_xml(doc: &DocxDocument) -> String {
    String::from_utf8(doc.read_part_bytes(DOC).unwrap()).unwrap()
}

fn apply(doc: &DocxDocument, edits: &[DocEdit]) -> Result<DocxDocument, DocxError> {
    let (bytes, _) = doc.apply_edits_bytes(edits, &EditOptions::default())?;
    Ok(reopen(bytes))
}

fn p(text: &str) -> String {
    format!("<w:p><w:r><w:t>{text}</w:t></w:r></w:p>")
}

/// A block control with the <w:sdtPr> children pr around content.
fn sdt(pr: &str, content: &str) -> String {
    format!("<w:sdt><w:sdtPr>{pr}</w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>")
}

fn run(text: &str) -> Vec<StyledRunInput> {
    vec![StyledRunInput {
        text: text.to_string(),
        ..StyledRunInput::default()
    }]
}

fn set(path: &str, text: &str) -> DocEdit {
    DocEdit::SetParagraph {
        path: path.to_string(),
        runs: run(text),
        align: None,
        spacing: None,
        indent: None,
        page_break_before: None,
        edit_hyperlinks: false,
        preserve_base_style: true,
    }
}

fn delete(path: &str) -> DocEdit {
    DocEdit::DeleteParagraph {
        path: path.to_string(),
    }
}

fn insert(after: &str, text: &str) -> DocEdit {
    DocEdit::InsertParagraphAfter {
        after_path: Some(after.to_string()),
        runs: run(text),
        heading_level: None,
        align: None,
        style_id: None,
        list: None,
    }
}

fn block_paths(doc: &DocxDocument) -> Vec<String> {
    let path = |b: &BodyBlock| match b {
        BodyBlock::Paragraph(p) => p.path.clone(),
        BodyBlock::Table(t) => t.path.clone(),
    };
    doc.blocks().iter().map(path).collect()
}

fn text(doc: &DocxDocument, path: &str) -> String {
    match doc.get(&DocTarget::parse(path).unwrap()).unwrap() {
        GetContent::Paragraph(p) => p.text,
        other => panic!("{path} is not a paragraph: {other:?}"),
    }
}

fn targets(doc: &DocxDocument) -> Vec<&str> {
    doc.sdts().iter().map(|s| s.target.as_str()).collect()
}

/// A wrapper around a paragraph, a nested wrapper (a paragraph and a table whose cell holds a
/// control of its own) and another paragraph; then an empty <w:sdt/>, a control with an empty
/// <w:sdtContent/> and a plain paragraph.
fn nested() -> DocxDocument {
    let cell = format!("<w:tc>{}{}</w:tc>", sdt("", &p("D")), p("E"));
    let table = format!("<w:tbl><w:tr>{cell}</w:tr></w:tbl>");
    let inner = sdt(r#"<w:tag w:val="inner"/>"#, &format!("{}{table}", p("C")));
    let outer = sdt(
        r#"<w:tag w:val="outer"/>"#,
        &format!("{}{inner}{}", p("B"), p("F")),
    );
    let empty = "<w:sdt/><w:sdt><w:sdtPr/><w:sdtContent/></w:sdt>";
    open(&format!("{}{outer}{empty}{}{PORTRAIT}", p("A"), p("G")))
}

#[test]
fn nested_block_controls_cells_and_tables_inside_them_are_addressed_through() {
    let doc = nested();
    assert_eq!(
        block_paths(&doc),
        [
            "/body/p[1]",
            "/body/p[2]",
            "/body/p[3]",
            "/body/tbl[1]",
            "/body/p[4]",
            "/body/p[5]"
        ]
    );
    assert_eq!(doc.outline().body_paragraph_count, 5);
    assert_eq!(doc.outline().table_count, 1);
    for (n, want) in ["A", "B", "C", "F", "G"].into_iter().enumerate() {
        assert_eq!(text(&doc, &format!("/body/p[{}]", n + 1)), want);
    }
    assert_eq!(text(&doc, "/body/tbl[1]/tr[1]/tc[1]/p[1]"), "D");
    assert_eq!(text(&doc, "/body/tbl[1]/tr[1]/tc[1]/p[2]"), "E");
    // control paths are counted apart, as before
    assert_eq!(
        targets(&doc),
        [
            "/body/sdt[1]",
            "/body/sdt[1]/sdt[1]",
            "/body/tbl[1]/tr[1]/tc[1]/sdt[1]",
            "/body/sdt[2]",
            "/body/sdt[3]"
        ]
    );

    let (bytes, outcome) = doc
        .apply_edits_bytes(
            &[
                set("/body/p[3]", "C2"),
                set("/body/tbl[1]/tr[1]/tc[1]/p[1]", "D2"),
                insert("/body/p[2]", "B2"),
                delete("/body/p[5]"),
            ],
            &EditOptions::default(),
        )
        .unwrap();
    assert_eq!(outcome.created_paths, ["/body/p[3]"]);
    let after = reopen(bytes);
    for (n, want) in ["A", "B", "B2", "C2", "G"].into_iter().enumerate() {
        assert_eq!(text(&after, &format!("/body/p[{}]", n + 1)), want);
    }
    assert_eq!(text(&after, "/body/tbl[1]/tr[1]/tc[1]/p[1]"), "D2");
    assert_eq!(targets(&after), targets(&doc));
    // the new paragraph went inside the outer control, right after B; F left it
    let xml = main_xml(&after);
    let (b, b2) = (xml.find(">B<").unwrap(), xml.find(">B2<").unwrap());
    let inner = xml.find(r#"<w:tag w:val="inner"/>"#).unwrap();
    assert!(b < b2 && b2 < inner);
    assert!(xml.contains("</w:tbl></w:sdtContent></w:sdt></w:sdtContent></w:sdt><w:sdt/>"));
}

#[test]
fn controls_around_rows_and_cells_stay_opaque() {
    let row = sdt("", &format!("<w:tr><w:tc>{}</w:tc></w:tr>", p("X")));
    let cell = sdt("", &format!("<w:tc>{}</w:tc>", p("Y")));
    let table = format!(
        "<w:tbl>{row}<w:tr>{cell}<w:tc>{}</w:tc></w:tr></w:tbl>",
        p("Z")
    );
    let doc = open(&format!("{table}{}{PORTRAIT}", p("after")));
    assert_eq!(block_paths(&doc), ["/body/tbl[1]", "/body/p[1]"]);
    // only the row and the cell the table holds directly have paths
    assert_eq!(text(&doc, "/body/tbl[1]/tr[1]/tc[1]/p[1]"), "Z");
    for gone in [
        "/body/tbl[1]/tr[2]/tc[1]/p[1]",
        "/body/tbl[1]/tr[1]/tc[2]/p[1]",
    ] {
        assert!(doc.get(&DocTarget::parse(gone).unwrap()).is_err(), "{gone}");
    }
    assert_eq!(
        targets(&doc),
        ["/body/tbl[1]/sdt[1]", "/body/tbl[1]/tr[1]/sdt[1]"]
    );
}

/// Section 1 ends with a landscape break inside a block control; a tracked old <w:pPr> with a
/// <w:sectPr> of its own is not a break.
fn sectioned() -> String {
    let brk = format!("<w:p><w:pPr>{LANDSCAPE}</w:pPr><w:r><w:t>two</w:t></w:r></w:p>");
    let old = format!(
        r#"<w:p><w:pPr><w:pPrChange w:id="9" w:author="a"><w:pPr>{LANDSCAPE}</w:pPr></w:pPrChange></w:pPr><w:r><w:t>four</w:t></w:r></w:p>"#
    );
    let inline = format!("<w:p>{}</w:p>", sdt(r#"<w:tag w:val="late"/>"#, ""));
    format!(
        "{}{}{inline}{}{PORTRAIT}",
        p("one"),
        sdt(r#"<w:tag w:val="wrap"/>"#, &brk),
        sdt(r#"<w:tag w:val="tail"/>"#, &old),
    )
}

#[test]
fn a_section_break_inside_a_block_control_ends_its_section() {
    let doc = open(&sectioned());
    let sizes = |d: &DocxDocument| -> Vec<(u32, bool)> {
        let size = |s: &bitefoundry_docx::SectionSetup| (s.width_twips, s.landscape);
        d.sections().iter().map(size).collect()
    };
    assert_eq!(sizes(&doc), [(16838, true), (11906, false)]);
    let section = |d: &DocxDocument, tag: &str| {
        let found = d.sdts().iter().find(|s| s.tag.as_deref() == Some(tag));
        found.unwrap().section_index
    };
    assert_eq!(section(&doc, "wrap"), 0);
    assert_eq!(section(&doc, "late"), 1);
    assert_eq!(section(&doc, "tail"), 1);

    // deleting the break paragraph hands its <w:sectPr> to the paragraph before the control
    let after = apply(&doc, &[delete("/body/p[2]")]).unwrap();
    assert_eq!(sizes(&after), sizes(&doc));
    let xml = main_xml(&after);
    assert!(xml.contains(&format!(
        "<w:p><w:pPr>{LANDSCAPE}</w:pPr><w:r><w:t>one</w:t></w:r></w:p><w:sdt>"
    )));
    assert!(xml.contains("<w:sdtContent><w:p/></w:sdtContent>"));
    assert_eq!(section(&after, "wrap"), 1);
}

#[test]
fn paragraph_edits_are_refused_inside_bound_locked_and_placeholder_controls() {
    let bound = r#"<w:dataBinding w:xpath="/root/name" w:storeItemID="{11111111-2222-3333-4444-555555555555}"/><w:text/>"#;
    let guarded = [
        (bound, "bound to custom XML data"),
        (r#"<w:lock w:val="contentLocked"/>"#, "locked"),
        (r#"<w:lock w:val="sdtContentLocked"/>"#, "locked"),
        ("<w:showingPlcHdr/><w:text/>", "placeholder"),
    ];
    let dir = std::env::temp_dir().join(format!("bf_block_sdt_{}", std::process::id()));
    std::fs::create_dir_all(&dir).unwrap();
    let dst = dir.join("out.docx");
    for (pr, why) in guarded {
        // the guarded control sits in a plain wrapper: every control around the paragraph counts
        let inner = sdt(pr, &format!("{}{}", p("held"), p("too")));
        let body = format!("{}{}{}{PORTRAIT}", p("before"), sdt("", &inner), p("after"));
        let doc = open(&body);
        assert_eq!(text(&doc, "/body/p[2]"), "held");
        let edits = [
            set("/body/p[2]", "new"),
            delete("/body/p[2]"),
            insert("/body/p[3]", "new"),
        ];
        for edit in edits {
            let err = doc
                .apply_edits_save(&dst, std::slice::from_ref(&edit), &EditOptions::default())
                .unwrap_err();
            assert!(
                matches!(&err, DocxError::InvalidEdit(m) if m.contains(why) && m.contains("sdt set") && m.contains("/body/sdt[1]/sdt[1]")),
                "{edit:?}: {err}"
            );
            assert!(!dst.exists(), "{edit:?} wrote a file");
        }
        // paragraphs around the control are edited as ever
        let after = apply(&doc, &[set("/body/p[1]", "b"), insert("/body/p[4]", "end")]).unwrap();
        assert_eq!(text(&after, "/body/p[1]"), "b");
        assert_eq!(text(&after, "/body/p[5]"), "end");
        assert_eq!(text(&after, "/body/p[2]"), "held");
    }
    std::fs::remove_dir_all(&dir).unwrap();
}

#[test]
fn deleting_the_only_paragraph_of_a_block_control_leaves_an_empty_one() {
    let wrap = sdt(r#"<w:tag w:val="wrap"/>"#, &p("only"));
    let doc = open(&format!("{}{wrap}{}{PORTRAIT}", p("before"), p("after")));
    let after = apply(&doc, &[delete("/body/p[2]")]).unwrap();
    assert!(main_xml(&after).contains(
        r#"<w:sdt><w:sdtPr><w:tag w:val="wrap"/></w:sdtPr><w:sdtContent><w:p/></w:sdtContent></w:sdt>"#
    ));
    assert_eq!(block_paths(&after).len(), 3);
    assert_eq!(text(&after, "/body/p[2]"), "");
    // the control still takes a value
    let value = DocEdit::SetSdtValue {
        selector: "tag:wrap".to_string(),
        value: SdtValue::Text("again".into()),
    };
    assert_eq!(
        text(&apply(&after, &[value]).unwrap(), "/body/p[2]"),
        "again"
    );

    // with another block left in the control nothing is put in
    let wrap = sdt("", &format!("{}{}", p("first"), p("second")));
    let doc = open(&format!("{wrap}{PORTRAIT}"));
    let after = apply(&doc, &[delete("/body/p[1]")]).unwrap();
    assert!(main_xml(&after).contains(&format!("<w:sdtContent>{}</w:sdtContent>", p("second"))));
}

#[test]
fn plain_wrappers_and_toc_controls_take_paragraph_edits() {
    let toc_pr = r#"<w:docPartObj><w:docPartGallery w:val="Table of Contents"/><w:docPartUnique/></w:docPartObj>"#;
    // a lock on the control itself does not lock what it holds
    for pr in ["", toc_pr, r#"<w:lock w:val="sdtLocked"/>"#] {
        let wrap = sdt(pr, &format!("{}{}", p("first"), p("second")));
        let doc = open(&format!("{}{wrap}{PORTRAIT}", p("title")));
        let edits = [
            set("/body/p[2]", "changed"),
            insert("/body/p[2]", "added"),
            delete("/body/p[4]"),
        ];
        let after = apply(&doc, &edits).unwrap();
        assert_eq!(
            block_paths(&after),
            ["/body/p[1]", "/body/p[2]", "/body/p[3]"]
        );
        assert_eq!(text(&after, "/body/p[2]"), "changed");
        assert_eq!(text(&after, "/body/p[3]"), "added");
        assert!(
            main_xml(&after).contains("added</w:t></w:r></w:p></w:sdtContent></w:sdt><w:sectPr>")
        );
    }
}
