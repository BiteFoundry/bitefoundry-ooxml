//! Milestone 2B: table grid and merge metadata, inline images, table row / column edits and
//! image insertion / deletion. Fixtures are shared with `bitefoundry-opc` and only read.

use bitefoundry_docx::{
    BodyBlock, DocEdit, DocTarget, DocxDocument, DocxError, EditOptions, EditOutcome, GetContent,
    InlineSegment, ParagraphData, TableData, VMerge,
};
use bitefoundry_opc::{OpcConfig, OpcPackage, PackagePatch};
use std::io::{Cursor, Read};
use std::path::{Path, PathBuf};
use zip::ZipArchive;

const DOC: &str = "word/document.xml";
const RELS: &str = "word/_rels/document.xml.rels";
const TYPES: &str = "[Content_Types].xml";
const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const NS: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006""#;
const DML: &str = "http://schemas.openxmlformats.org/drawingml/2006";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG_REL: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const MAIN_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";
const T1: &str = "/body/tbl[1]";

fn fixture() -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).join("../bitefoundry-opc/tests/fixtures/contract_kr.docx")
}

fn contract() -> DocxDocument {
    DocxDocument::open(fixture()).unwrap()
}

fn document(inner: &str) -> String {
    format!("{HEAD}<w:document {NS}><w:body>{inner}<w:sectPr/></w:body></w:document>")
}

/// `contract_kr.docx` with parts replaced.
fn synth(parts: &[(&str, &[u8])]) -> DocxDocument {
    let mut patch = PackagePatch::default();
    for (name, bytes) in parts {
        patch.replace(*name, bytes.to_vec());
    }
    let package = OpcPackage::open(fixture()).unwrap();
    open_bytes(package.save_patched_to_bytes(&patch).unwrap())
}

fn synth_doc(inner: &str) -> DocxDocument {
    synth(&[(DOC, document(inner).as_bytes())])
}

fn open_bytes(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

fn part(package: &[u8], name: &str) -> String {
    String::from_utf8(open_bytes(package.to_vec()).read_part_bytes(name).unwrap()).unwrap()
}

fn para(doc: &DocxDocument, path: &str) -> ParagraphData {
    match doc.get(&DocTarget::parse(path).unwrap()).unwrap() {
        GetContent::Paragraph(p) => p,
        other => panic!("{path}: {other:?}"),
    }
}

fn table(doc: &DocxDocument, path: &str) -> TableData {
    match doc.get(&DocTarget::parse(path).unwrap()).unwrap() {
        GetContent::Table(t) => t,
        other => panic!("{path}: {other:?}"),
    }
}

/// Applies `edits`; returns the new package, its main part, the reopened document and the outcome.
fn apply(doc: &DocxDocument, edits: &[DocEdit]) -> (Vec<u8>, String, DocxDocument, EditOutcome) {
    let (bytes, outcome) = doc
        .apply_edits_bytes(edits, &EditOptions::default())
        .unwrap();
    assert_eq!(outcome.applied, edits.len());
    let xml = part(&bytes, doc.main_part());
    (bytes.clone(), xml, open_bytes(bytes), outcome)
}

fn fail(doc: &DocxDocument, edit: DocEdit) -> DocxError {
    doc.apply_edits_bytes(&[edit], &EditOptions::default())
        .unwrap_err()
}

fn entries(zip_bytes: &[u8]) -> Vec<(String, u32, Vec<u8>)> {
    let mut zip = ZipArchive::new(Cursor::new(zip_bytes)).unwrap();
    let len = zip.len();
    let entry = |i| {
        let mut entry = zip.by_index_raw(i).unwrap();
        let mut raw = Vec::new();
        entry.read_to_end(&mut raw).unwrap();
        (entry.name().unwrap().into_owned(), entry.crc32(), raw)
    };
    (0..len).map(entry).collect()
}

/// Every source entry not named in `changed` is stored byte for byte as before, in place.
fn assert_others_raw_copied(before: &[u8], after: &[u8], changed: &[&str]) {
    let (before, after) = (entries(before), entries(after));
    for (old, new) in before.iter().zip(&after) {
        assert_eq!(old.0, new.0);
        if !changed.contains(&new.0.as_str()) {
            assert_eq!(old, new, "{} was not raw-copied", new.0);
        }
    }
    let fonts = |e: &[(String, u32, Vec<u8>)]| {
        let font = |e: &&(String, u32, Vec<u8>)| e.0.starts_with("word/fonts/");
        e.iter().filter(font).count()
    };
    let added_font_parts = fonts(&after) - fonts(&before);
    assert_eq!(added_font_parts, 0);
}

fn insert_table(after: Option<&str>, rows: usize, cols: usize) -> DocEdit {
    DocEdit::InsertTable {
        after_path: after.map(str::to_string),
        rows,
        cols,
    }
}

fn add_row(table_path: &str, at_row: Option<usize>, cells: &[&str]) -> DocEdit {
    DocEdit::TableAddRow {
        table_path: table_path.to_string(),
        at_row,
        cells: cells.iter().map(|c| c.to_string()).collect(),
    }
}

fn delete_row(table_path: &str, row: usize) -> DocEdit {
    DocEdit::TableDeleteRow {
        table_path: table_path.to_string(),
        row,
    }
}

fn add_col(table_path: &str, at_col: Option<usize>) -> DocEdit {
    DocEdit::TableAddCol {
        table_path: table_path.to_string(),
        at_col,
    }
}

fn delete_col(table_path: &str, col: usize) -> DocEdit {
    DocEdit::TableDeleteCol {
        table_path: table_path.to_string(),
        col,
    }
}

fn image(after: Option<&str>, bytes: &[u8], extension: &str) -> DocEdit {
    DocEdit::InsertImage {
        after_path: after.map(str::to_string),
        image_bytes: bytes.to_vec(),
        extension: extension.to_string(),
        width_emu: None,
        height_emu: None,
        alt_name: None,
    }
}

/// The image segments of a paragraph: `(rel_id, drawing_index, part_path, name, width, height)`.
type Picture = (String, usize, Option<String>, Option<String>, u64, u64);

fn pictures(p: &ParagraphData) -> Vec<Picture> {
    let picture = |s: &InlineSegment| match s {
        InlineSegment::Image {
            rel_id,
            drawing_index,
            part_path,
            name,
            width_emu,
            height_emu,
        } => Some((
            rel_id.clone(),
            *drawing_index,
            part_path.clone(),
            name.clone(),
            *width_emu,
            *height_emu,
        )),
        _ => None,
    };
    p.segments.iter().filter_map(picture).collect()
}

/// An inline picture `<w:drawing>`.
fn drawing(id: u32, rel_id: &str, cx: u64, cy: u64) -> String {
    format!(
        r#"<w:drawing><wp:inline xmlns:wp="{DML}/wordprocessingDrawing"><wp:extent cx="{cx}" cy="{cy}"/><wp:docPr id="{id}" name="Picture {id}" descr="설명 {id}"/><a:graphic xmlns:a="{DML}/main"><a:graphicData uri="{DML}/picture"><pic:pic xmlns:pic="{DML}/picture"><pic:blipFill><a:blip xmlns:r="{REL}" r:embed="{rel_id}"/></pic:blipFill><pic:spPr><a:xfrm><a:ext cx="1" cy="2"/></a:xfrm></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>"#
    )
}

// ---- image files, header only ----

fn png(w: u32, h: u32) -> Vec<u8> {
    let mut out = b"\x89PNG\r\n\x1a\n\0\0\0\x0dIHDR".to_vec();
    out.extend(w.to_be_bytes());
    out.extend(h.to_be_bytes());
    out.extend([8, 6, 0, 0, 0]);
    out
}

/// SOI, an EXIF `APP1`, a fill byte, `DQT`, then the frame header `sof`.
fn jpeg(sof: u8, w: u16, h: u16) -> Vec<u8> {
    let mut out = b"\xFF\xD8\xFF\xE1\x00\x08Exif\0\0\xFF\xFF\xDB\x00\x03\x00".to_vec();
    out.extend([0xFF, sof, 0, 11, 8]);
    out.extend(h.to_be_bytes());
    out.extend(w.to_be_bytes());
    out.extend([1, 1, 0x11, 0]);
    out
}

fn bmp_core(w: u16, h: u16) -> Vec<u8> {
    let mut out = b"BM".to_vec();
    out.extend([0; 12]);
    out.extend(12u32.to_le_bytes());
    out.extend(w.to_le_bytes());
    out.extend(h.to_le_bytes());
    out.extend([1, 0, 24, 0]);
    out
}

fn bmp_info(w: i32, h: i32) -> Vec<u8> {
    let mut out = b"BM".to_vec();
    out.extend([0; 12]);
    out.extend(40u32.to_le_bytes());
    out.extend(w.to_le_bytes());
    out.extend(h.to_le_bytes());
    out.extend([1, 0, 24, 0]);
    out
}

fn webp(chunk: &[u8; 4], payload: &[u8]) -> Vec<u8> {
    let mut out = b"RIFF\0\0\0\0WEBP".to_vec();
    out.extend(chunk);
    out.extend((payload.len() as u32).to_le_bytes());
    out.extend(payload);
    out
}

fn webp_lossy(w: u16, h: u16) -> Vec<u8> {
    let mut payload = b"\x10\x02\x00\x9D\x01\x2A".to_vec();
    payload.extend(w.to_le_bytes());
    payload.extend(h.to_le_bytes());
    webp(b"VP8 ", &payload)
}

fn webp_lossless(w: u32, h: u32) -> Vec<u8> {
    let mut payload = vec![0x2F];
    payload.extend(((w - 1) | ((h - 1) << 14)).to_le_bytes());
    webp(b"VP8L", &payload)
}

fn webp_extended(w: u32, h: u32) -> Vec<u8> {
    let mut payload = vec![0; 4];
    payload.extend(&(w - 1).to_le_bytes()[..3]);
    payload.extend(&(h - 1).to_le_bytes()[..3]);
    webp(b"VP8X", &payload)
}

// ---- 1. reader ----

#[test]
fn reader_reports_grid_columns_spans_and_vertical_merges_of_each_table_separately() {
    let nested = r#"<w:tbl><w:tblGrid><w:gridCol w:w="500"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:gridSpan w:val="3"/><w:vMerge w:val="continue"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>"#;
    let body = format!(
        r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="2000"/><w:gridCol w:w="3000"/><w:tblGridChange w:id="1"><w:tblGrid><w:gridCol w:w="9"/></w:tblGrid></w:tblGridChange></w:tblGrid><w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/><w:vMerge w:val="restart"/></w:tcPr>{nested}<w:p/></w:tc><w:tc><w:p/></w:tc></w:tr><w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/><w:vMerge/></w:tcPr><w:p/></w:tc><w:tc><w:tcPr><w:gridSpan w:val="0"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>"#
    );
    let doc = synth_doc(&body);
    let outer = table(&doc, T1);
    assert_eq!(outer.grid_cols_dxa, [1000, 2000, 3000]);
    let merge = |t: &TableData| -> Vec<Vec<(u16, Option<VMerge>)>> {
        let row = |r: &bitefoundry_docx::TableRowData| {
            r.cells.iter().map(|c| (c.grid_span, c.v_merge)).collect()
        };
        t.rows.iter().map(row).collect()
    };
    assert_eq!(
        merge(&outer),
        [
            [(2, Some(VMerge::Restart)), (1, None)],
            [(2, Some(VMerge::Continue)), (1, None)]
        ]
    );
    let inner = table(&doc, "/body/tbl[1]/tr[1]/tc[1]/tbl[1]");
    assert_eq!(inner.grid_cols_dxa, [500]);
    assert_eq!(merge(&inner), [[(3, Some(VMerge::Continue))]]);
    // the golden contract: a plain table
    let golden = table(&contract(), T1);
    assert_eq!(golden.grid_cols_dxa, [3000, 6000]);
    assert!(golden
        .rows
        .iter()
        .flat_map(|r| &r.cells)
        .all(|c| (c.grid_span, c.v_merge) == (1, None)));
}

#[test]
fn reader_reports_inline_images_by_drawing_index_and_keeps_text_boxes_out_of_the_text() {
    let chart = format!(
        r#"<w:drawing><wp:inline xmlns:wp="{DML}/wordprocessingDrawing"><wp:extent cx="5" cy="6"/><wp:docPr id="1" name="Chart"/><w:txbxContent><w:p><w:r><w:t>inner</w:t></w:r></w:p></w:txbxContent></wp:inline></w:drawing>"#
    );
    let bare = format!(
        r#"<w:drawing><a:graphic xmlns:a="{DML}/main"><wp:docPr xmlns:wp="{DML}/wordprocessingDrawing" id="3" name="이름만" descr=""/><a:blip xmlns:r="{REL}" r:embed="rId8"/><a:ext uri="x"/><a:ext cx="70" cy="80"/></a:graphic></w:drawing>"#
    );
    let body = format!(
        r#"<w:p><w:r><w:t>a</w:t></w:r><w:r>{chart}</w:r><w:r>{}</w:r><w:del w:id="5"><w:r>{}</w:r></w:del><w:r>{bare}<w:drawing/><w:t>b</w:t></w:r></w:p>"#,
        drawing(2, "rId7", 914_400, 457_200),
        drawing(4, "rId7", 1, 1),
    );
    let rels = format!(
        r#"{HEAD}<Relationships xmlns="{PKG_REL}"><Relationship Id="rId7" Type="{REL}/image" Target="media/pic.png"/><Relationship Id="rId8" Type="{REL}/image" Target="https://example.invalid/x.png" TargetMode="External"/></Relationships>"#
    );
    let doc = synth(&[(DOC, document(&body).as_bytes()), (RELS, rels.as_bytes())]);
    let p = para(&doc, "/body/p[1]");
    assert_eq!(p.text, "ab");
    assert_eq!(
        pictures(&p),
        [
            (
                "rId7".to_string(),
                1,
                Some("word/media/pic.png".to_string()),
                Some("설명 2".to_string()),
                914_400,
                457_200
            ),
            // drawing 2 is deleted text; the external target is no part; `<a:ext>` is the size
            (
                "rId8".to_string(),
                3,
                None,
                Some("이름만".to_string()),
                70,
                80
            ),
        ]
    );
    assert!(matches!(p.segments[1], InlineSegment::Image { .. }));
}

// ---- 2. tables ----

#[test]
fn insert_table_at_the_body_start_after_blocks_in_cells_and_before_sect_pr() {
    let blank = DocxDocument::create_blank().unwrap();
    let edits = [
        insert_table(None, 2, 3),
        insert_table(Some(T1), 1, 1),
        insert_table(Some("/body/p[1]"), 1, 2),
        insert_table(Some("/body/tbl[1]/tr[2]/tc[3]/p[1]"), 1, 1),
    ];
    let (_, xml, out, outcome) = apply(&blank, &edits);
    assert_eq!(
        outcome.created_paths,
        [
            T1,
            "/body/tbl[2]",
            "/body/tbl[3]",
            "/body/tbl[1]/tr[2]/tc[3]/tbl[1]"
        ]
    );
    for path in &outcome.created_paths {
        assert!(matches!(
            DocTarget::parse(path).unwrap(),
            DocTarget::Table { .. }
        ));
    }
    let edge =
        |side: &str| format!(r#"<w:{side} w:val="single" w:sz="4" w:space="0" w:color="94A3B8"/>"#);
    let head = format!(
        r#"<w:body><w:tbl><w:tblPr><w:tblW w:w="9026" w:type="dxa"/><w:tblBorders>{}{}{}{}{}{}</w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="3008"/><w:gridCol w:w="3008"/><w:gridCol w:w="3010"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3008" w:type="dxa"/></w:tcPr><w:p/></w:tc>"#,
        edge("top"),
        edge("left"),
        edge("bottom"),
        edge("right"),
        edge("insideH"),
        edge("insideV")
    );
    assert!(xml.contains(&head), "{xml}");
    assert!(xml.contains("</w:tbl><w:p/><w:tbl>"), "p[1] between tables");
    assert!(
        xml.contains("</w:tbl><w:sectPr>"),
        "the last table is before <w:sectPr>"
    );
    assert!(
        xml.contains("</w:tbl><w:p/></w:tc></w:tr></w:tbl><w:tbl>"),
        "a cell still ends with a paragraph"
    );
    assert_eq!(out.outline().table_count, 3);
    assert_eq!(out.outline().body_paragraph_count, 1);
    let first = table(&out, T1);
    assert_eq!(first.grid_cols_dxa, [3008, 3008, 3010]);
    assert_eq!(first.grid_cols_dxa.iter().sum::<u32>(), 9026);
    assert_eq!((first.rows.len(), first.rows[1].cells.len()), (2, 3));
    assert_eq!(table(&out, "/body/tbl[3]").grid_cols_dxa, [4513, 4513]);
    let nested = "/body/tbl[1]/tr[2]/tc[3]";
    match out.get(&DocTarget::parse(nested).unwrap()).unwrap() {
        GetContent::Cell(cell) => assert!(matches!(
            cell.blocks.as_slice(),
            [
                BodyBlock::Paragraph(_),
                BodyBlock::Table(_),
                BodyBlock::Paragraph(_)
            ]
        )),
        other => panic!("{other:?}"),
    }

    // after a paragraph of the golden contract, counted among the tables of the body
    let (_, xml, out, outcome) = apply(&contract(), &[insert_table(Some("/body/p[1]"), 1, 1)]);
    assert_eq!(outcome.created_paths, [T1]);
    assert_eq!(table(&out, "/body/tbl[2]").grid_cols_dxa, [3000, 6000]);
    assert!(xml.contains("체결합니다.</w:t></w:r></w:p><w:tbl><w:tblPr>"));

    for (rows, cols) in [(0, 1), (1, 0)] {
        let err = fail(&blank, insert_table(None, rows, cols));
        assert!(matches!(err, DocxError::InvalidEdit(_)), "{err:?}");
    }
    let err = fail(&blank, insert_table(Some("/body/tbl[4]"), 1, 1));
    assert!(matches!(err, DocxError::TargetNotFound(_)), "{err:?}");
}

#[test]
fn added_row_takes_the_look_of_its_neighbour_but_none_of_its_content() {
    let look = r#"<w:tcW w:w="1500" w:type="dxa"/><w:tcBorders><w:top w:val="double" w:sz="8"/></w:tcBorders><w:shd w:val="clear" w:fill="FFEEDD"/>"#;
    let body = format!(
        r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1500"/><w:gridCol w:w="1500"/></w:tblGrid><w:tr><w:trPr><w:ins w:id="71" w:author="a"/></w:trPr><w:tc><w:tcPr><w:cnfStyle w:val="100000000000"/>{look}<w:vMerge w:val="restart"/><w:tcPrChange w:id="72" w:author="a"><w:tcPr/></w:tcPrChange></w:tcPr><w:p><w:bookmarkStart w:id="73" w:name="bm"/><w:r><w:t>머리글</w:t></w:r><w:bookmarkEnd w:id="73"/><w:r><w:commentReference w:id="30"/></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc><w:tc><w:tcPr><w:tcW w:w="7" w:type="dxa"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>"#
    );
    let doc = synth_doc(&body);
    let edits = [
        add_row(T1, None, &["끝 & <1>", "x"]),
        add_row(T1, Some(2), &["가\t나\n다"]),
        add_row(T1, Some(1), &[]),
    ];
    let (_, xml, out, outcome) = apply(&doc, &edits);
    assert!(outcome.created_paths.is_empty());
    let like_first = format!("<w:tc><w:tcPr>{look}</w:tcPr>");
    let first = format!("<w:tblGrid><w:gridCol w:w=\"1500\"/><w:gridCol w:w=\"1500\"/></w:tblGrid><w:tr>{like_first}<w:p/></w:tc><w:tc><w:p/></w:tc></w:tr><w:tr><w:trPr><w:ins");
    assert!(xml.contains(&first), "before row 1, like row 1: {xml}");
    // the row right below continues a vertical merge in its first cell: so does the new row
    let merged = like_first.replacen("<w:tcBorders>", "<w:vMerge/><w:tcBorders>", 1);
    let second = format!(
        r#"</w:tr><w:tr>{merged}<w:p><w:r><w:t xml:space="preserve">가</w:t><w:tab/><w:t xml:space="preserve">나</w:t><w:br/><w:t xml:space="preserve">다</w:t></w:r></w:p></w:tc><w:tc><w:p/></w:tc></w:tr><w:tr><w:tc><w:tcPr><w:vMerge/>"#
    );
    assert!(xml.contains(&second), "after row 1, like row 1: {xml}");
    let last = r#"</w:tr><w:tr><w:tc><w:p><w:r><w:t xml:space="preserve">끝 &amp; &lt;1&gt;</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="7" w:type="dxa"/></w:tcPr><w:p><w:r><w:t xml:space="preserve">x</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#;
    assert!(xml.contains(last), "appended, like the last row: {xml}");
    for copied_once in [
        "w:id=\"71\"",
        "w:id=\"72\"",
        "w:id=\"73\"",
        "머리글",
        "cnfStyle",
    ] {
        let n = xml.matches(copied_once).count();
        let expected = if copied_once == "w:id=\"73\"" { 2 } else { 1 };
        assert_eq!(n, expected, "{copied_once}");
    }
    assert_eq!(xml.matches("commentReference").count(), 1);
    assert_eq!(xml.matches("<w:vMerge").count(), 3);
    let t = table(&out, T1);
    assert_eq!(t.rows.len(), 5);
    let text = |r: usize, c: usize| para(&out, &format!("{T1}/tr[{r}]/tc[{c}]/p[1]")).text;
    assert_eq!(
        [text(1, 1), text(2, 1), text(3, 1), text(5, 1), text(5, 2)],
        ["", "머리글", "가\t나\n다", "끝 & <1>", "x"]
    );

    for bad in [
        add_row(T1, Some(0), &[]),
        add_row(T1, Some(4), &[]),
        add_row(T1, None, &["1", "2", "3"]),
        add_row(T1, None, &["bell\u{7}"]),
    ] {
        let err = fail(&doc, bad.clone());
        assert!(matches!(err, DocxError::InvalidEdit(_)), "{bad:?}: {err:?}");
    }
    let err = fail(&doc, add_row("/body/tbl[2]", None, &[]));
    assert!(matches!(err, DocxError::TargetNotFound(p) if p == "/body/tbl[2]"));
}

#[test]
fn added_row_keeps_the_grid_offset_and_spans_of_its_neighbour() {
    let body = r#"<w:tbl><w:tr><w:trPr><w:gridBefore w:val="1"/><w:wBefore w:w="100" w:type="dxa"/><w:cantSplit/></w:trPr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>"#;
    let (_, xml, out, _) = apply(&synth_doc(body), &[add_row(T1, None, &["x"])]);
    assert!(xml.contains(r#"</w:tr><w:tr><w:trPr><w:gridBefore w:val="1"/><w:wBefore w:w="100" w:type="dxa"/></w:trPr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r>"#), "{xml}");
    assert_eq!(table(&out, T1).rows[1].cells[0].grid_span, 2);
}

#[test]
fn deleting_a_row_hands_a_vertical_merge_it_started_to_the_next_row() {
    let nested = r#"<w:tbl><w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc></w:tr><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>"#;
    let body = format!(
        r#"<w:tbl><w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>첫행</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p/></w:tc></w:tr><w:tr><w:trPr><w:gridBefore w:val="1"/></w:trPr><w:tc><w:tcPr><w:vMerge/></w:tcPr>{nested}<w:p/></w:tc><w:tc><w:tcPr><w:tcW w:w="5" w:type="dxa"/><w:vMerge w:val="continue"/></w:tcPr><w:p/></w:tc></w:tr><w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/><w:vMerge/></w:tcPr><w:p/></w:tc><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>"#
    );
    let doc = synth_doc(&body);
    let (_, xml, out, _) = apply(&doc, &[delete_row(T1, 1)]);
    // row 2 starts one grid column in: its cells sit in columns 1 and 2, so only the cell in
    // column 2 continued a merge that row 1 started in that very column
    let row = format!(
        r#"<w:tbl><w:tr><w:trPr><w:gridBefore w:val="1"/></w:trPr><w:tc><w:tcPr><w:vMerge/></w:tcPr>{nested}<w:p/></w:tc><w:tc><w:tcPr><w:tcW w:w="5" w:type="dxa"/><w:vMerge w:val="restart"/></w:tcPr><w:p/></w:tc></w:tr><w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/><w:vMerge/></w:tcPr>"#
    );
    assert!(xml.contains(&row), "{xml}");
    assert!(!xml.contains("첫행"));
    let t = table(&out, T1);
    assert_eq!(t.rows.len(), 2);
    assert_eq!(t.rows[0].cells[1].v_merge, Some(VMerge::Restart));
    assert_eq!(t.rows[1].cells[1].v_merge, Some(VMerge::Continue));

    // deleting the middle row leaves the merges around it alone
    let (_, xml, _, _) = apply(&doc, &[delete_row(T1, 2)]);
    assert_eq!(xml.matches(r#"<w:vMerge w:val="restart"/>"#).count(), 2);
    assert_eq!(xml.matches("<w:tr>").count(), 2);
    // both at once: the first deletion decides what "row 1" is for the second
    let (_, xml, out, _) = apply(&doc, &[delete_row(T1, 1), delete_row(T1, 1)]);
    assert_eq!(table(&out, T1).rows.len(), 1);
    assert!(xml.contains(
        r#"<w:tbl><w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/><w:vMerge/></w:tcPr><w:p/></w:tc><w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr>"#
    ), "{xml}");

    for row in [0, 4] {
        let err = fail(&doc, delete_row(T1, row));
        assert!(matches!(err, DocxError::InvalidEdit(_)), "{err:?}");
    }
}

#[test]
fn deleting_the_sole_row_or_column_removes_the_table_and_leaves_a_paragraph() {
    let one = r#"<w:tbl><w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>only</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#;
    let column =
        r#"<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>"#;
    for (inner, edit) in [(one, delete_row(T1, 1)), (column, delete_col(T1, 1))] {
        // alone in the body: an empty paragraph takes its place, before <w:sectPr>
        let (_, xml, out, _) = apply(&synth_doc(inner), std::slice::from_ref(&edit));
        assert!(xml.contains("<w:body><w:p/><w:sectPr/></w:body>"), "{xml}");
        assert_eq!(
            (out.outline().table_count, out.outline().paragraph_count),
            (0, 1)
        );
        // next to a paragraph: nothing is added
        let with_text = format!("{inner}<w:p><w:r><w:t>after</w:t></w:r></w:p>");
        let (_, xml, _, _) = apply(&synth_doc(&with_text), std::slice::from_ref(&edit));
        assert!(xml.contains("<w:body><w:p><w:r><w:t>after</w:t></w:r></w:p><w:sectPr/>"));
        // alone in a cell: the cell keeps a paragraph, the outer table stays
        let outer = format!("<w:tbl><w:tr><w:tc>{inner}</w:tc></w:tr></w:tbl><w:p/>");
        let edit = match edit {
            DocEdit::TableDeleteRow { row, .. } => {
                delete_row("/body/tbl[1]/tr[1]/tc[1]/tbl[1]", row)
            }
            _ => delete_col("/body/tbl[1]/tr[1]/tc[1]/tbl[1]", 1),
        };
        let (_, xml, out, _) = apply(&synth_doc(&outer), &[edit]);
        assert!(
            xml.contains(
                "<w:body><w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl><w:p/><w:sectPr/>"
            ),
            "{xml}"
        );
        assert_eq!(out.outline().table_count, 1);
    }
}

#[test]
fn columns_are_added_and_deleted_in_the_grid_and_in_direct_cells_only() {
    let nested = r#"<w:tbl><w:tblGrid><w:gridCol w:w="11"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="11" w:type="dxa"/><w:gridSpan w:val="2"/><w:vMerge/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>"#;
    let shade = r#"<w:shd w:val="clear" w:fill="ABCDEF"/>"#;
    let body = format!(
        r#"<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>{shade}</w:tcPr><w:p><w:r><w:t>A1</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:cnfStyle w:val="1"/><w:vAlign w:val="top"/></w:tcPr>{nested}<w:p><w:r><w:t>B1</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:tc><w:tcPr/><w:p><w:r><w:t>A2</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>B2</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#
    );
    let doc = synth_doc(&body);
    let w = |n: u32| format!(r#"<w:tcW w:w="{n}" w:type="dxa"/>"#);
    let grid = |cols: &[u32]| {
        let col = |n: &u32| format!(r#"<w:gridCol w:w="{n}"/>"#);
        let cols: String = cols.iter().map(col).collect();
        format!("</w:tblPr><w:tblGrid>{cols}</w:tblGrid><w:tr>")
    };
    let texts = |out: &DocxDocument| -> Vec<Vec<String>> {
        let row = |r: &bitefoundry_docx::TableRowData| {
            let text = |c: &bitefoundry_docx::TableCellData| match c.blocks.last() {
                Some(BodyBlock::Paragraph(p)) => p.text.clone(),
                other => panic!("{other:?}"),
            };
            r.cells.iter().map(text).collect()
        };
        table(out, T1).rows.iter().map(row).collect()
    };

    // appended: the width is shared out again and the new cells look like their left neighbours
    let (_, xml, out, outcome) = apply(&doc, &[add_col(T1, None)]);
    assert!(outcome.created_paths.is_empty());
    assert!(xml.contains(&grid(&[2000, 2000, 2000])), "{xml}");
    let row1 = format!(
        r#"<w:tr><w:tc><w:tcPr>{0}{shade}</w:tcPr><w:p><w:r><w:t>A1</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:cnfStyle w:val="1"/>{0}<w:vAlign w:val="top"/></w:tcPr>{nested}<w:p><w:r><w:t>B1</w:t></w:r></w:p></w:tc><w:tc><w:tcPr>{0}<w:vAlign w:val="top"/></w:tcPr><w:p/></w:tc></w:tr>"#,
        w(2000)
    );
    assert!(xml.contains(&row1), "{xml}");
    let row2 = format!(
        r#"<w:tr><w:tc><w:tcPr>{0}</w:tcPr><w:p><w:r><w:t>A2</w:t></w:r></w:p></w:tc><w:tc><w:tcPr>{0}</w:tcPr><w:p><w:r><w:t>B2</w:t></w:r></w:p></w:tc><w:tc><w:tcPr>{0}</w:tcPr><w:p/></w:tc></w:tr></w:tbl>"#,
        w(2000)
    );
    assert!(xml.contains(&row2), "{xml}");
    assert_eq!(texts(&out), [["A1", "B1", ""], ["A2", "B2", ""]]);
    assert_eq!(table(&out, T1).grid_cols_dxa, [2000, 2000, 2000]);
    assert_eq!(
        table(&out, "/body/tbl[1]/tr[1]/tc[2]/tbl[1]").grid_cols_dxa,
        [11]
    );

    // first and in between; an uneven share leaves the remainder to the last column
    let (_, xml, out, _) = apply(&doc, &[add_col(T1, Some(1)), add_col(T1, Some(3))]);
    assert!(xml.contains(&grid(&[1500, 1500, 1500, 1500])), "{xml}");
    assert_eq!(texts(&out), [["", "A1", "", "B1"], ["", "A2", "", "B2"]]);
    assert!(xml.contains(&format!(
        "<w:tr><w:tc><w:tcPr>{0}{shade}</w:tcPr><w:p/></w:tc><w:tc><w:tcPr>{0}{shade}</w:tcPr><w:p><w:r><w:t>A1</w:t></w:r></w:p></w:tc><w:tc><w:tcPr>{0}{shade}</w:tcPr><w:p/></w:tc>",
        w(1500)
    )), "{xml}");
    let (_, xml, _, _) = apply(
        &doc,
        &[
            add_col(T1, Some(2)),
            add_col(T1, None),
            add_col(T1, None),
            add_col(T1, None),
            add_col(T1, None),
        ],
    );
    assert!(
        xml.contains(&grid(&[857, 857, 857, 857, 857, 857, 858])),
        "{xml}"
    );
    assert_eq!(xml.matches(&w(858)).count(), 2);

    // deleted: the cell goes with its nested table, the rest shares the width
    let (_, xml, out, _) = apply(&doc, &[delete_col(T1, 2)]);
    assert!(xml.contains(&grid(&[6000])), "{xml}");
    assert_eq!(texts(&out), [["A1"], ["A2"]]);
    assert!(!xml.contains(nested));
    assert_eq!(xml.matches(&w(6000)).count(), 2);
    let (_, xml, out, _) = apply(&doc, &[delete_col(T1, 1)]);
    assert_eq!(texts(&out), [["B1"], ["B2"]]);
    assert!(xml.contains(&format!(
        r#"<w:tr><w:tc><w:tcPr><w:cnfStyle w:val="1"/>{}<w:vAlign w:val="top"/></w:tcPr>{nested}"#,
        w(6000)
    )), "{xml}");

    for bad in [
        add_col(T1, Some(0)),
        add_col(T1, Some(4)),
        delete_col(T1, 0),
        delete_col(T1, 3),
    ] {
        let err = fail(&doc, bad.clone());
        assert!(matches!(err, DocxError::InvalidEdit(_)), "{bad:?}: {err:?}");
    }
}

#[test]
fn a_table_without_grid_or_cell_properties_gets_them_with_a_new_column() {
    let body = "<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl><w:p/>";
    let (_, xml, out, _) = apply(&synth_doc(body), &[add_col(T1, Some(1))]);
    let cell = r#"<w:tc><w:tcPr><w:tcW w:w="4513" w:type="dxa"/></w:tcPr><w:p/></w:tc>"#;
    let expected = format!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="4513"/><w:gridCol w:w="4513"/></w:tblGrid><w:tr>{cell}{cell}</w:tr></w:tbl>"#
    );
    assert!(xml.contains(&expected), "{xml}");
    assert_eq!(table(&out, T1).grid_cols_dxa, [4513, 4513]);
}

#[test]
fn column_edits_take_merged_or_ragged_tables_and_refuse_legacy_hmerge() {
    let cell = |tcpr: &str| format!("<w:tc><w:tcPr>{tcpr}</w:tcPr><w:p/></w:tc>");
    let plain = cell("");
    let merged = [
        format!(
            "<w:tr>{}</w:tr><w:tr>{plain}{plain}</w:tr>",
            cell(r#"<w:gridSpan w:val="2"/>"#)
        ),
        format!(
            "<w:tr>{plain}{}</w:tr><w:tr>{plain}{}</w:tr>",
            cell(r#"<w:vMerge w:val="restart"/>"#),
            cell("<w:vMerge/>")
        ),
        format!(r#"<w:tr><w:trPr><w:gridBefore w:val="1"/></w:trPr>{plain}</w:tr>"#),
        format!(
            r#"<w:tr>{plain}</w:tr><w:tr><w:trPr><w:gridAfter w:val="2"/></w:trPr>{plain}</w:tr>"#
        ),
        format!("<w:tr>{plain}{plain}</w:tr><w:tr>{plain}</w:tr>"),
    ];
    for rows in merged {
        let doc = synth_doc(&format!("<w:tbl>{rows}</w:tbl><w:p/>"));
        for edit in [add_col(T1, None), delete_col(T1, 1)] {
            apply(&doc, &[edit]);
        }
    }
    let legacy = format!(
        "<w:tr>{}{}</w:tr>",
        cell(r#"<w:hMerge w:val="restart"/>"#),
        cell("<w:hMerge/>")
    );
    let doc = synth_doc(&format!("<w:tbl>{legacy}</w:tbl>"));
    for edit in [add_col(T1, None), delete_col(T1, 1)] {
        let err = fail(&doc, edit);
        assert!(
            matches!(&err, DocxError::MergedTableUnsupported { path, detail } if path == T1 && detail.contains("hMerge")),
            "{err:?}"
        );
    }
    // a zero offset or a span of one is no merge
    let fine = format!(
        r#"<w:tr><w:trPr><w:gridBefore w:val="0"/><w:gridAfter w:val="0"/></w:trPr>{}</w:tr>"#,
        cell(r#"<w:gridSpan w:val="1"/>"#)
    );
    let (_, _, out, _) = apply(
        &synth_doc(&format!("<w:tbl>{fine}</w:tbl>")),
        &[add_col(T1, None)],
    );
    assert_eq!(table(&out, T1).rows[0].cells.len(), 2);
}

// ---- 3. image formats ----

#[test]
fn every_supported_image_format_is_measured_from_its_header() {
    let blank = DocxDocument::create_blank().unwrap();
    let cases = [
        ("png", png(120, 60), (120, 60), "image/png"),
        (".PNG", png(1, 1), (1, 1), "image/png"),
        (
            "gif",
            b"GIF89a\x05\x00\x05\x00".to_vec(),
            (5, 5),
            "image/gif",
        ),
        ("jpg", jpeg(0xC0, 320, 200), (320, 200), "image/jpeg"),
        ("jpeg", jpeg(0xC2, 33, 44), (33, 44), "image/jpeg"),
        ("JPEG", jpeg(0xCF, 2, 3), (2, 3), "image/jpeg"),
        ("bmp", bmp_core(7, 9), (7, 9), "image/bmp"),
        ("bmp", bmp_info(16, 32), (16, 32), "image/bmp"),
        ("bmp", bmp_info(16, -32), (16, 32), "image/bmp"),
        ("webp", webp_lossy(100, 50), (100, 50), "image/webp"),
        ("webp", webp_lossy(0xC064, 0x8032), (100, 50), "image/webp"),
        ("webp", webp_lossless(300, 150), (300, 150), "image/webp"),
        ("webp", webp_extended(70_000, 2), (70_000, 2), "image/webp"),
    ];
    for (extension, bytes, (w, h), mime) in cases {
        let ext = extension.trim_start_matches('.').to_ascii_lowercase();
        let (package, xml, out, outcome) =
            apply(&blank, &[image(Some("/body/p[1]"), &bytes, extension)]);
        assert_eq!(outcome.created_paths, ["/body/p[2]"], "{extension}");
        let media = format!("word/media/image1.{ext}");
        assert_eq!(out.read_part_bytes(&media).unwrap(), bytes, "{extension}");
        // natural size at 96 dpi, narrowed to 6.25 in when wider
        let natural = (w * 9525, h * 9525);
        let shown = match natural.0 > 5_715_000 {
            true => (5_715_000, (5_715_000 * h / w).max(1)),
            false => natural,
        };
        assert_eq!(
            pictures(&para(&out, "/body/p[2]")),
            [(
                "rId2".to_string(),
                0,
                Some(media.clone()),
                Some("image1".to_string()),
                shown.0,
                shown.1
            )],
            "{extension}"
        );
        assert!(xml.contains(&format!(
            r#"<wp:extent cx="{}" cy="{}"/>"#,
            shown.0, shown.1
        )));
        assert!(xml.contains(&format!(r#"<a:ext cx="{}" cy="{}"/>"#, shown.0, shown.1)));
        assert!(xml.ends_with("</w:drawing></w:r></w:p><w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/></w:sectPr></w:body></w:document>"));
        assert!(part(&package, TYPES).contains(&format!(
            r#"<Default Extension="{ext}" ContentType="{mime}"/>"#
        )));
        assert!(part(&package, RELS).contains(&format!(
            r#"<Relationship Id="rId2" Type="{REL}/image" Target="media/image1.{ext}"/>"#
        )));
    }
}

#[test]
fn image_size_follows_the_request_and_keeps_the_aspect_ratio() {
    let blank = DocxDocument::create_blank().unwrap();
    let sized = |width_emu: Option<u64>, height_emu: Option<u64>| DocEdit::InsertImage {
        after_path: None,
        image_bytes: png(200, 100),
        extension: "png".into(),
        width_emu,
        height_emu,
        alt_name: Some("도면 \"A\" & <B>".into()),
    };
    for (width, height, shown) in [
        (Some(3), Some(999), (3, 999)),
        (Some(1_000_000), None, (1_000_000, 500_000)),
        (None, Some(1_000_000), (2_000_000, 1_000_000)),
        (Some(1), None, (1, 1)),
    ] {
        let (_, xml, out, outcome) = apply(&blank, &[sized(width, height)]);
        assert_eq!(outcome.created_paths, ["/body/p[1]"]);
        let p = pictures(&para(&out, "/body/p[1]"));
        assert_eq!((p[0].4, p[0].5), shown);
        assert_eq!(p[0].3.as_deref(), Some("도면 \"A\" & <B>"));
        assert!(xml.contains(r#"name="도면 &quot;A&quot; &amp; &lt;B&gt;" descr="도면 &quot;A&quot; &amp; &lt;B&gt;"/>"#));
        assert!(xml.contains(r#"<w:body><w:p w14:paraId="00000001"><w:r><w:drawing>"#));
    }
    for (width, height) in [(Some(0), None), (None, Some(0)), (Some(0), Some(5))] {
        let err = fail(&blank, sized(width, height));
        assert!(matches!(err, DocxError::InvalidEdit(_)), "{err:?}");
    }
    let mut bell = sized(None, None);
    if let DocEdit::InsertImage { alt_name, .. } = &mut bell {
        *alt_name = Some("bell\u{7}".into());
    }
    assert!(matches!(fail(&blank, bell), DocxError::InvalidEdit(_)));
}

#[test]
fn truncated_empty_or_mislabelled_images_are_refused() {
    let blank = DocxDocument::create_blank().unwrap();
    let cut = |mut bytes: Vec<u8>, by: usize| {
        bytes.truncate(bytes.len() - by);
        bytes
    };
    let mut no_ihdr = png(5, 5);
    no_ihdr[12..16].copy_from_slice(b"IDAT");
    let mut no_sof = b"\xFF\xD8\xFF\xDA\x00\x02".to_vec();
    no_sof.extend([0; 16]);
    let mut odd_dib = bmp_info(4, 4);
    odd_dib[14] = 16;
    let mut inter_frame = webp_lossy(4, 4);
    inter_frame[20] |= 1;
    let mut no_start_code = webp_lossy(4, 4);
    no_start_code[23] = 0;
    let mut no_signature = webp_lossless(4, 4);
    no_signature[20] = 0;
    let bad: Vec<(&str, Vec<u8>)> = vec![
        ("png", Vec::new()),
        ("png", cut(png(5, 5), 6)),
        ("png", png(0, 5)),
        ("png", png(5, 0)),
        ("png", no_ihdr),
        ("png", jpeg(0xC0, 5, 5)),
        ("jpg", png(5, 5)),
        ("jpeg", cut(jpeg(0xC0, 5, 5), 5)),
        ("jpg", jpeg(0xC0, 0, 5)),
        ("jpg", jpeg(0xC2, 5, 0)),
        ("jpg", jpeg(0xC4, 5, 5)),
        ("jpg", no_sof),
        ("jpg", b"\xFF\xD8\xFF\xE0\x00\x01".to_vec()),
        ("bmp", cut(bmp_core(5, 5), 5)),
        ("bmp", cut(bmp_info(5, 5), 5)),
        ("bmp", bmp_core(0, 5)),
        ("bmp", bmp_info(5, 0)),
        ("bmp", bmp_info(-5, 5)),
        ("bmp", odd_dib),
        ("bmp", webp_lossy(5, 5)),
        ("webp", bmp_info(5, 5)),
        ("webp", cut(webp_lossy(5, 5), 1)),
        ("webp", cut(webp_lossless(5, 5), 1)),
        ("webp", cut(webp_extended(5, 5), 1)),
        ("webp", webp_lossy(0, 5)),
        ("webp", webp_lossy(0x4000, 5)),
        ("webp", inter_frame),
        ("webp", no_start_code),
        ("webp", no_signature),
        ("webp", webp(b"ANIM", &[0; 16])),
        ("gif", b"GIF89a\x05\x00\x05".to_vec()),
        ("gif", png(5, 5)),
        ("", png(5, 5)),
        ("svg", b"<svg/>".to_vec()),
    ];
    for (extension, bytes) in bad {
        let err = fail(&blank, image(None, &bytes, extension));
        assert!(
            matches!(err, DocxError::InvalidImage(_)),
            "{extension} {bytes:?}: {err:?}"
        );
    }
}

// ---- 4. a main part elsewhere, without relationships ----

#[test]
fn image_in_a_custom_main_part_creates_its_relationships_part() {
    let types = format!(
        r#"{HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/_rels/.rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/custom/main-doc.xml" ContentType="{MAIN_TYPE}"/></Types>"#
    );
    let root = format!(
        r#"{HEAD}<Relationships xmlns="{PKG_REL}"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="custom/main-doc.xml"/></Relationships>"#
    );
    // no drawing namespace is declared on the root element
    let main = format!(
        r#"{HEAD}<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>본문</w:t></w:r></w:p><w:sectPr/></w:body></w:document>"#
    );
    let package = OpcPackage::create(&[
        (TYPES, types.as_bytes()),
        ("_rels/.rels", root.as_bytes()),
        ("custom/main-doc.xml", main.as_bytes()),
    ])
    .unwrap();
    let source = package.source_bytes().to_vec();
    let doc = open_bytes(source.clone());
    assert_eq!(doc.main_part(), "custom/main-doc.xml");

    let edits = [
        image(Some("/body/p[1]"), &png(10, 20), "png"),
        image(None, &jpeg(0xC0, 4, 4), "jpg"),
    ];
    let (bytes, xml, out, outcome) = apply(&doc, &edits);
    assert_eq!(outcome.created_paths, ["/body/p[2]", "/body/p[1]"]);
    let names: Vec<String> = entries(&bytes).into_iter().map(|e| e.0).collect();
    assert_eq!(
        names,
        [
            TYPES,
            "_rels/.rels",
            "custom/main-doc.xml",
            "custom/_rels/main-doc.xml.rels",
            "custom/media/image1.jpg",
            "custom/media/image1.png"
        ]
    );
    assert_eq!(
        part(&bytes, "custom/_rels/main-doc.xml.rels"),
        format!(
            r#"{HEAD}<Relationships xmlns="{PKG_REL}"><Relationship Id="rId1" Type="{REL}/image" Target="media/image1.png"/><Relationship Id="rId2" Type="{REL}/image" Target="media/image1.jpg"/></Relationships>"#
        )
    );
    let types = part(&bytes, TYPES);
    for default in [
        r#"<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>"#,
        r#"<Default Extension="png" ContentType="image/png"/>"#,
        r#"<Default Extension="jpg" ContentType="image/jpeg"/>"#,
    ] {
        assert_eq!(types.matches(default).count(), 1, "{default}");
    }
    assert_eq!(
        pictures(&para(&out, "/body/p[1]")),
        [(
            "rId2".to_string(),
            0,
            Some("custom/media/image1.jpg".to_string()),
            Some("image1".to_string()),
            38_100,
            38_100
        )]
    );
    assert_eq!(para(&out, "/body/p[2]").text, "본문");
    assert_eq!(
        pictures(&para(&out, "/body/p[3]")),
        [(
            "rId1".to_string(),
            0,
            Some("custom/media/image1.png".to_string()),
            Some("image1".to_string()),
            95_250,
            190_500
        )]
    );
    assert_eq!(
        out.read_part_bytes("custom/media/image1.png").unwrap(),
        png(10, 20)
    );
    for declared in [
        format!(r#"<wp:inline xmlns:wp="{DML}/wordprocessingDrawing""#),
        format!(r#"<a:graphic xmlns:a="{DML}/main">"#),
        format!(r#"<pic:pic xmlns:pic="{DML}/picture">"#),
        format!(r#"<a:blip xmlns:r="{REL}" r:embed="rId1"/>"#),
    ] {
        assert!(xml.contains(&declared), "{declared}");
    }
    assert_others_raw_copied(&source, &bytes, &[TYPES, "custom/main-doc.xml"]);

    // a main part in the package root
    let root = root.replace("custom/main-doc.xml", "document.xml");
    let types = types.replace("/custom/main-doc.xml", "/document.xml");
    let package = OpcPackage::create(&[
        (TYPES, types.as_bytes()),
        ("_rels/.rels", root.as_bytes()),
        ("document.xml", main.as_bytes()),
        ("media/image1.png", b"taken"),
    ])
    .unwrap();
    let doc = open_bytes(package.source_bytes().to_vec());
    let (bytes, _, out, _) = apply(&doc, &[image(None, &png(1, 1), "png")]);
    assert_eq!(out.read_part_bytes("media/image2.png").unwrap(), png(1, 1));
    assert_eq!(out.read_part_bytes("media/image1.png").unwrap(), b"taken");
    assert!(part(&bytes, "_rels/document.xml.rels").contains(r#"Target="media/image2.png""#));
    let p = pictures(&para(&out, "/body/p[1]"));
    assert_eq!(p[0].2.as_deref(), Some("media/image2.png"));
}

// ---- 5. a default content type that says something else ----

#[test]
fn a_conflicting_default_content_type_is_kept_and_the_image_gets_an_override() {
    let golden = contract();
    let old = String::from_utf8(golden.read_part_bytes(TYPES).unwrap()).unwrap();
    let default = r#"<Default Extension="png" ContentType="application/octet-stream"/>"#;
    let types = old.replace("</Types>", &format!("{default}</Types>"));
    assert_ne!(types, old);
    let doc = synth(&[(TYPES, types.as_bytes())]);
    let edits = [
        image(None, &png(3, 3), "png"),
        image(None, &png(4, 4), "PNG"),
    ];
    let (bytes, _, out, _) = apply(&doc, &edits);
    let new = part(&bytes, TYPES);
    assert_eq!(new.matches(default).count(), 1);
    assert_eq!(new.matches(r#"Extension="png""#).count(), 1);
    for n in [1, 2] {
        let over =
            format!(r#"<Override PartName="/word/media/image{n}.png" ContentType="image/png"/>"#);
        assert_eq!(new.matches(&over).count(), 1, "{new}");
    }
    assert_eq!(new.replace("<Override PartName=\"/word/media/image1.png\" ContentType=\"image/png\"/><Override PartName=\"/word/media/image2.png\" ContentType=\"image/png\"/>", ""), types);
    assert_eq!(
        out.read_part_bytes("word/media/image2.png").unwrap(),
        png(4, 4)
    );
}

// ---- 6. ids, and deleting one drawing of several ----

#[test]
fn doc_pr_ids_and_relationship_ids_never_collide_within_the_part_or_the_batch() {
    let shape = format!(
        r#"<mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:anchor xmlns:wp="{DML}/wordprocessingDrawing"><wp:docPr id="500" name="Shape"/></wp:anchor></w:drawing></mc:Choice></mc:AlternateContent>"#
    );
    let background = format!(
        r#"<w:background><w:drawing><wp:inline xmlns:wp="{DML}/wordprocessingDrawing"><wp:docPr id="700" name="Back"/></wp:inline></w:drawing></w:background>"#
    );
    let body = format!(
        "<w:p><w:r>{}</w:r><w:r>{shape}</w:r></w:p>",
        drawing(12, "rId3", 9, 9)
    );
    let main = document(&body).replace("<w:body>", &format!("{background}<w:body>"));
    let rels = format!(
        r#"{HEAD}<Relationships xmlns="{PKG_REL}"><Relationship Id="rId1" Type="{REL}/styles" Target="styles.xml"/><Relationship Id="rId3" Type="{REL}/image" Target="media/image2.png"/></Relationships>"#
    );
    let doc = synth(&[(DOC, main.as_bytes()), (RELS, rels.as_bytes())]);
    let edits = [
        image(Some("/body/p[1]"), &png(1, 1), "png"),
        image(Some("/body/p[2]"), &png(2, 2), "png"),
        image(None, &bmp_core(3, 3), "bmp"),
    ];
    let (bytes, xml, out, outcome) = apply(&doc, &edits);
    assert_eq!(
        outcome.created_paths,
        ["/body/p[2]", "/body/p[3]", "/body/p[1]"]
    );
    let ids: Vec<&str> = xml
        .split("<wp:docPr id=\"")
        .skip(1)
        .map(|s| &s[..s.find('"').unwrap()])
        .collect();
    assert_eq!(ids, ["700", "703", "12", "500", "701", "702"]);
    let picture = |path: &str| pictures(&para(&out, path)).swap_remove(0);
    let seen = [
        picture("/body/p[1]"),
        picture("/body/p[3]"),
        picture("/body/p[4]"),
    ];
    let rel = |p: &Picture| (p.0.clone(), p.2.clone().unwrap());
    assert_eq!(
        seen.iter().map(rel).collect::<Vec<_>>(),
        [
            ("rId5".to_string(), "word/media/image1.bmp".to_string()),
            ("rId2".to_string(), "word/media/image1.png".to_string()),
            ("rId4".to_string(), "word/media/image2.png".to_string()),
        ]
    );
    assert_eq!(
        out.read_part_bytes("word/media/image2.png").unwrap(),
        png(2, 2)
    );
    assert!(part(&bytes, RELS).starts_with(&rels[..rels.len() - "</Relationships>".len()]));

    // the largest id there is leaves none
    let full = main.replace(r#"id="700""#, r#"id="2147483646""#);
    let err = fail(
        &synth(&[(DOC, full.as_bytes())]),
        image(None, &png(1, 1), "png"),
    );
    assert!(matches!(err, DocxError::InvalidEdit(_)), "{err:?}");
    let nearly = main.replace(r#"id="700""#, r#"id="2147483645""#);
    let doc = synth(&[(DOC, nearly.as_bytes())]);
    let (_, xml, _, _) = apply(&doc, &[image(None, &png(1, 1), "png")]);
    assert!(xml.contains(r#"<wp:docPr id="2147483646" name="image1""#));
    let err = doc
        .apply_edits_bytes(
            &[
                image(None, &png(1, 1), "png"),
                image(None, &png(1, 1), "png"),
            ],
            &EditOptions::default(),
        )
        .unwrap_err();
    assert!(matches!(err, DocxError::InvalidEdit(_)), "{err:?}");
}

#[test]
fn delete_image_removes_one_drawing_and_leaves_shared_media_alone() {
    let shape = "<mc:AlternateContent><mc:Choice Requires=\"wps\"><w:drawing><w:skipped/></w:drawing></mc:Choice></mc:AlternateContent>";
    let (first, second) = (drawing(1, "rId7", 10, 10), drawing(2, "rId7", 20, 20));
    let body = format!(
        "<w:p><w:r><w:t>a</w:t>{first}</w:r><w:r>{shape}</w:r><w:r>{second}<w:t>b</w:t></w:r><w:r><w:drawing/></w:r></w:p>"
    );
    let rels = format!(
        r#"{HEAD}<Relationships xmlns="{PKG_REL}"><Relationship Id="rId7" Type="{REL}/image" Target="fonts/existing.odttf"/></Relationships>"#
    );
    let doc = synth(&[(DOC, document(&body).as_bytes()), (RELS, rels.as_bytes())]);
    let source = doc
        .apply_edits_bytes(&[], &EditOptions::default())
        .unwrap()
        .0;
    let delete = |drawing_index: usize| DocEdit::DeleteImage {
        path: "/body/p[1]".into(),
        drawing_index,
    };
    let before = pictures(&para(&doc, "/body/p[1]"));
    assert_eq!(
        before.iter().map(|p| (p.1, p.4)).collect::<Vec<_>>(),
        [(0, 10), (1, 20)]
    );

    let (bytes, xml, out, _) = apply(&doc, &[delete(1)]);
    assert!(xml.contains(&format!(
        "<w:p><w:r><w:t>a</w:t>{first}</w:r><w:r>{shape}</w:r><w:r><w:t>b</w:t></w:r><w:r><w:drawing/></w:r></w:p>"
    )), "{xml}");
    let after = pictures(&para(&out, "/body/p[1]"));
    assert_eq!(after, before[..1]);
    assert_eq!(para(&out, "/body/p[1]").text, "ab");
    assert_others_raw_copied(&source, &bytes, &[DOC]);
    assert_eq!(part(&bytes, RELS), rels);

    // index 2 is the empty drawing; then nothing is left at index 2
    let (_, xml, out, _) = apply(&doc, &[delete(2), delete(0)]);
    assert!(xml.contains(&format!(
        "<w:p><w:r><w:t>a</w:t></w:r><w:r>{shape}</w:r><w:r>{second}<w:t>b</w:t></w:r><w:r></w:r></w:p>"
    )), "{xml}");
    assert_eq!(pictures(&para(&out, "/body/p[1]"))[0].1, 0);
    for edits in [vec![delete(3)], vec![delete(2), delete(2)]] {
        let err = doc
            .apply_edits_bytes(&edits, &EditOptions::default())
            .unwrap_err();
        assert!(matches!(err, DocxError::InvalidEdit(_)), "{err:?}");
    }
    let err = fail(
        &doc,
        DocEdit::DeleteImage {
            path: "/body/p[2]".into(),
            drawing_index: 0,
        },
    );
    assert!(matches!(err, DocxError::TargetNotFound(_)), "{err:?}");
}

// ---- 7. everything else stays as it was ----

#[test]
fn table_and_image_edits_leave_every_other_entry_byte_identical() {
    let golden = contract();
    let source = golden
        .apply_edits_bytes(&[], &EditOptions::default())
        .unwrap()
        .0;
    let tables = [
        insert_table(Some("/body/p[2]"), 2, 2),
        add_row("/body/tbl[2]", Some(1), &["새 행", "값"]),
        add_col("/body/tbl[2]", Some(2)),
        delete_col("/body/tbl[2]", 1),
        delete_row("/body/tbl[2]", 2),
        delete_row(T1, 1),
        delete_row(T1, 1),
    ];
    let (bytes, _, out, outcome) = apply(&golden, &tables);
    assert_eq!(outcome.created_paths, [T1]);
    assert_eq!(outcome.tracked_revisions_added, 0);
    assert_others_raw_copied(&source, &bytes, &[DOC]);
    assert_eq!(entries(&bytes).len(), entries(&source).len());
    assert_eq!(out.outline().table_count, 1);
    assert_eq!(table(&out, T1).grid_cols_dxa, [4500, 4500]);
    assert_eq!(para(&out, "/body/tbl[1]/tr[1]/tc[2]/p[1]").text, "값");
    assert_eq!(out.revisions(), golden.revisions());
    assert_eq!(out.comments(), golden.comments());

    let edits = [
        image(Some("/body/tbl[1]/tr[1]/tc[1]/p[1]"), &png(8, 8), "png"),
        image(Some("/body/p[3]"), &webp_lossless(8, 8), "webp"),
    ];
    let (bytes, _, out, outcome) = apply(&golden, &edits);
    assert_eq!(
        outcome.created_paths,
        ["/body/tbl[1]/tr[1]/tc[1]/p[2]", "/body/p[4]"]
    );
    assert_others_raw_copied(&source, &bytes, &[DOC, RELS, TYPES]);
    let (old, new) = (entries(&source), entries(&bytes));
    let added: Vec<&str> = new[old.len()..].iter().map(|e| e.0.as_str()).collect();
    assert_eq!(added, ["word/media/image1.png", "word/media/image1.webp"]);
    // the relationships part keeps its BOM, its ids and its order; two ids are new
    let (old_rels, new_rels) = (
        golden.read_part_bytes(RELS).unwrap(),
        out.read_part_bytes(RELS).unwrap(),
    );
    let kept = old_rels.len() - "</Relationships>".len();
    assert_eq!(new_rels[..kept], old_rels[..kept]);
    assert_eq!(
        String::from_utf8(new_rels[kept..].to_vec()).unwrap(),
        format!(
            r#"<Relationship Id="rId1" Type="{REL}/image" Target="media/image1.png"/><Relationship Id="rId2" Type="{REL}/image" Target="media/image1.webp"/></Relationships>"#
        )
    );
    assert_eq!(
        pictures(&para(&out, "/body/tbl[1]/tr[1]/tc[1]/p[2]"))[0]
            .2
            .as_deref(),
        Some("word/media/image1.png")
    );
    assert_eq!(
        out.outline().paragraph_count,
        golden.outline().paragraph_count + 2
    );
}

#[test]
fn resize_image_updates_only_wp_extent_and_pic_ext_and_rejects_zero() {
    let blank = DocxDocument::create_blank().unwrap();
    let (_, _, with_img, _) = apply(&blank, &[image(None, &png(100, 50), "png")]);
    // Insert a large positive EMU (> 20M — no arbitrary cap!) and verify both extents update.
    let big_w = 25_000_000u64;
    let big_h = 12_500_000u64;
    let (_, xml, resized, _) = apply(
        &with_img,
        &[DocEdit::ResizeImage {
            path: "/body/p[1]".into(),
            drawing_index: 0,
            width_emu: big_w,
            height_emu: big_h,
        }],
    );
    assert!(xml.contains(&format!(r#"<wp:extent cx="{big_w}" cy="{big_h}"/>"#)));
    assert!(xml.contains(&format!(r#"<a:ext cx="{big_w}" cy="{big_h}"/>"#)));
    let pics = pictures(&para(&resized, "/body/p[1]"));
    assert_eq!(pics[0].4, big_w);
    assert_eq!(pics[0].5, big_h);

    // Zero EMU is refused.
    let err = with_img
        .apply_edits_bytes(
            &[DocEdit::ResizeImage {
                path: "/body/p[1]".into(),
                drawing_index: 0,
                width_emu: 0,
                height_emu: 9525,
            }],
            &EditOptions::default(),
        )
        .unwrap_err();
    assert!(matches!(err, DocxError::InvalidEdit(_)));
}
