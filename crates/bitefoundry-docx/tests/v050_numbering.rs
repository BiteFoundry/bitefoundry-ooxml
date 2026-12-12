//! v0.5.0 lists: `word/numbering.xml` reading, marker computation and `SetParagraphList`.

use bitefoundry_docx::numbering::format_counter;
use bitefoundry_docx::{
    BodyBlock, DocEdit, DocxDocument, DocxError, EditOptions, ListKind, ListMarker, ListSpec,
};
use bitefoundry_opc::{OpcConfig, OpcPackage, PackagePatch};

const DOC: &str = "word/document.xml";
const NUMBERING: &str = "word/numbering.xml";
const RELS: &str = "word/_rels/document.xml.rels";
const TYPES: &str = "[Content_Types].xml";
const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const NS: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const CT: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml";

/// A package with `body`, plus `word/numbering.xml` and `word/styles.xml` when given.
fn doc(body: &str, numbering: Option<&str>, styles: Option<&str>) -> DocxDocument {
    let (mut types, mut rels) = (String::new(), String::new());
    let mut extra = Vec::new();
    for (kind, inner) in [("numbering", numbering), ("styles", styles)] {
        let Some(inner) = inner else { continue };
        types.push_str(&format!(
            r#"<Override PartName="/word/{kind}.xml" ContentType="{CT}.{kind}+xml"/>"#
        ));
        rels.push_str(&format!(
            r#"<Relationship Id="rId{kind}" Type="{REL}/{kind}" Target="{kind}.xml"/>"#
        ));
        extra.push((
            format!("word/{kind}.xml"),
            format!("{HEAD}<w:{kind} {NS}>{inner}</w:{kind}>"),
        ));
    }
    let types = format!(
        r#"{HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="{CT}.document.main+xml"/>{types}</Types>"#
    );
    let rels_ns = "http://schemas.openxmlformats.org/package/2006/relationships";
    let root = format!(
        r#"{HEAD}<Relationships xmlns="{rels_ns}"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>"#
    );
    let rels = format!(r#"{HEAD}<Relationships xmlns="{rels_ns}">{rels}</Relationships>"#);
    let main = format!("{HEAD}<w:document {NS}><w:body>{body}<w:sectPr/></w:body></w:document>");
    let mut parts: Vec<(&str, &[u8])> = vec![
        (TYPES, types.as_bytes()),
        ("_rels/.rels", root.as_bytes()),
        (RELS, rels.as_bytes()),
        (DOC, main.as_bytes()),
    ];
    parts.extend(extra.iter().map(|(n, x)| (n.as_str(), x.as_bytes())));
    let package = OpcPackage::create(&parts).unwrap();
    let bytes = package
        .save_patched_to_bytes(&PackagePatch::default())
        .unwrap();
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

/// A paragraph in list `num_id` at `ilvl`.
fn item(num_id: i32, ilvl: u8) -> String {
    format!(
        r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="{ilvl}"/><w:numId w:val="{num_id}"/></w:numPr></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#
    )
}

fn lvl(ilvl: u8, start: i32, fmt: &str, text: &str) -> String {
    format!(
        r#"<w:lvl w:ilvl="{ilvl}"><w:start w:val="{start}"/><w:numFmt w:val="{fmt}"/><w:lvlText w:val="{text}"/><w:lvlJc w:val="left"/></w:lvl>"#
    )
}

fn abstract_num(id: i32, inner: &str) -> String {
    format!(r#"<w:abstractNum w:abstractNumId="{id}">{inner}</w:abstractNum>"#)
}

fn num(id: i32, abstract_id: i32, inner: &str) -> String {
    format!(r#"<w:num w:numId="{id}"><w:abstractNumId w:val="{abstract_id}"/>{inner}</w:num>"#)
}

/// Every paragraph's list marker in document order, table cells included.
fn lists(blocks: &[BodyBlock]) -> Vec<Option<ListMarker>> {
    let mut out = Vec::new();
    for block in blocks {
        match block {
            BodyBlock::Paragraph(p) => out.push(p.list.clone()),
            BodyBlock::Table(t) => {
                let cells = t.rows.iter().flat_map(|r| &r.cells);
                cells.for_each(|c| out.extend(lists(&c.blocks)));
            }
        }
    }
    out
}

fn markers(doc: &DocxDocument) -> Vec<String> {
    let text = |l: Option<ListMarker>| l.map_or("-".to_string(), |l| l.marker);
    lists(doc.blocks()).into_iter().map(text).collect()
}

fn set(path: &str, kind: ListKind, level: u8, num_id: Option<i32>) -> DocEdit {
    let list = Some(ListSpec {
        kind,
        level,
        num_id,
        start_override: None,
    });
    let path = path.to_string();
    DocEdit::SetParagraphList { path, list }
}

fn clear(path: &str) -> DocEdit {
    let (path, list) = (path.to_string(), None);
    DocEdit::SetParagraphList { path, list }
}

/// Applies `edits` and reopens the result.
fn apply(doc: &DocxDocument, edits: &[DocEdit]) -> DocxDocument {
    let (bytes, outcome) = doc
        .apply_edits_bytes(edits, &EditOptions::default())
        .unwrap();
    assert_eq!(outcome.applied, edits.len());
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

fn part(doc: &DocxDocument, name: &str) -> String {
    String::from_utf8(doc.read_part_bytes(name).unwrap()).unwrap()
}

// ---- reading ----

#[test]
fn nested_bullets_get_a_symbol_per_level() {
    let levels: String = (0..4).map(|i| lvl(i, 1, "bullet", "\u{f0b7}")).collect();
    let numbering = abstract_num(0, &levels) + &num(1, 0, "");
    let body = [0, 1, 2, 3, 0].map(|i| item(1, i)).concat();
    let doc = doc(&body, Some(&numbering), None);
    assert_eq!(markers(&doc), ["•", "◦", "▪", "•", "•"]);
    let first = lists(doc.blocks())[0].clone().unwrap();
    assert_eq!((first.num_id, first.ilvl, first.ordered), (1, 0, false));
}

#[test]
fn deeper_levels_restart_when_a_shallower_one_advances() {
    let levels = lvl(0, 1, "decimal", "%1.")
        + &lvl(1, 1, "decimal", "%1.%2")
        + &lvl(2, 1, "lowerLetter", "%1.%2.%3)");
    let numbering = abstract_num(0, &levels) + &num(1, 0, "") + &num(2, 0, "");
    let body = [
        item(1, 0),
        item(1, 1),
        item(1, 1),
        item(1, 2),
        item(1, 0),
        item(1, 1),
        "<w:p/>".to_string(),
        // a second instance counts on its own, and starts a skipped parent level at its start
        item(2, 1),
        item(1, 0),
    ]
    .concat();
    let doc = doc(&body, Some(&numbering), None);
    assert_eq!(
        markers(&doc),
        ["1.", "1.1", "1.2", "1.2.a)", "2.", "2.1", "-", "1.1", "3."]
    );
    assert!(lists(doc.blocks())[0].as_ref().unwrap().ordered);
}

#[test]
fn counting_continues_through_table_cells() {
    let numbering = abstract_num(0, &lvl(0, 1, "decimal", "%1.")) + &num(1, 0, "");
    let cell = format!("<w:tc>{}</w:tc>", item(1, 0));
    let body = format!(
        "{}<w:tbl><w:tr>{cell}{cell}</w:tr></w:tbl>{}",
        item(1, 0),
        item(1, 0)
    );
    let doc = doc(&body, Some(&numbering), None);
    assert_eq!(markers(&doc), ["1.", "2.", "3.", "4."]);
}

#[test]
fn level_overrides_change_the_start_and_the_definition() {
    let levels = lvl(0, 1, "decimal", "%1.") + &lvl(1, 1, "decimal", "%1.%2.");
    let start_at_5 = r#"<w:lvlOverride w:ilvl="0"><w:startOverride w:val="5"/></w:lvlOverride>"#;
    let inline = format!(
        r#"<w:lvlOverride w:ilvl="1"><w:startOverride w:val="3"/>{}</w:lvlOverride>"#,
        lvl(1, 9, "upperRoman", "(%2)")
    );
    let numbering = abstract_num(0, &levels) + &num(1, 0, "") + &num(2, 0, start_at_5);
    let numbering = numbering + &num(3, 0, &inline);
    let body = [
        item(1, 0),
        item(2, 0),
        item(2, 0),
        item(2, 1),
        item(3, 0),
        item(3, 1),
        item(3, 1),
    ]
    .concat();
    let doc = doc(&body, Some(&numbering), None);
    assert_eq!(
        markers(&doc),
        ["1.", "5.", "6.", "6.1.", "1.", "(III)", "(IV)"]
    );
}

#[test]
fn num_style_link_borrows_the_levels_of_the_style_link_definition() {
    let real = abstract_num(
        7,
        &(r#"<w:styleLink w:val="Outline"/>"#.to_string() + &lvl(0, 1, "upperLetter", "%1)")),
    );
    let alias = abstract_num(3, r#"<w:numStyleLink w:val="Outline"/>"#);
    let numbering = real + &alias + &num(1, 3, "");
    let doc = doc(&[item(1, 0), item(1, 0)].concat(), Some(&numbering), None);
    assert_eq!(markers(&doc), ["A)", "B)"]);
}

#[test]
fn korean_formats_render_in_markers() {
    let levels = lvl(0, 1, "ganada", "%1.")
        + &lvl(1, 1, "chosung", "%2)")
        + &lvl(2, 10, "koreanCounting", "제%3조")
        + &lvl(3, 1, "decimalEnclosedCircle", "%4");
    let numbering = abstract_num(0, &levels) + &num(1, 0, "");
    let body = [0, 0, 1, 1, 2, 2, 3, 3].map(|i| item(1, i)).concat();
    let doc = doc(&body, Some(&numbering), None);
    assert_eq!(
        markers(&doc),
        ["가.", "나.", "ㄱ)", "ㄴ)", "제십조", "제십일조", "①", "②"]
    );
}

#[test]
fn paragraphs_without_a_usable_definition_have_no_marker() {
    let numbering = abstract_num(0, &lvl(0, 1, "decimal", "%1.")) + &num(1, 0, "");
    let body = [item(9, 0), item(1, 4), item(0, 0), item(1, 0)].concat();
    assert_eq!(
        markers(&doc(&body, Some(&numbering), None)),
        ["-", "-", "-", "1."]
    );
    assert_eq!(markers(&doc(&item(1, 0), None, None)), ["-"]);
}

#[test]
fn format_counter_covers_every_readable_format() {
    let row = |fmt: &str, ns: &[i32]| -> Vec<String> {
        ns.iter().map(|n| format_counter(fmt, *n)).collect()
    };
    assert_eq!(row("decimal", &[1, 2, 10]), ["1", "2", "10"]);
    assert_eq!(
        row("decimalZero", &[1, 9, 10, 100]),
        ["01", "09", "10", "100"]
    );
    assert_eq!(
        row("lowerLetter", &[1, 26, 27, 28, 53]),
        ["a", "z", "aa", "bb", "aaa"]
    );
    assert_eq!(row("upperLetter", &[1, 26, 27]), ["A", "Z", "AA"]);
    assert_eq!(
        row("lowerRoman", &[1, 2, 3, 4, 9, 14, 40, 1994]),
        ["i", "ii", "iii", "iv", "ix", "xiv", "xl", "mcmxciv"]
    );
    assert_eq!(
        row("upperRoman", &[4, 90, 400, 3999]),
        ["IV", "XC", "CD", "MMMCMXCIX"]
    );
    let ganada: Vec<i32> = (1..=14).collect();
    assert_eq!(
        row("ganada", &ganada).concat(),
        "가나다라마바사아자차카타파하"
    );
    assert_eq!(row("ganada", &[15, 16]), ["가가", "나나"]);
    assert_eq!(
        row("chosung", &ganada).concat(),
        "ㄱㄴㄷㄹㅁㅂㅅㅇㅈㅊㅋㅌㅍㅎ"
    );
    assert_eq!(
        row(
            "koreanCounting",
            &[1, 9, 10, 11, 20, 21, 100, 110, 1234, 9999]
        ),
        [
            "일",
            "구",
            "십",
            "십일",
            "이십",
            "이십일",
            "백",
            "백십",
            "천이백삼십사",
            "구천구백구십구"
        ]
    );
    assert_eq!(row("koreanCounting", &[10000]), ["10000"]);
    assert_eq!(
        row("koreanDigital", &[1, 3, 10, 205]),
        ["일", "삼", "일영", "이영오"]
    );
    assert_eq!(
        row("decimalEnclosedCircle", &[1, 20, 21]),
        ["①", "⑳", "(21)"]
    );
    assert_eq!(row("bullet", &[1, 7]), ["•", "•"]);
    // no symbol for the value, or a format this crate does not read: plain digits
    assert_eq!(row("lowerLetter", &[0, -3]), ["0", "-3"]);
    assert_eq!(row("upperRoman", &[0, 4000]), ["0", "4000"]);
    assert_eq!(row("hebrew1", &[4]), ["4"]);
}

// ---- writing ----

#[test]
fn a_blank_document_gets_numbering_xml_for_each_kind() {
    for (kind, marker, fmt) in [
        (ListKind::Bullet, "•", "bullet"),
        (ListKind::Decimal, "1.", "decimal"),
        (ListKind::Ganada, "가.", "ganada"),
    ] {
        let blank = DocxDocument::create_blank().unwrap();
        let after = apply(&blank, &[set("/body/p[1]", kind, 0, None)]);
        assert_eq!(markers(&after), [marker], "{kind:?}");
        let list = lists(after.blocks())[0].clone().unwrap();
        assert_eq!((list.num_id, list.ordered), (1, kind != ListKind::Bullet));
        let main = part(&after, DOC);
        let num_pr = r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr></w:p>"#;
        assert!(main.contains(num_pr), "{main}");
        let numbering = part(&after, NUMBERING);
        assert!(numbering.starts_with(&format!("{HEAD}<w:numbering {NS}>")));
        assert_eq!(numbering.matches("<w:abstractNum ").count(), 1);
        assert_eq!(numbering.matches("<w:lvl ").count(), 9);
        let first = format!(
            r#"<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="{fmt}"/><w:lvlText w:val="{marker}"/>"#,
            marker = if kind == ListKind::Bullet {
                "•"
            } else {
                "%1."
            }
        );
        assert!(numbering.contains(&first), "{numbering}");
        assert!(numbering.contains(
            r#"<w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl>"#
        ));
        assert!(numbering.contains(r#"<w:ind w:left="6480" w:hanging="360"/>"#));
        assert!(numbering
            .ends_with(r#"<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num></w:numbering>"#));
        let rel = format!(r#"Type="{REL}/numbering" Target="numbering.xml""#);
        assert!(part(&after, RELS).contains(&rel));
        let ct = format!(r#"PartName="/word/numbering.xml" ContentType="{CT}.numbering+xml""#);
        assert!(part(&after, TYPES).contains(&ct));
    }
}

#[test]
fn deeper_levels_of_the_built_in_lists_nest() {
    let three = "<w:p/><w:p/><w:p/>";
    let nest = |kind| {
        let edits = [
            set("/body/p[1]", kind, 0, None),
            set("/body/p[2]", kind, 1, Some(1)),
            set("/body/p[3]", kind, 2, Some(1)),
        ];
        markers(&apply(&doc(three, None, None), &edits))
    };
    assert_eq!(nest(ListKind::Bullet), ["•", "◦", "▪"]);
    assert_eq!(nest(ListKind::Decimal), ["1.", "1.1.", "1.1.1."]);
    assert_eq!(nest(ListKind::Ganada), ["가.", "1)", "가."]);
}

#[test]
fn an_existing_num_id_continues_and_a_new_one_restarts() {
    for (kind, first, second) in [
        (ListKind::Decimal, "1.", "2."),
        (ListKind::Ganada, "가.", "나."),
    ] {
        let before = doc("<w:p/><w:p><w:r><w:t>b</w:t></w:r></w:p><w:p/>", None, None);
        let edits = [
            set("/body/p[1]", kind, 0, None),
            set("/body/p[2]", kind, 0, Some(1)),
            set("/body/p[3]", kind, 0, None),
        ];
        let after = apply(&before, &edits);
        assert_eq!(markers(&after), [first, second, first]);
        let ids: Vec<i32> = lists(after.blocks())
            .into_iter()
            .map(|l| l.unwrap().num_id)
            .collect();
        assert_eq!(ids, [1, 1, 2]);
        let numbering = part(&after, NUMBERING);
        assert_eq!(numbering.matches("<w:abstractNum ").count(), 2);
        assert!(numbering.contains(r#"<w:num w:numId="2"><w:abstractNumId w:val="2"/></w:num>"#));
        // continuing in a later batch reads the saved part back
        let later = apply(&after, &[set("/body/p[3]", kind, 0, Some(1))]);
        assert_eq!(
            markers(&later),
            [first, second, &format_counter_at(kind, 3)]
        );
        assert_eq!(part(&later, NUMBERING), numbering);
    }
}

fn format_counter_at(kind: ListKind, n: i32) -> String {
    let fmt = if kind == ListKind::Ganada {
        "ganada"
    } else {
        "decimal"
    };
    format!("{}.", format_counter(fmt, n))
}

#[test]
fn new_definitions_keep_schema_order_in_an_existing_numbering_part() {
    let numbering = abstract_num(0, &lvl(0, 1, "decimal", "%1)"))
        + &abstract_num(5, &lvl(0, 1, "upperLetter", "%1)"))
        + &num(1, 5, "")
        + r#"<w:numIdMacAtCleanup w:val="1"/>"#;
    let before = doc(&(item(1, 0) + "<w:p/><w:p/>"), Some(&numbering), None);
    let edits = [
        set("/body/p[2]", ListKind::Decimal, 0, None),
        set("/body/p[3]", ListKind::Bullet, 0, None),
    ];
    let after = apply(&before, &edits);
    assert_eq!(markers(&after), ["A)", "1.", "•"]);
    let xml = part(&after, NUMBERING);
    // ids are allocated independently: abstract 6 and 7 after {0, 5}, num 2 and 3 after {1}
    assert!(xml.contains(r#"<w:num w:numId="2"><w:abstractNumId w:val="6"/></w:num>"#));
    assert!(xml.contains(r#"<w:num w:numId="3"><w:abstractNumId w:val="7"/></w:num>"#));
    let last_abstract = xml.rfind("<w:abstractNum ").unwrap();
    let (first_num, last_num) = (xml.find("<w:num ").unwrap(), xml.rfind("<w:num ").unwrap());
    let cleanup = xml.find("<w:numIdMacAtCleanup").unwrap();
    assert!(last_abstract < first_num && last_num < cleanup, "{xml}");
    assert!(xml.ends_with(r#"<w:numIdMacAtCleanup w:val="1"/></w:numbering>"#));
    assert_eq!(part(&after, RELS), part(&before, RELS));
    assert_eq!(part(&after, TYPES), part(&before, TYPES));
}

#[test]
fn clearing_removes_direct_numbering_and_switches_off_inherited_numbering() {
    let numbering = abstract_num(0, &lvl(0, 1, "decimal", "%1.")) + &num(1, 0, "");
    let styles = r#"<w:style w:type="paragraph" w:styleId="Clause"><w:name w:val="Clause"/><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style>"#;
    let styled = r#"<w:p><w:pPr><w:pStyle w:val="Clause"/><w:jc w:val="center"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#;
    let direct = r#"<w:p><w:pPr><w:keepNext/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:jc w:val="center"/></w:pPr><w:r><w:t>y</w:t></w:r></w:p>"#;
    let body = format!("{styled}{direct}{styled}");
    let before = doc(&body, Some(&numbering), Some(styles));
    assert_eq!(markers(&before), ["1.", "2.", "3."]);
    let after = apply(&before, &[clear("/body/p[1]"), clear("/body/p[2]")]);
    assert_eq!(markers(&after), ["-", "-", "1."]);
    let main = part(&after, DOC);
    let off = r#"<w:pPr><w:pStyle w:val="Clause"/><w:numPr><w:numId w:val="0"/></w:numPr><w:jc w:val="center"/></w:pPr>"#;
    assert!(main.contains(off), "{main}");
    assert!(main
        .contains(r#"<w:p><w:pPr><w:keepNext/><w:jc w:val="center"/></w:pPr><w:r><w:t>y</w:t>"#));
    assert_eq!(part(&after, NUMBERING), part(&before, NUMBERING));
}

#[test]
fn an_existing_num_pr_is_replaced_in_place() {
    let numbering = abstract_num(0, &lvl(0, 1, "decimal", "%1.")) + &num(1, 0, "");
    let before = doc(&item(1, 0), Some(&numbering), None);
    let after = apply(&before, &[set("/body/p[1]", ListKind::Bullet, 1, None)]);
    assert_eq!(markers(&after), ["◦"]);
    let main = part(&after, DOC);
    assert_eq!(main.matches("<w:numPr>").count(), 1);
    assert!(main.contains(r#"<w:numPr><w:ilvl w:val="1"/><w:numId w:val="2"/></w:numPr>"#));
}

#[test]
fn a_table_path_or_a_level_past_the_last_is_refused() {
    let before = doc(
        "<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl><w:p/>",
        None,
        None,
    );
    let fail = |edit: DocEdit| {
        before
            .apply_edits_bytes(&[edit], &EditOptions::default())
            .unwrap_err()
    };
    let table = fail(set("/body/tbl[1]", ListKind::Decimal, 0, None));
    assert!(matches!(table, DocxError::TargetNotFound(_)), "{table:?}");
    let deep = fail(set("/body/p[1]", ListKind::Decimal, 9, None));
    assert!(matches!(deep, DocxError::InvalidEdit(_)), "{deep:?}");
}
