//! Chart editing against staged OPC parts, DrawingML caches and the real Excel fixture.
use bitefoundry_docx::{
    ChartSeriesInput, DocEdit, DocxDocument, DocxError, EditOptions, HeaderFooterKind,
    HeaderFooterSlot,
};
use bitefoundry_opc::{OpcConfig, OpcPackage, PackagePatch};

const XLSX: &[u8] = include_bytes!("../../bitefoundry-opc/tests/fixtures/budget_excel_chart.xlsx");
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const DML: &str = "http://schemas.openxmlformats.org/drawingml/2006";
const TYPES: &str = "[Content_Types].xml";
const DOC: &str = "word/document.xml";
const MAIN_RELS: &str = "word/_rels/document.xml.rels";
const CHART: &str = "word/charts/chart1.xml";
const RELS1: &str = "word/charts/_rels/chart1.xml.rels";
const SECOND: &str = "word/charts/chart2.xml";
const RELS2: &str = "word/charts/_rels/chart2.xml.rels";
const BOOK: &str = "word/embeddings/data.xlsx";
const COPY: &str = "word/embeddings/Microsoft_Excel_Worksheet1.xlsx";
const FIRST: &str = "/body/p[1]/chart[1]";
const NEXT: &str = "/body/p[1]/chart[2]";
const EXT: &str = r#"<c:extLst><c:ext uri="keep"/></c:extLst>"#;

fn rel(id: &str, kind: &str, target: &str) -> String {
    format!(r#"<Relationship Id="{id}" Type="{REL}/{kind}" Target="{target}"/>"#)
}
fn rels(inner: &str) -> String {
    format!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{inner}</Relationships>"#
    )
}
fn chart_rel(id: &str) -> String {
    rel(id, "chart", "charts/chart1.xml")
}
fn book_rel() -> String {
    rel("data", "package", "../embeddings/data.xlsx")
}

fn drawing(id: &str) -> String {
    format!(
        r#"<w:r><w:drawing><wp:inline><wp:extent cx="5486400" cy="3200400"/><wp:docPr id="1" name="Chart"/><a:graphic><a:graphicData uri="{DML}/chart"><c:chart r:id="{id}"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"#
    )
}
fn body(ids: &[&str]) -> String {
    let drawings: String = ids.iter().map(|id| drawing(id)).collect();
    format!("<w:p>{drawings}</w:p>")
}
fn chart(inner: &str) -> String {
    format!("\u{feff}<c:chartSpace xmlns:c=\"{DML}/chart\" xmlns:r=\"{REL}\"><c:chart>{inner}</c:chart><c:externalData r:id=\"data\"/></c:chartSpace>")
}

fn package(body: &str, edges: &str, extra: &[(&str, &str)]) -> OpcPackage {
    let root = rels(&rel("doc", "officeDocument", DOC));
    let main_rels = rels(edges);
    let main = format!(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="{REL}" xmlns:a="{DML}/main" xmlns:wp="{DML}/wordprocessingDrawing" xmlns:c="{DML}/chart" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><w:body>{body}</w:body></w:document>"#
    );
    let mut overrides = String::new();
    for (name, _) in extra.iter().filter(|(n, _)| !n.ends_with(".rels")) {
        let mime = match *name {
            CHART | SECOND => "application/vnd.openxmlformats-officedocument.drawingml.chart+xml",
            BOOK => "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            _ => "application/xml",
        };
        overrides.push_str(&format!(
            r#"<Override PartName="/{name}" ContentType="{mime}"/>"#
        ));
    }
    let types = format!(
        r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>{overrides}</Types>"#
    );
    let mut parts = vec![
        (TYPES, types.as_bytes()),
        ("_rels/.rels", root.as_bytes()),
        (MAIN_RELS, main_rels.as_bytes()),
        (DOC, main.as_bytes()),
    ];
    parts.extend(extra.iter().map(|(n, x)| (*n, x.as_bytes())));
    OpcPackage::create(&parts).unwrap()
}
fn single(xml: &str) -> OpcPackage {
    package(&body(&["a"]), &chart_rel("a"), &[(CHART, xml)])
}
fn open(pkg: &OpcPackage) -> DocxDocument {
    DocxDocument::from_bytes(pkg.source_bytes().to_vec(), OpcConfig::default()).unwrap()
}
fn apply(pkg: &OpcPackage, edits: &[DocEdit]) -> OpcPackage {
    let (bytes, result) = open(pkg)
        .apply_edits_bytes(edits, &EditOptions::default())
        .unwrap();
    assert_eq!(result.applied, edits.len());
    OpcPackage::from_bytes(bytes, OpcConfig::default()).unwrap()
}
fn invalid(pkg: &OpcPackage, edit: DocEdit) {
    let err = open(pkg)
        .apply_edits_bytes(&[edit], &EditOptions::default())
        .unwrap_err();
    assert!(matches!(err, DocxError::InvalidEdit(_)), "{err}");
}
fn xml(pkg: &OpcPackage, name: &str) -> String {
    pkg.read_part_xml_utf8(name).unwrap()
}
fn update(target: &str, title: &str, bytes: Option<&[u8]>) -> DocEdit {
    DocEdit::UpdateChart {
        target: target.into(),
        title: Some(title.into()),
        categories: None,
        series: None,
        embedded_xlsx_bytes: bytes.map(<[u8]>::to_vec),
    }
}
fn delete(target: &str) -> DocEdit {
    DocEdit::DeleteChart {
        target: target.into(),
    }
}
fn data(categories: bool, count: usize) -> DocEdit {
    let input = ChartSeriesInput {
        name: Some("Q1 & Q2".into()),
        values: vec!["10".into(), "".into(), "30".into()],
    };
    DocEdit::UpdateChart {
        target: FIRST.into(),
        title: Some("매출 <1>".into()),
        categories: categories.then(|| vec!["1".into(), "2".into(), "3".into()]),
        series: Some(vec![input; count]),
        embedded_xlsx_bytes: None,
    }
}

#[test]
fn excel_chart_keeps_formulas_formatting_extensions_and_sparse_indices() {
    let excel = OpcPackage::from_bytes(XLSX.to_vec(), OpcConfig::default()).unwrap();
    let raw = format!("\u{feff}{}", xml(&excel, "xl/charts/chart1.xml"));
    let pkg = single(&raw);
    let saved = apply(&pkg, &[data(true, 1)]);
    let doc = open(&saved);
    let c = &doc.charts()[0];
    assert_eq!(c.title.as_deref(), Some("매출 <1>"));
    assert_eq!(c.categories, ["1", "2", "3"]);
    assert_eq!(c.series[0].name.as_deref(), Some("Q1 & Q2"));
    assert_eq!(c.series[0].values, ["10", "", "30"]);
    let changed = xml(&saved, CHART);
    assert!(changed.starts_with('\u{feff}'));
    for tag in ["c:f", "c:formatCode", "c:extLst"] {
        let select = |s: &str| {
            s.split(&format!("<{tag}>"))
                .skip(1)
                .map(|t| t.split_once(&format!("</{tag}>")).unwrap().0.to_owned())
                .collect::<Vec<_>>()
        };
        assert!(!select(&raw).is_empty());
        assert_eq!(select(&changed), select(&raw), "{tag}");
    }
    assert!(changed.contains(r#"<a:rPr lang="ko-KR" altLang="en-US"/>"#));
    assert!(changed.contains(r#"<c:ptCount val="3"/><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="2"><c:v>30</c:v></c:pt>"#));
    assert_eq!(xml(&saved, DOC), xml(&pkg, DOC));
    invalid(&pkg, data(true, 0));
    invalid(&pkg, data(true, 2));
}

#[test]
fn scatter_inserts_missing_caches_and_text_in_schema_order_without_touching_axes() {
    let axis = "<c:valAx><c:title><c:tx><c:rich><a:p><a:r><a:t>Y</a:t></a:r></a:p></c:rich></c:tx></c:title></c:valAx>";
    let raw = chart(&format!(r#"<c:autoTitleDeleted val="1"/><c:plotArea><c:scatterChart><c:ser><c:idx val="3"/><c:order val="2"/><c:spPr/><c:xVal><c:numRef><c:f>X</c:f>{EXT}</c:numRef></c:xVal><c:yVal><c:numRef><c:f>Y</c:f><c:numCache><c:formatCode>0.0</c:formatCode>{EXT}</c:numCache></c:numRef></c:yVal></c:ser></c:scatterChart>{axis}</c:plotArea>"#).replace("<c:valAx>",&format!(r#"<c:valAx xmlns:a="{DML}/main">"#)));
    let saved = apply(&single(&raw), &[data(true, 1)]);
    let result = xml(&saved, CHART);
    assert!(result.contains("<c:chart><c:title><c:tx><c:rich xmlns:a="));
    assert!(result.contains(r#"</c:title><c:autoTitleDeleted val="0"/><c:plotArea>"#));
    assert!(result.ends_with(raw.split_once("<c:valAx").unwrap().1));
    assert!(result.contains(r#"<c:order val="2"/><c:tx><c:v>Q1 &amp; Q2</c:v></c:tx><c:spPr/>"#));
    assert!(result.contains("<c:f>X</c:f><c:numCache>"));
    assert!(result.contains(&format!("</c:numCache>{EXT}</c:numRef>")));
    assert!(result.contains("<c:formatCode>0.0</c:formatCode><c:ptCount"));
    assert_eq!(result.matches(EXT).count(), 2);
    assert_eq!(open(&saved).charts()[0].categories, ["1", "2", "3"]);
    assert_eq!(open(&saved).charts()[0].series[0].values, ["10", "", "30"]);
}

#[test]
fn formula_title_series_names_and_literals_keep_their_containers() {
    let tx = format!("<c:tx><c:strRef><c:f>A1</c:f>{EXT}</c:strRef></c:tx>");
    let raw = chart(&format!(
        r#"<c:title>{tx}<c:overlay val="1"/></c:title><c:plotArea><c:lineChart><c:ser>{tx}<c:cat><c:strLit/></c:cat><c:val><c:numLit>{EXT}</c:numLit></c:val></c:ser><c:ser><c:tx><c:v>old</c:v></c:tx><c:val><c:numLit/></c:val></c:ser></c:lineChart></c:plotArea>"#
    ));
    let saved = apply(&single(&raw), &[data(true, 2)]);
    let result = xml(&saved, CHART);
    assert_eq!(result.matches("<c:f>A1</c:f><c:strCache>").count(), 2);
    assert_eq!(result.matches(EXT).count(), 3);
    assert!(result.contains(r#"<c:overlay val="1"/></c:title><c:autoTitleDeleted val="0"/>"#));
    assert_eq!(result.matches("<c:strLit>").count(), 2);
    assert_eq!(result.matches("<c:numLit>").count(), 2);
    let doc = open(&saved);
    assert_eq!(doc.charts()[0].title.as_deref(), Some("매출 <1>"));
    for s in &doc.charts()[0].series {
        assert_eq!(s.name.as_deref(), Some("Q1 & Q2"));
        assert_eq!(s.values, ["10", "", "30"]);
    }
}

#[test]
fn multi_level_categories_are_left_alone_on_value_edits() {
    let cat = r#"<c:cat><c:multiLvlStrRef><c:f>A1:B2</c:f><c:multiLvlStrCache><c:lvl><c:pt idx="0"><c:v>Jan</c:v></c:pt></c:lvl></c:multiLvlStrCache></c:multiLvlStrRef></c:cat>"#;
    let pkg = single(&chart(&format!("<c:plotArea><c:barChart><c:ser>{cat}<c:val><c:numLit/></c:val></c:ser></c:barChart></c:plotArea>")));
    invalid(&pkg, data(true, 1));
    let saved = apply(&pkg, &[data(false, 1)]);
    assert!(xml(&saved, CHART).contains(cat));
    assert_eq!(open(&saved).charts()[0].series[0].values, ["10", "", "30"]);
}

#[test]
fn targets_follow_reader_through_deleted_marks_mce_block_sdts_and_cells() {
    let opaque = format!("<w:del>{}</w:del><w:moveFrom>{}</w:moveFrom><mc:AlternateContent><mc:Fallback>{}</mc:Fallback></mc:AlternateContent>", drawing("d"),drawing("d"),drawing("d"));
    let mark = "<w:pPr><w:rPr><w:del/></w:rPr></w:pPr>";
    let first = drawing("a").replace("</a:graphicData>", r#"<c:chart r:id="d"/></a:graphicData>"#);
    let body = format!("<w:sdt><w:sdtContent><w:p>{mark}{opaque}{first}{}</w:p></w:sdtContent></w:sdt><w:tbl><w:tr><w:tc>{}</w:tc></w:tr></w:tbl>",drawing("b"),body(&["a"]));
    let edges = chart_rel("a") + &rel("b", "chart", "charts/chart2.xml") + &chart_rel("d");
    let pkg = package(&body, &edges, &[(CHART, &chart("")), (SECOND, &chart(""))]);
    let doc = open(&pkg);
    let cell = "/body/tbl[1]/tr[1]/tc[1]/p[1]/chart[1]";
    assert_eq!(
        doc.charts()
            .iter()
            .map(|c| c.target.as_str())
            .collect::<Vec<_>>(),
        [FIRST, NEXT, cell]
    );
    let saved = apply(
        &pkg,
        &[
            update(cell, "cell", None),
            delete(NEXT),
            update(FIRST, "first", None),
        ],
    );
    let doc = open(&saved);
    assert_eq!(doc.charts().len(), 2);
    assert_eq!(doc.charts()[0].title.as_deref(), Some("first"));
    assert_eq!(doc.charts()[1].title.as_deref(), Some("cell"));
    assert!(xml(&saved, DOC).contains(&opaque));
    assert!(xml(&saved, DOC).contains(r#"<c:chart r:id="d"/></a:graphicData>"#));
    assert!(!saved.has_part(SECOND));
    assert_eq!(xml(&saved, CHART), xml(&pkg, CHART));
}

#[test]
fn shared_chart_and_workbook_are_isolated_for_both_same_and_distinct_ids() {
    for id in ["a", "b"] {
        let mut edges = chart_rel("a");
        if id == "b" {
            edges += &rel("b", "chart", "/word/charts/chart1.xml");
        }
        let source = chart("<c:plotArea/>");
        let links = format!(
            "\u{feff}{}",
            rels(&(book_rel() + &rel("style", "chartStyle", "style1.xml")))
        );
        let pkg = package(
            &body(&["a", id]),
            &edges,
            &[
                (CHART, &source),
                (RELS1, &links),
                (BOOK, "original"),
                ("word/charts/style1.xml", "<style/>"),
            ],
        );
        let saved = apply(
            &pkg,
            &[
                update(NEXT, "first", None),
                update(NEXT, "second", Some(XLSX)),
            ],
        );
        let doc = open(&saved);
        let [a, b] = doc.charts() else { panic!() };
        assert_eq!(a, &open(&pkg).charts()[0]);
        assert_eq!(b.title.as_deref(), Some("second"));
        assert_eq!(b.part_path.as_deref(), Some(SECOND));
        assert_eq!(b.embedded_xlsx_path.as_deref(), Some(COPY));
        assert_eq!(xml(&saved, CHART), source);
        assert_eq!(xml(&saved, RELS1), links);
        assert_eq!(xml(&saved, BOOK), "original");
        assert_eq!(saved.read_part(COPY).unwrap(), XLSX);
        assert!(xml(&saved, SECOND).starts_with('\u{feff}'));
        assert_eq!(
            xml(&saved, RELS2),
            links.replace("../embeddings/data.xlsx", &format!("/{COPY}"))
        );
        let types = xml(&saved, TYPES);
        assert!(types.contains(SECOND));
        assert!(types.contains(r#"Extension="xlsx""#));
        let cleaned = apply(&saved, &[delete(NEXT)]);
        assert!(cleaned.has_part(CHART));
        assert!(cleaned.has_part(BOOK));
        assert!(!cleaned.has_part(COPY));
        assert!(!cleaned.has_part(RELS2));
        assert_eq!(xml(&cleaned, MAIN_RELS).matches("/chart\"").count(), 1);
    }
}

#[test]
fn distinct_charts_sharing_only_the_workbook_copy_only_that_workbook() {
    let links = rels(&book_rel());
    let pkg = package(
        &body(&["a", "b"]),
        &(chart_rel("a") + &rel("b", "chart", "charts/chart2.xml")),
        &[
            (CHART, &chart("")),
            (SECOND, &chart("")),
            (RELS1, &links),
            (RELS2, &links),
            (BOOK, "original"),
        ],
    );
    let saved = apply(&pkg, &[update(FIRST, "change", Some(XLSX))]);
    for part in [DOC, MAIN_RELS, SECOND, RELS2, BOOK] {
        assert_eq!(xml(&saved, part), xml(&pkg, part), "{part}");
    }
    assert_eq!(saved.read_part(COPY).unwrap(), XLSX);
    assert_eq!(
        open(&saved).charts()[0].embedded_xlsx_path.as_deref(),
        Some(COPY)
    );
    assert_eq!(
        open(&saved).charts()[1].embedded_xlsx_path.as_deref(),
        Some(BOOK)
    );
    let saved = apply(&saved, &[update(NEXT, "other", Some(XLSX))]);
    assert_eq!(saved.read_part(BOOK).unwrap(), XLSX);
    assert_eq!(xml(&saved, RELS2), links);
}

#[test]
fn deleting_a_shared_drawing_and_a_staged_copy_respects_surviving_edges() {
    let pkg = package(
        &body(&["a", "a"]),
        &chart_rel("a"),
        &[
            (CHART, &chart("")),
            (RELS1, &rels(&book_rel())),
            (BOOK, "original"),
        ],
    );
    for edits in [
        vec![delete(FIRST)],
        vec![update(FIRST, "new", Some(XLSX)), delete(FIRST)],
    ] {
        let saved = apply(&pkg, &edits);
        assert_eq!(open(&saved).charts(), &open(&pkg).charts()[..1]);
        for name in [CHART, RELS1, BOOK, MAIN_RELS] {
            assert_eq!(xml(&saved, name), xml(&pkg, name));
        }
        assert_eq!(saved.entry_names().len(), pkg.entry_names().len());
        assert!(!xml(&saved, TYPES).contains(SECOND));
    }
}

#[test]
fn workbook_validation_rejects_bad_zip_docx_and_spoofed_workbooks() {
    let pkg = package(
        &body(&["a"]),
        &chart_rel("a"),
        &[
            (CHART, &chart("")),
            (RELS1, &rels(&book_rel())),
            (BOOK, "original"),
        ],
    );
    let zip = OpcPackage::create(&[("foo", b"bar")]).unwrap();
    let excel = OpcPackage::from_bytes(XLSX.to_vec(), OpcConfig::default()).unwrap();
    for bytes in [
        b"PK\x03\x04broken".as_slice(),
        &XLSX[..XLSX.len() / 2],
        pkg.source_bytes(),
        zip.source_bytes(),
    ] {
        invalid(&pkg, update(FIRST, "bad", Some(bytes)));
    }
    for part in ["xl/workbook.xml", TYPES, "_rels/.rels"] {
        let mut patch = PackagePatch::default();
        patch.replace(part, b"<document/>".to_vec());
        let bytes = excel.save_patched_to_bytes(&patch).unwrap();
        invalid(&pkg, update(FIRST, "bad", Some(&bytes)));
    }
}

#[test]
fn missing_external_or_wrong_relationships_and_nested_story_edits_fail() {
    let edit = update(FIRST, "bad", Some(XLSX));
    for edge in [
        book_rel().replace("/>", r#" TargetMode="External"/>"#),
        book_rel().replace("data.xlsx", "missing.xlsx"),
        rel("data", "image", "../embeddings/data.xlsx"),
        String::new(),
    ] {
        let pkg = package(
            &body(&["a"]),
            &chart_rel("a"),
            &[
                (CHART, &chart("")),
                (RELS1, &rels(&edge)),
                (BOOK, "original"),
            ],
        );
        invalid(&pkg, edit.clone());
    }
    for edge in [
        chart_rel("a").replace("/>", r#" TargetMode="External"/>"#),
        chart_rel("a").replace("/chart\"", "/chartStyle\""),
        chart_rel("a").replace("chart1.xml", "missing.xml"),
    ] {
        let pkg = package(&body(&["a"]), &edge, &[(CHART, &chart(""))]);
        invalid(&pkg, update(FIRST, "bad", None));
    }
    let pkg = single(&chart(""));
    invalid(&pkg, edit.clone());
    for nested in [edit, delete(FIRST)] {
        invalid(
            &pkg,
            DocEdit::EditHeaderFooter {
                section_index: None,
                kind: HeaderFooterKind::Header,
                slot: HeaderFooterSlot::Default,
                edits: vec![nested],
            },
        );
    }
    invalid(&pkg, update(FIRST, "bad\0", None));
}

#[test]
fn cascade_follows_chart_edges_through_drawing_rels_and_keeps_shared_parts() {
    let style = "word/charts/style1.xml";
    let colors = "word/charts/colors1.xml";
    let draw = "word/drawings/drawing1.xml";
    let draw_rels = "word/drawings/_rels/drawing1.xml.rels";
    let logo = "word/media/logo.png";
    let other = "word/charts/style2.xml";
    let shared = book_rel()
        + &rel("s", "chartStyle", "style1.xml")
        + &rel("shared", "image", "../media/logo.png");
    let links = rels(
        &(shared.clone()
            + &rel("c", "chartColorStyle", "colors1.xml")
            + &rel("d", "chartUserShapes", "../drawings/drawing1.xml")),
    );
    let nested =
        rels(&(rel("i", "image", "../media/unique.png") + &rel("j", "image", "../media/logo.png")));
    let edges = chart_rel("a")
        + &rel("b", "chart", "charts/chart2.xml")
        + &rel("keep", "chartStyle", "charts/style2.xml");
    let body = body(&["a", "b"]).replacen("<wp:inline>", r#"<wp:inline r:id="keep">"#, 1);
    let pkg = package(
        &body,
        &edges,
        &[
            (CHART, &chart("")),
            (SECOND, &chart("")),
            (RELS1, &links),
            (RELS2, &rels(&shared)),
            (BOOK, "book"),
            (style, "style"),
            (colors, "colors"),
            (draw, "drawing"),
            (draw_rels, &nested),
            (logo, "logo"),
            ("word/media/unique.png", "unique"),
            (other, "keep"),
        ],
    );
    let saved = apply(&pkg, &[delete(FIRST)]);
    for name in [
        CHART,
        RELS1,
        draw,
        draw_rels,
        colors,
        "word/media/unique.png",
    ] {
        assert!(!saved.has_part(name), "{name}");
        assert!(!xml(&saved, TYPES).contains(name));
    }
    for name in [SECOND, RELS2, style, BOOK, logo, other] {
        assert_eq!(xml(&saved, name), xml(&pkg, name));
    }
    let final_pkg = apply(&saved, &[delete(FIRST)]);
    for name in [SECOND, RELS2, style, BOOK, logo] {
        assert!(!final_pkg.has_part(name), "{name}");
        assert!(!xml(&final_pkg, TYPES).contains(name));
    }
    assert!(xml(&final_pkg, MAIN_RELS).contains("style2.xml"));
    assert!(final_pkg.has_part(other));
}

#[cfg(feature = "serde")]
mod serde_roundtrip {
    use super::*;
    use serde::de::value::{Error, MapDeserializer, SeqDeserializer};
    use serde::de::{IntoDeserializer, Visitor};
    use serde::ser::{Impossible, SerializeSeq, SerializeStruct};
    use serde::{Deserialize, Deserializer, Serialize, Serializer};

    // Only the data shapes in these two tagged edits, without a JSON dependency.
    enum Value {
        Text(String),
        Byte(u8),
        Null,
        List(Vec<Value>),
        Fields(Vec<(&'static str, Value)>),
    }
    impl<'de> IntoDeserializer<'de, Error> for Value {
        type Deserializer = Self;
        fn into_deserializer(self) -> Self {
            self
        }
    }
    impl<'de> Deserializer<'de> for Value {
        type Error = Error;
        fn deserialize_any<V: Visitor<'de>>(self, visitor: V) -> Result<V::Value, Error> {
            match self {
                Value::Text(text) => visitor.visit_string(text),
                Value::Byte(byte) => visitor.visit_u8(byte),
                Value::Null => visitor.visit_unit(),
                Value::List(items) => visitor.visit_seq(SeqDeserializer::new(items.into_iter())),
                Value::Fields(fields) => {
                    visitor.visit_map(MapDeserializer::new(fields.into_iter()))
                }
            }
        }
        serde::forward_to_deserialize_any! {
            bool i8 i16 i32 i64 i128 u8 u16 u32 u64 u128 f32 f64 char str string bytes byte_buf
            option unit unit_struct newtype_struct seq tuple tuple_struct map struct enum
            identifier ignored_any
        }
    }

    struct Encode;
    type Output = Result<Value, Error>;
    struct Fields(Vec<(&'static str, Value)>);
    struct List(Vec<Value>);
    impl SerializeStruct for Fields {
        type Ok = Value;
        type Error = Error;
        fn serialize_field<T: Serialize + ?Sized>(
            &mut self,
            key: &'static str,
            v: &T,
        ) -> Result<(), Error> {
            self.0.push((key, v.serialize(Encode)?));
            Ok(())
        }
        fn end(self) -> Output {
            Ok(Value::Fields(self.0))
        }
    }
    impl SerializeSeq for List {
        type Ok = Value;
        type Error = Error;
        fn serialize_element<T: Serialize + ?Sized>(&mut self, v: &T) -> Result<(), Error> {
            self.0.push(v.serialize(Encode)?);
            Ok(())
        }
        fn end(self) -> Output {
            Ok(Value::List(self.0))
        }
    }
    macro_rules! unused {
        ($($name:ident($($arg:ty),*) -> $out:ty);*) => {
            $(fn $name(self, $(_: $arg),*) -> $out { unreachable!() })*
        }
    }
    type Unsupported = Impossible<Value, Error>;
    impl Serializer for Encode {
        type Ok = Value;
        type Error = Error;
        type SerializeSeq = List;
        type SerializeStruct = Fields;
        type SerializeMap = Unsupported;
        type SerializeTuple = Unsupported;
        type SerializeTupleStruct = Unsupported;
        type SerializeTupleVariant = Unsupported;
        type SerializeStructVariant = Unsupported;
        fn serialize_struct(self, _: &'static str, _: usize) -> Result<Fields, Error> {
            Ok(Fields(vec![]))
        }
        fn serialize_seq(self, _: Option<usize>) -> Result<List, Error> {
            Ok(List(vec![]))
        }
        fn serialize_u8(self, v: u8) -> Output {
            Ok(Value::Byte(v))
        }
        fn serialize_str(self, v: &str) -> Output {
            Ok(Value::Text(v.into()))
        }
        fn serialize_none(self) -> Output {
            Ok(Value::Null)
        }
        fn serialize_some<T: Serialize + ?Sized>(self, v: &T) -> Output {
            v.serialize(self)
        }
        fn serialize_newtype_struct<T: Serialize + ?Sized>(self, _: &'static str, _: &T) -> Output {
            unreachable!()
        }
        fn serialize_newtype_variant<T: Serialize + ?Sized>(
            self,
            _: &'static str,
            _: u32,
            _: &'static str,
            _: &T,
        ) -> Output {
            unreachable!()
        }
        unused! {
            serialize_bool(bool)->Output; serialize_i8(i8)->Output; serialize_i16(i16)->Output;
            serialize_i32(i32)->Output; serialize_i64(i64)->Output; serialize_u16(u16)->Output;
            serialize_u32(u32)->Output; serialize_u64(u64)->Output; serialize_f32(f32)->Output;
            serialize_f64(f64)->Output; serialize_char(char)->Output; serialize_bytes(&[u8])->Output;
            serialize_unit()->Output; serialize_unit_struct(&'static str)->Output;
            serialize_unit_variant(&'static str,u32,&'static str)->Output;
            serialize_tuple(usize)->Result<Unsupported,Error>;
            serialize_tuple_struct(&'static str,usize)->Result<Unsupported,Error>;
            serialize_tuple_variant(&'static str,u32,&'static str,usize)->Result<Unsupported,Error>;
            serialize_struct_variant(&'static str,u32,&'static str,usize)->Result<Unsupported,Error>;
            serialize_map(Option<usize>)->Result<Unsupported,Error>
        }
    }

    #[test]
    fn chart_edits_roundtrip_with_sparse_series_and_workbook_bytes() {
        for edit in [
            data(true, 2),
            update(FIRST, "abc", Some(&[0, 1, 255])),
            delete(NEXT),
        ] {
            let encoded = edit.serialize(Encode).unwrap();
            assert_eq!(DocEdit::deserialize(encoded).unwrap(), edit);
        }
    }
}

#[test]
fn cloning_a_chart_outside_word_charts_keeps_the_original_dependency_paths() {
    let source = "word/objects/charts/source.xml";
    let links = "word/objects/charts/_rels/source.xml.rels";
    let edge = rel("a", "chart", "objects/charts/source.xml");
    let deps = rels(&rel("data", "package", "../../embeddings/data.xlsx"));
    let pkg = package(
        &body(&["a", "a"]),
        &edge,
        &[(source, &chart("")), (links, &deps), (BOOK, "original")],
    );
    let saved = apply(&pkg, &[update(FIRST, "new", Some(XLSX))]);
    assert_eq!(xml(&saved, links), deps);
    assert_eq!(xml(&saved, BOOK), "original");
    assert_eq!(saved.read_part(COPY).unwrap(), XLSX);
    assert_eq!(
        open(&saved).charts()[0].embedded_xlsx_path.as_deref(),
        Some(COPY)
    );
}

#[test]
fn a_preformatted_empty_title_keeps_its_properties_and_becomes_visible() {
    let raw = chart(&format!(
        r#"<c:autoTitleDeleted val="1"/><c:title><c:tx><c:rich xmlns:a="{DML}/main"><a:bodyPr/><a:p><a:pPr/><a:endParaRPr/></a:p></c:rich></c:tx>{EXT}</c:title><c:plotArea/>"#
    ));
    let saved = apply(&single(&raw), &[update(FIRST, "test", None)]);
    let result = xml(&saved, CHART);
    assert!(result.contains("<c:chart><c:title>"));
    assert!(result.contains("<a:pPr/><a:r "));
    assert!(result.contains("</a:r><a:endParaRPr/>"));
    assert!(result.contains(&format!(r#"{EXT}</c:title><c:autoTitleDeleted val="0"/>"#)));
    assert_eq!(open(&saved).charts()[0].title.as_deref(), Some("test"));
}

#[test]
fn shared_update_avoids_case_collisions_and_patches_only_the_open_flag_tag() {
    let xml_before =
        chart(r#"<c:autoTitleDeleted custom="keep"></c:autoTitleDeleted><c:plotArea/>"#);
    let pkg = package(
        &body(&["a", "a"]),
        &chart_rel("a"),
        &[
            (CHART, &xml_before),
            ("word/charts/CHART2.XML", "preexisting"),
        ],
    );
    let saved = apply(&pkg, &[update(FIRST, "show", None)]);
    assert_eq!(xml(&saved, "word/charts/CHART2.XML"), "preexisting");
    assert_eq!(xml(&saved, CHART), xml_before);
    let result = xml(&saved, "word/charts/chart3.xml");
    assert!(result
        .contains(r#"</c:title><c:autoTitleDeleted custom="keep" val="0"></c:autoTitleDeleted>"#));
    assert_eq!(open(&saved).charts()[0].title.as_deref(), Some("show"));
}
