//! Rich object edits share the story engine, drawing indices and package GC.
use bitefoundry_docx::*;
use bitefoundry_opc::{OpcConfig, OpcPackage};

const DOC: &str = "word/document.xml";
const RELS: &str = "word/_rels/document.xml.rels";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const P: &str = "/body/p[1]";
const GIF: &[u8] = b"GIF89a\x02\0\x03\0";
const LOGO: &str = "word/media/logo.png";
const BOX: &str = "/body/p[1]/txbx[1]";

fn open(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

fn doc(body: &str) -> DocxDocument {
    let types = r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#;
    let root = format!(
        r#"<Relationships xmlns="{PKG}"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="{DOC}"/></Relationships>"#
    );
    let rels = format!(
        r#"<Relationships xmlns="{PKG}"><Relationship Id="logo" Type="{REL}/image" Target="media/logo.png"/><Relationship Id="notes" Type="{REL}/footnotes" Target="footnotes.xml"/></Relationships>"#
    );
    let main = format!(
        r#"<w:document xmlns:w="{W}" xmlns:r="{REL}" xmlns:link="{REL}" xmlns:x="urn:other" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><w:body>{body}</w:body></w:document>"#
    );
    let main = format!("\u{feff}{main}");
    let notes = format!(
        r#"<w:footnotes xmlns:w="{W}"><w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r></w:p></w:footnote></w:footnotes>"#
    );
    let package = OpcPackage::create(&[
        ("[Content_Types].xml", types.as_bytes()),
        ("_rels/.rels", root.as_bytes()),
        (DOC, main.as_bytes()),
        (RELS, rels.as_bytes()),
        (LOGO, b"old"),
        ("word/footnotes.xml", notes.as_bytes()),
    ])
    .unwrap();
    open(package.source_bytes().to_vec())
}

fn part(doc: &DocxDocument, path: &str) -> String {
    String::from_utf8(doc.read_part_bytes(path).unwrap()).unwrap()
}

fn apply(doc: &DocxDocument, edits: &[DocEdit]) -> DocxDocument {
    let (bytes, outcome) = doc
        .apply_edits_bytes(edits, &EditOptions::default())
        .unwrap();
    assert_eq!(outcome.applied, edits.len());
    open(bytes)
}

fn fail(doc: &DocxDocument, edit: DocEdit) -> DocxError {
    doc.apply_edits_bytes(&[edit], &EditOptions::default())
        .unwrap_err()
}

fn inline(path: &str, at_char: Option<usize>) -> DocEdit {
    DocEdit::InsertInlineImage {
        path: path.into(),
        at_char,
        image_bytes: GIF.to_vec(),
        extension: ".GiF".into(),
        width_emu: None,
        height_emu: None,
        alt_name: Some("a & b".into()),
    }
}

fn replace(path: &str, drawing_index: usize, name: Option<&str>) -> DocEdit {
    DocEdit::ReplaceImage {
        path: path.into(),
        drawing_index,
        image_bytes: b"GIF87a\x01\0\x01\0".to_vec(),
        extension: "gif".into(),
        alt_name: name.map(String::from),
    }
}

#[test]
fn gif_dimensions_and_inline_run_split() {
    let src = doc("<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>한&amp;글</w:t></w:r></w:p>");
    let out = apply(
        &src,
        &[
            inline(P, Some(2)),
            DocEdit::InsertImage {
                after_path: Some(P.into()),
                image_bytes: GIF.to_vec(),
                extension: "gif".into(),
                width_emu: Some(120),
                height_emu: None,
                alt_name: None,
            },
        ],
    );
    let xml = part(&out, DOC);
    assert!(xml.contains("한&amp;</w:t></w:r><w:r><w:drawing>"));
    assert!(
        xml.contains(r#"</w:drawing></w:r><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">글"#)
    );
    assert!(xml.contains(r#"<wp:extent cx="19050" cy="28575"/>"#));
    assert!(xml.contains(r#"<wp:extent cx="120" cy="180"/>"#));
    assert!(xml.contains(r#"<wp:docPr id="1" name="a &amp; b""#));
    assert!(xml.contains(r#"<wp:docPr id="2" name="image2""#));
    assert_eq!(out.read_part_bytes("word/media/image1.gif").unwrap(), GIF);
    assert!(part(&out, "[Content_Types].xml").contains("image/gif"));
}

#[test]
fn bad_gif_headers_are_refused() {
    let src = doc("<w:p/>");
    for bytes in [
        b"GIF88a\x01\0\x02\0".as_slice(),
        b"GIF89a\x01\0\0",
        b"GIF87a\0\0\x01\0",
        b"GIF89a\x01\0\0\0",
    ] {
        let mut edit = inline(P, None);
        if let DocEdit::InsertInlineImage { image_bytes, .. } = &mut edit {
            *image_bytes = bytes.to_vec();
        }
        assert!(matches!(fail(&src, edit), DocxError::InvalidImage(_)));
    }
}

#[test]
fn inline_image_respects_field_boundaries() {
    let field = r#"<w:fldSimple w:instr="DATE"><w:r><w:t>today</w:t></w:r></w:fldSimple>"#;
    let src = doc(&format!("<w:p>{field}</w:p>"));
    assert!(matches!(
        fail(&src, inline(P, Some(2))),
        DocxError::TokenCrossesBoundary { .. }
    ));
    let out = apply(&src, &[inline(P, Some(0)), inline(P, Some(5))]);
    assert!(part(&out, DOC).contains(&format!("</w:drawing></w:r>{field}<w:r><w:drawing>")));
}

fn drawing(kind: &str, inside: &str) -> String {
    format!(
        r#"<w:r><w:drawing><wp:{kind}><wp:extent cx="200" cy="100"/><wp:docPr id="4" x:name="keep" name='old'/><a:graphic>{inside}</a:graphic></wp:{kind}></w:drawing></w:r>"#
    )
}

#[test]
fn replace_one_root_bound_embed_preserves_crop_effects_and_shared_media() {
    let other = drawing("inline", r#"<a:blip r:embed="logo"/>"#);
    let first = drawing(
        "anchor",
        r#"<x:blip r:embed="logo"/><a:blip x:embed="logo" link:embed = 'logo'><a:lum bright="1"/></a:blip><a:srcRect t="7"/><a:blip r:embed="logo"/>"#,
    );
    let src = doc(&format!("<w:p>{first}{other}</w:p>"));
    let out = apply(&src, &[replace(P, 0, Some("A\"&'"))]);
    let xml = part(&out, DOC);
    let id = xml
        .split("link:embed = '")
        .nth(1)
        .unwrap()
        .split('\'')
        .next()
        .unwrap();
    assert_ne!(id, "logo");
    let expected = first
        .replace("link:embed = 'logo'", &format!("link:embed = '{id}'"))
        .replace("name='old'", "name='A&quot;&amp;&apos;'")
        .replace("<wp:docPr ", r#"<wp:docPr descr="A&quot;&amp;&apos;" "#);
    assert!(xml.contains(&format!("{expected}{other}")), "{xml}");
    assert_eq!(part(&out, LOGO), "old");
    assert!(part(&out, RELS).contains("media/logo.png"));
}

#[test]
fn inline_replace_reclaims_old_media_and_keeps_metadata() {
    let src = doc(&format!(
        "<w:p>{}</w:p>",
        drawing("inline", r#"<a:blip r:embed="logo"/>"#)
    ));
    let out = apply(&src, &[replace(P, 0, None)]);
    let xml = part(&out, DOC);
    assert!(xml.contains(r#"<wp:docPr id="4" x:name="keep" name='old'/>"#));
    assert!(!xml.contains("logo"));
    assert!(out.read_part_bytes(LOGO).is_err());
    assert!(!part(&out, RELS).contains("media/logo.png"));
    assert_eq!(
        out.read_part_bytes("word/media/image1.gif").unwrap(),
        b"GIF87a\x01\0\x01\0"
    );
}

#[test]
fn replacement_requires_a_real_embedded_blip() {
    for content in [
        r#"<x:chart r:id="logo"/>"#,
        r#"<a:blip r:link="logo"/>"#,
        r#"<a:blip xmlns:r="urn:other" r:embed="logo"/>"#,
        r#"<x:blip r:embed="logo"/>"#,
    ] {
        let src = doc(&format!("<w:p>{}</w:p>", drawing("inline", content)));
        assert!(matches!(
            fail(&src, replace(P, 0, None)),
            DocxError::InvalidEdit(_)
        ));
    }
}

fn header(edits: Vec<DocEdit>) -> DocEdit {
    DocEdit::EditHeaderFooter {
        section_index: None,
        kind: HeaderFooterKind::Header,
        slot: HeaderFooterSlot::Default,
        edits,
    }
}

#[test]
fn header_and_note_insert_replace_use_local_relationships_and_collect_old_media() {
    let source = doc("<w:p/><w:sectPr/>");
    let operations = |path| vec![inline(path, None), replace(path, 0, Some("new"))];
    let out = apply(
        &source,
        &[
            header(operations("/hdr/p[1]")),
            DocEdit::EditNoteStory {
                kind: NoteKind::Footnote,
                id: 1,
                edits: operations("/footnote/p[1]"),
            },
            inline(P, None),
        ],
    );
    for (file, id) in [("header1", 1), ("footnotes", 2)] {
        let xml = part(&out, &format!("word/{file}.xml"));
        assert!(xml.contains(&format!(r#"<wp:docPr id="{id}" name="new" descr="new"/>"#)));
        assert!(xml.contains(r#"<wp:extent cx="19050" cy="28575"/>"#));
        let rels = part(&out, &format!("word/_rels/{file}.xml.rels"));
        assert_eq!(rels.matches("/image\"").count(), 1);
        assert!(rels.contains(&format!("media/image{}.gif", id * 2)));
        assert!(out
            .read_part_bytes(&format!("word/media/image{}.gif", id * 2 - 1))
            .is_err());
        assert!(out
            .read_part_bytes(&format!("word/media/image{}.gif", id * 2))
            .is_ok());
    }
    assert!(part(&out, DOC).contains(r#"<wp:docPr id="3""#));
    assert!(part(&out, RELS).contains("media/image5.gif"));
    assert!(part(&out, "word/footnotes.xml").contains("<w:footnoteRef/>"));
}

fn textbox(path: &str, wrap: FloatingWrap) -> DocEdit {
    DocEdit::InsertTextbox {
        path: path.into(),
        paragraphs: vec!["Hello & <world>".into(), "One\ttwo".into()],
        width_emu: 914400,
        height_emu: 457200,
        x_emu: -123,
        y_emu: 456,
        wrap,
        fill_color: Some("#ab12cd".into()),
        border_color: Some("123abc".into()),
    }
}

fn delete_box() -> DocEdit {
    DocEdit::DeleteTextbox { target: BOX.into() }
}

#[test]
fn all_box_wraps_roundtrip_and_preserve_created_cell_paths() {
    let cell = "/body/tbl[1]/tr[1]/tc[1]/p[1]";
    let src = doc(r#"<w:tbl><w:tr><w:tc><w:p x:test="keep"/></w:tc></w:tr></w:tbl>"#);
    let wraps = [
        FloatingWrap::default(),
        FloatingWrap::TopAndBottom,
        FloatingWrap::None,
        FloatingWrap::BehindText,
        FloatingWrap::Tight {
            side: WrapSide::Left,
        },
        FloatingWrap::Through {
            side: WrapSide::Largest,
        },
        FloatingWrap::Square {
            side: WrapSide::Right,
        },
    ];
    let edits: Vec<_> = wraps
        .iter()
        .map(|wrap| textbox(cell, wrap.clone()))
        .collect();
    let (bytes, outcome) = src
        .apply_edits_bytes(&edits, &EditOptions::default())
        .unwrap();
    let out = open(bytes);
    assert_eq!(out.textboxes().len(), wraps.len());
    assert_eq!(out.floating_anchors().len(), wraps.len());
    for (i, wrap) in wraps.iter().enumerate() {
        let target = format!("{cell}/txbx[{}]", i + 1);
        let b = &out.textboxes()[i];
        let a = &out.floating_anchors()[i];
        assert_eq!(b.target, target);
        assert_eq!(outcome.created_paths[i], target);
        assert_eq!(a.textbox_target.as_ref(), Some(&target));
        assert_eq!(a.wrap, *wrap);
        assert_eq!(a.behind_doc, i == 3);
        assert_eq!((a.width_emu, a.height_emu), (914400, 457200));
        assert_eq!((a.pos_h_emu, a.pos_v_emu), (-123, 456));
        assert_eq!(
            (a.relative_h.as_str(), a.relative_v.as_str()),
            ("column", "paragraph")
        );
        assert_eq!(b.paragraphs, ["Hello & <world>", "One\ttwo"]);
        assert_eq!(b.fill_color.as_deref(), Some("AB12CD"));
        assert_eq!(b.border_color.as_deref(), Some("123ABC"));
        assert!(b.has_choice && !b.has_fallback);
    }
    let xml = part(&out, DOC);
    assert!(xml.contains(r#"<w:p x:test="keep"><w:r><mc:AlternateContent xmlns:mc="#));
    assert!(!xml.contains("Fallback"));
    assert_eq!(
        xml.matches(r#"<mc:Choice Requires="wps"><w:drawing><wp:anchor"#)
            .count(),
        wraps.len()
    );
    assert_eq!(xml.matches("<wp:lineTo ").count(), 8);
    assert!(xml.contains(r#"<wp:wrapTight wrapText="left"><wp:wrapPolygon edited="0">"#));
    assert!(xml.contains(r#"<wp:wrapThrough wrapText="largest">"#));
    let changed = apply(
        &out,
        &[DocEdit::SetTextboxText {
            target: outcome.created_paths[2].clone(),
            paragraphs: vec!["changed".into()],
        }],
    );
    assert_eq!(changed.textboxes()[2].paragraphs, ["changed"]);
}

#[test]
fn new_box_is_invisible_to_image_drawing_indices() {
    let src = doc("<w:p/>");
    let out = apply(
        &src,
        &[
            textbox(P, FloatingWrap::default()),
            inline(P, None),
            replace(P, 0, None),
        ],
    );
    assert!(part(&out, DOC).contains(r#"<wp:docPr id="2""#));
    assert_eq!(out.textboxes()[0].target, BOX);
    let out = apply(&out, &[delete_box()]);
    assert!(!part(&out, DOC).contains("AlternateContent"));
    assert!(part(&out, DOC).contains("wp:inline"));
    assert!(out.read_part_bytes("word/media/image2.gif").is_ok());
}

#[test]
fn box_values_and_story_allowlist_are_validated() {
    let src = doc("<w:p/>");
    let fresh = || textbox(P, FloatingWrap::default());
    for i in 0..8 {
        let mut edit = fresh();
        if let DocEdit::InsertTextbox {
            width_emu,
            height_emu,
            x_emu,
            y_emu,
            fill_color,
            border_color,
            paragraphs,
            wrap,
            ..
        } = &mut edit
        {
            match i {
                0 => *width_emu = 0,
                1 => *height_emu = 27_273_042_316_901,
                2 => *x_emu = i64::from(i32::MIN) - 1,
                3 => *y_emu = i64::from(i32::MAX) + 1,
                4 => *fill_color = Some("fff".into()),
                5 => *border_color = Some("GGGGGG".into()),
                6 => *wrap = FloatingWrap::Other("wrapCustom".into()),
                _ => paragraphs.push("\0".into()),
            }
        }
        fail(&src, edit);
    }
    for edit in [fresh(), delete_box(), delete_equation(1)] {
        assert!(matches!(
            fail(&src, header(vec![edit])),
            DocxError::InvalidEdit(_)
        ));
    }
}

fn shape(dml: bool, text: &str) -> String {
    let content = format!("<w:txbxContent><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:txbxContent>");
    if dml {
        format!("<wps:wsp><wps:txbx>{content}</wps:txbx></wps:wsp>")
    } else {
        format!("<v:shape><v:textbox>{content}</v:textbox></v:shape>")
    }
}

fn paired(dml: &str, vml: &str) -> String {
    format!(
        r#"<mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:anchor><a:graphic><a:graphicData><x:group>{dml}</x:group></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice><mc:Fallback><w:pict>{vml}</w:pict></mc:Fallback></mc:AlternateContent>"#
    )
}

const VML_IMAGE: &str = r#"<v:shape><v:imagedata r:id="logo"/></v:shape>"#;
const DML_IMAGE: &str = r#"<x:pic><a:blip r:embed="logo"/></x:pic>"#;

#[test]
fn paired_box_edit_then_delete_only_its_two_shapes() {
    let dml = shape(true, "second") + DML_IMAGE;
    let vml = shape(false, "second-vml") + VML_IMAGE;
    let group = paired(
        &(shape(true, "first") + &dml),
        &(shape(false, "first-vml") + &vml),
    );
    let src = doc(&format!("<w:p><w:r>{group}</w:r></w:p>"));
    let changed = apply(
        &src,
        &[DocEdit::SetTextboxText {
            target: BOX.into(),
            paragraphs: vec!["changed".into()],
        }],
    );
    assert_eq!(part(&changed, DOC).matches("changed").count(), 2);
    let out = apply(&changed, &[delete_box()]);
    assert!(part(&out, DOC).contains(&paired(&dml, &vml)));
    assert_eq!(out.textboxes().len(), 1);
    assert_eq!(out.textboxes()[0].paragraphs, ["second"]);
    let out = apply(&out, &[delete_box()]);
    assert!(part(&out, DOC).contains(&paired(DML_IMAGE, VML_IMAGE)));
    assert!(part(&out, RELS).contains("media/logo.png"));
    assert_eq!(part(&out, LOGO), "old");
}

#[test]
fn shared_pict_and_drawing_keep_their_siblings() {
    for (tag, dml, image) in [("pict", false, VML_IMAGE), ("drawing", true, DML_IMAGE)] {
        let keep = shape(dml, "keep") + image;
        let body = format!(
            "<w:p><w:r><w:{tag}>{}{keep}</w:{tag}></w:r></w:p>",
            shape(dml, "remove")
        );
        let out = apply(&doc(&body), &[delete_box()]);
        assert!(part(&out, DOC).contains(&format!("<w:{tag}>{keep}</w:{tag}>")));
        assert_eq!(out.textboxes()[0].paragraphs, ["keep"]);
        assert_eq!(part(&out, LOGO), "old");
    }
}

#[test]
fn sole_box_reclaims_inner_image_and_outer_container() {
    let inner =
        shape(true, "text").replace("</w:p>", &format!("{}</w:p>", drawing("inline", DML_IMAGE)));
    for container in [
        paired(&inner, &shape(false, "vml")),
        format!("<w:drawing>{inner}</w:drawing>"),
        format!(
            "<w:pict>{}</w:pict>",
            shape(false, "vml").replace("<v:textbox>", r#"<v:imagedata r:id="logo"/><v:textbox>"#)
        ),
    ] {
        let src = doc(&format!("<w:p><w:r>{container}<w:t>keep</w:t></w:r></w:p>"));
        let out = apply(&src, &[delete_box()]);
        assert!(part(&out, DOC).contains("<w:p><w:r><w:t>keep</w:t></w:r></w:p>"));
        assert!(out.read_part_bytes(LOGO).is_err());
        assert!(!part(&out, RELS).contains("media/logo.png"));
    }
}

fn delete_equation(index: usize) -> DocEdit {
    DocEdit::DeleteEquation {
        target: format!("{P}/math[{index}]"),
    }
}

const MATH: &str = "<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>";
const PROPS: &str = r#"<m:oMathParaPr><m:jc m:val="center"/></m:oMathParaPr>"#;

#[test]
fn delete_inline_and_last_display_equations() {
    let other = MATH.replace('x', "y");
    let src = doc(&format!(
        "<w:p>{MATH}<m:oMathPara>{PROPS}{MATH}{other}</m:oMathPara></w:p>"
    ));
    let out = apply(&src, &[delete_equation(2), delete_equation(1)]);
    assert!(part(&out, DOC).contains(&format!(
        "<w:p><m:oMathPara>{PROPS}{other}</m:oMathPara></w:p>"
    )));
    assert_eq!(out.equations()[0].latex, "y");
    let out = apply(&out, &[delete_equation(1)]);
    assert!(out.equations().is_empty());
    assert!(part(&out, DOC).contains("<w:p></w:p>"));
    assert!(matches!(
        fail(&out, delete_equation(1)),
        DocxError::TargetNotFound(_)
    ));
}

#[test]
fn display_sibling_markers_and_bom_survive() {
    for marker in [
        r#"<w:bookmarkStart w:id="1" w:name="here"/><w:bookmarkEnd w:id="1"/>"#,
        r#"<w:commentRangeStart w:id="0"/>"#,
    ] {
        let src = doc(&format!(
            "<w:p><m:oMathPara>{PROPS}{MATH}{marker}</m:oMathPara></w:p>"
        ));
        let out = apply(&src, &[delete_equation(1)]);
        let xml = part(&out, DOC);
        assert!(xml.starts_with('\u{feff}'));
        assert_eq!(xml, part(&src, DOC).replace(MATH, ""));
    }
}

#[cfg(feature = "serde")]
mod serde_shape {
    use super::*;
    use serde::de::value::{Error, MapDeserializer, SeqDeserializer};
    use serde::de::{Deserialize, Deserializer, IntoDeserializer, Visitor};

    /// A JSON-like value: `serde_json` is not a dependency of this crate.
    enum Json {
        Str(&'static str),
        Int(i32),
        Array(Vec<Json>),
        Object(Vec<(&'static str, Json)>),
    }

    impl<'de> IntoDeserializer<'de, Error> for Json {
        type Deserializer = Self;
        fn into_deserializer(self) -> Self {
            self
        }
    }

    impl<'de> Deserializer<'de> for Json {
        type Error = Error;
        fn deserialize_any<V: Visitor<'de>>(self, visitor: V) -> Result<V::Value, Error> {
            match self {
                Json::Int(i) => visitor.visit_i32(i),
                Json::Str(text) => visitor.visit_str(text),
                Json::Array(items) => visitor.visit_seq(SeqDeserializer::new(items.into_iter())),
                Json::Object(fields) => visitor.visit_map(MapDeserializer::new(fields.into_iter())),
            }
        }
        serde::forward_to_deserialize_any! {
            bool i8 i16 i32 i64 i128 u8 u16 u32 u64 u128 f32 f64 char str string bytes byte_buf
            option unit unit_struct newtype_struct seq tuple tuple_struct map struct enum
            identifier ignored_any
        }
    }

    #[test]
    fn omitted_wrap_defaults_to_square_both_sides() {
        use Json::{Array, Int, Object, Str};
        let input = Object(vec![
            ("op", Str("insert_textbox")),
            ("path", Str(P)),
            ("paragraphs", Array(vec![Str("hi")])),
            ("width_emu", Int(200)),
            ("height_emu", Int(100)),
            ("x_emu", Int(-1)),
            ("y_emu", Int(2)),
        ]);
        let edit = DocEdit::deserialize(input).unwrap();
        assert!(matches!(
            edit,
            DocEdit::InsertTextbox {
                wrap: FloatingWrap::Square {
                    side: WrapSide::BothSides
                },
                ..
            }
        ));
    }
}
