//! v0.8.0 equations (OMML read as a tree and as LaTeX, inserted and replaced from LaTeX) and
//! symbol-font characters (<w:sym>) read as the Unicode characters they show.

use bitefoundry_docx::{
    latex_to_omml, map_sym, nodes_to_latex, nodes_to_omml, omml_to_latex, parse_latex, BodyBlock,
    DocEdit, DocxDocument, DocxError, EditOptions, MathNode, ProtectionKind, StyledRunInput,
};
use bitefoundry_opc::{OpcConfig, OpcPackage};

const DOC: &str = "word/document.xml";
const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const W: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
const M: &str = r#"xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math""#;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RELS_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml";

/// A package whose <w:document> declares namespaces and holds body; settings is the inside of
/// its <w:settings>, extra the parts added to it.
fn package(namespaces: &str, body: &str, settings: &str, extra: &[(&str, &str)]) -> Vec<u8> {
    let types = format!(
        r#"{HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="sigs" ContentType="application/vnd.openxmlformats-package.digital-signature-origin"/><Override PartName="/word/document.xml" ContentType="{CT}.document.main+xml"/><Override PartName="/word/settings.xml" ContentType="{CT}.settings+xml"/></Types>"#
    );
    let root = format!(
        r#"{HEAD}<Relationships xmlns="{RELS_NS}"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>"#
    );
    let rels = format!(
        r#"{HEAD}<Relationships xmlns="{RELS_NS}"><Relationship Id="rId1" Type="{REL}/settings" Target="settings.xml"/></Relationships>"#
    );
    let main = format!("{HEAD}<w:document {namespaces}><w:body>{body}</w:body></w:document>");
    let settings = format!("{HEAD}<w:settings {W}>{settings}</w:settings>");
    let mut parts: Vec<(&str, &[u8])> = vec![
        ("[Content_Types].xml", types.as_bytes()),
        ("_rels/.rels", root.as_bytes()),
        ("word/_rels/document.xml.rels", rels.as_bytes()),
        (DOC, main.as_bytes()),
        ("word/settings.xml", settings.as_bytes()),
    ];
    parts.extend(extra.iter().map(|(name, data)| (*name, data.as_bytes())));
    let package = OpcPackage::create(&parts).unwrap();
    package.source_bytes().to_vec()
}

fn open(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

/// A document that declares the math namespace.
fn doc(body: &str) -> DocxDocument {
    open(package(&format!("{W} {M}"), body, "", &[]))
}

/// A document that declares WordprocessingML only.
fn plain_doc(body: &str) -> DocxDocument {
    open(package(W, body, "", &[]))
}

fn try_apply(doc: &DocxDocument, edits: &[DocEdit]) -> Result<Vec<u8>, DocxError> {
    Ok(doc.apply_edits_bytes(edits, &EditOptions::default())?.0)
}

fn main_xml(bytes: &[u8]) -> String {
    let package = OpcPackage::from_bytes(bytes.to_vec(), OpcConfig::default()).unwrap();
    String::from_utf8(package.read_part(DOC).unwrap()).unwrap()
}

fn para(text: &str) -> String {
    format!("<w:p><w:r><w:t>{text}</w:t></w:r></w:p>")
}

fn body_text(doc: &DocxDocument) -> Vec<String> {
    let text = |b: &BodyBlock| match b {
        BodyBlock::Paragraph(p) => Some(p.text.clone()),
        BodyBlock::Table(_) => None,
    };
    doc.blocks().iter().filter_map(text).collect()
}

fn insert(path: &str, latex: &str, display: bool) -> DocEdit {
    DocEdit::InsertEquation {
        path: path.to_string(),
        latex: latex.to_string(),
        display,
    }
}

fn set(target: &str, latex: &str) -> DocEdit {
    DocEdit::SetEquation {
        target: target.to_string(),
        latex: latex.to_string(),
    }
}

fn set_text(path: &str, text: &str) -> DocEdit {
    DocEdit::SetParagraph {
        path: path.to_string(),
        runs: vec![StyledRunInput {
            text: text.to_string(),
            ..StyledRunInput::default()
        }],
        align: None,
        spacing: None,
        indent: None,
        page_break_before: None,
        edit_hyperlinks: false,
        preserve_base_style: false,
    }
}

fn run(text: &str) -> MathNode {
    MathNode::Run(text.to_string())
}

fn runs(text: &str) -> Vec<MathNode> {
    vec![run(text)]
}

// ---- LaTeX, OMML and back ----

/// The five equations of the slice: as written, and as the library writes them back.
const EQUATIONS: [(&str, &str); 5] = [
    (
        r"x = \frac{-b \pm \sqrt{b^2 - 4ac}}{2a}",
        r"x=\frac{-b\pm\sqrt{b^2-4ac}}{2a}",
    ),
    (r"\sum_{i=1}^{n} x_i^2", r"\sum_{i=1}^{n} x_i^2"),
    (
        r"\int_{0}^{\infty} e^{-x} dx",
        r"\int_{0}^{\infty} e^{-x}dx",
    ),
    (r"\left(\frac{a}{b}\right)", r"\left(\frac{a}{b}\right)"),
    (
        r"\begin{pmatrix} a & b \\ c & d \end{pmatrix}",
        r"\begin{pmatrix}a & b \\ c & d\end{pmatrix}",
    ),
];

#[test]
fn latex_is_read_into_the_expected_trees() {
    let quadratic = parse_latex(EQUATIONS[0].0).unwrap();
    let root = MathNode::Sqrt {
        degree: None,
        body: vec![
            MathNode::Sup {
                base: runs("b"),
                sup: runs("2"),
            },
            run("-4ac"),
        ],
    };
    let fraction = MathNode::Frac {
        num: vec![run("-b±"), root],
        den: runs("2a"),
    };
    assert_eq!(quadratic, vec![run("x="), fraction]);

    let sum = parse_latex(EQUATIONS[1].0).unwrap();
    let square = MathNode::SubSup {
        base: runs("x"),
        sub: runs("i"),
        sup: runs("2"),
    };
    let expected = MathNode::Nary {
        op: "∑".into(),
        sub: Some(runs("i=1")),
        sup: Some(runs("n")),
        body: vec![square],
    };
    assert_eq!(sum, vec![expected]);

    let integral = parse_latex(EQUATIONS[2].0).unwrap();
    let power = MathNode::Sup {
        base: runs("e"),
        sup: runs("-x"),
    };
    let expected = MathNode::Nary {
        op: "∫".into(),
        sub: Some(runs("0")),
        sup: Some(runs("∞")),
        body: vec![power, run("dx")],
    };
    assert_eq!(integral, vec![expected]);

    let fenced = parse_latex(EQUATIONS[3].0).unwrap();
    let expected = MathNode::Delim {
        open: "(".into(),
        close: ")".into(),
        inner: vec![MathNode::Frac {
            num: runs("a"),
            den: runs("b"),
        }],
    };
    assert_eq!(fenced, vec![expected]);

    let matrix = parse_latex(EQUATIONS[4].0).unwrap();
    let rows = vec![vec![runs("a"), runs("b")], vec![runs("c"), runs("d")]];
    let expected = MathNode::Delim {
        open: "(".into(),
        close: ")".into(),
        inner: vec![MathNode::Matrix { rows }],
    };
    assert_eq!(matrix, vec![expected]);
}

#[test]
fn equations_round_trip_through_omml_and_a_document() {
    for (latex, canonical) in EQUATIONS {
        let nodes = parse_latex(latex).unwrap();
        let omml = latex_to_omml(latex, false).unwrap();
        assert_eq!(omml, nodes_to_omml(&nodes, false));
        assert_eq!(omml_to_latex(&omml).unwrap(), canonical, "{latex}");

        let body = format!(
            "{}<w:p><w:r><w:t>see </w:t></w:r>{omml}</w:p>",
            para("intro")
        );
        let doc = doc(&body);
        let [eq] = doc.equations() else {
            panic!("{latex}: {} equations", doc.equations().len());
        };
        assert_eq!(eq.nodes, nodes, "{latex}");
        assert_eq!(eq.latex, canonical, "{latex}");
        assert_eq!(parse_latex(&eq.latex).unwrap(), nodes, "{latex}");
        assert_eq!(
            (
                eq.target.as_str(),
                eq.para_path.as_str(),
                eq.index,
                eq.display
            ),
            ("/body/p[2]/math[1]", "/body/p[2]", 0, false)
        );
        // an equation is not part of the paragraph's text
        assert_eq!(body_text(&doc), ["intro", "see "]);
    }
}

#[test]
fn omml_is_written_the_way_word_writes_it() {
    let omml = |latex: &str| latex_to_omml(latex, false).unwrap();
    assert_eq!(
        omml("x^2"),
        r#"<m:oMath><m:sSup><m:e><m:r><m:t xml:space="preserve">x</m:t></m:r></m:e><m:sup><m:r><m:t xml:space="preserve">2</m:t></m:r></m:sup></m:sSup></m:oMath>"#
    );
    let t = |text: &str| format!(r#"<m:r><m:t xml:space="preserve">{text}</m:t></m:r>"#);
    assert_eq!(
        omml(r"\frac{a}{b}"),
        format!(
            "<m:oMath><m:f><m:num>{}</m:num><m:den>{}</m:den></m:f></m:oMath>",
            t("a"),
            t("b")
        )
    );
    assert_eq!(
        omml(r"\sqrt{x}"),
        format!(
            r#"<m:oMath><m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>{}</m:e></m:rad></m:oMath>"#,
            t("x")
        )
    );
    assert_eq!(
        omml(r"\sqrt[3]{x}"),
        format!(
            "<m:oMath><m:rad><m:deg>{}</m:deg><m:e>{}</m:e></m:rad></m:oMath>",
            t("3"),
            t("x")
        )
    );
    assert_eq!(
        omml(r"\prod_{k} k"),
        format!(
            r#"<m:oMath><m:nary><m:naryPr><m:chr m:val="∏"/><m:limLoc m:val="undOvr"/><m:supHide m:val="1"/></m:naryPr><m:sub>{}</m:sub><m:sup/><m:e>{}</m:e></m:nary></m:oMath>"#,
            t("k"),
            t("k")
        )
    );
    assert_eq!(
        omml(r"\left[x\right]"),
        format!(
            r#"<m:oMath><m:d><m:dPr><m:begChr m:val="["/><m:endChr m:val="]"/></m:dPr><m:e>{}</m:e></m:d></m:oMath>"#,
            t("x")
        )
    );
    let matrix = omml(r"\begin{bmatrix} 1 & 0 \\ 0 & 1 \end{bmatrix}");
    assert!(matrix.starts_with(r#"<m:oMath><m:d><m:dPr><m:begChr m:val="["/><m:endChr m:val="]"/></m:dPr><m:e><m:m><m:mPr>"#));
    assert!(matrix.contains(r#"<m:count m:val="2"/>"#));
    assert_eq!(matrix.matches("<m:mr>").count(), 2);
    assert_eq!(matrix.matches("<m:e>").count(), 5);

    // markup characters are escaped, and a display equation gets its own paragraph element
    assert_eq!(
        latex_to_omml("a<b", true).unwrap(),
        format!(
            "<m:oMathPara><m:oMath>{}</m:oMath></m:oMathPara>",
            t("a&lt;b")
        )
    );
}

#[test]
fn the_rest_of_the_subset_round_trips() {
    for latex in [
        r"\alpha+\beta\leq\gamma",
        r"\sqrt[3]{x+1}",
        r"a_i",
        r"x_i^2",
        r"{ab}^{cd}",
        r"{x^2}^3",
        r"\left[a+b\right]^2",
        r"\left\{x\right.",
        r"\begin{matrix}1 & 2 \\ 3 & 4\end{matrix}",
        r"\begin{bmatrix}\frac{1}{2} & 0 \\ 0 & \sqrt{2}\end{bmatrix}",
        r"\prod_{k=1}^{n} k",
        r"\int f\left(x\right)dx",
        r"\{a\_b\}\ \&",
        r"\pi r^2",
        r"\frac{\partial f}{\partial x}",
    ] {
        let nodes = parse_latex(latex).unwrap();
        assert_eq!(nodes_to_latex(&nodes), latex);
        let back = omml_to_latex(&latex_to_omml(latex, true).unwrap()).unwrap();
        assert_eq!(back, latex);
    }
    // other spellings of the same thing are read into the same tree
    let same = |a: &str, b: &str| assert_eq!(parse_latex(a).unwrap(), parse_latex(b).unwrap());
    same(r"x^{2}", "x^2");
    same(r"x^2_i", "x_i^2");
    same(r"\sum^{n}_{i=1} x", r"\sum_{i=1}^{n} x");
    same(r"\dfrac ab", r"\frac{a}{b}");
    same(r"\le", r"\leq");
    same(r"\sin x", "sinx");
    same(r"a \, b", r"a\ b");
    same(
        r"\begin{matrix} a \\ b \\ \end{matrix}",
        r"\begin{matrix}a \\ b\end{matrix}",
    );
}

#[test]
fn latex_outside_the_subset_is_refused() {
    for latex in [
        "",
        "   ",
        r"\frac{a}{b",
        r"\frac{a}",
        r"\frac",
        "a}",
        "x^",
        "^2",
        "x^2^3",
        "x_1_2",
        r"\sqrt[3",
        r"\left(a",
        r"a\right)",
        r"\left a\right)",
        r"\begin{pmatrix} a & b",
        r"\begin{pmatrix} a \end{bmatrix}",
        r"\begin{align} a \end{align}",
        r"a & b",
        r"a \\ b",
        r"\end{matrix}",
        r"\unknowncommand",
        r"\text{a{b}}",
    ] {
        let err = parse_latex(latex).unwrap_err();
        assert!(matches!(err, DocxError::InvalidEdit(_)), "{latex:?}: {err}");
        assert!(latex_to_omml(latex, false).is_err());
    }
}

// ---- equations of a document ----

/// An equation as Word writes one: run and control properties, and a function, which is
/// outside the supported set.
const WORD_EQ: &str = r#"<m:oMath><m:r><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr><m:t>y=</m:t></m:r><m:f><m:fPr><m:ctrlPr><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/><w:i/></w:rPr></m:ctrlPr></m:fPr><m:num><m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t>1</m:t></m:r></m:num><m:den><m:func><m:funcPr><m:ctrlPr><w:rPr><w:i/></w:rPr></m:ctrlPr></m:funcPr><m:fName><m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t>sin</m:t></m:r></m:fName><m:e><m:r><m:t>&#x3B8;</m:t></m:r></m:e></m:func></m:den></m:f></m:oMath>"#;

#[test]
fn equations_written_by_word_are_read() {
    let display = r#"<m:oMathPara><m:oMathParaPr><m:jc m:val="center"/></m:oMathParaPr><m:oMath><m:rad><m:radPr><m:ctrlPr/></m:radPr><m:deg><m:r><m:t>3</m:t></m:r></m:deg><m:e><m:r><m:t>x</m:t></m:r><m:r><m:t>+1</m:t></m:r></m:e></m:rad></m:oMath><m:oMath><m:nary><m:naryPr><m:chr m:val="&#x2211;"/><m:supHide m:val="1"/></m:naryPr><m:sub><m:r><m:t>k</m:t></m:r></m:sub><m:sup/><m:e><m:d><m:dPr><m:begChr m:val="["/><m:endChr m:val=""/></m:dPr><m:e><m:r><m:t>a</m:t></m:r></m:e><m:e><m:r><m:t>b</m:t></m:r></m:e></m:d></m:e></m:nary></m:oMath></m:oMathPara>"#;
    let cell = "<w:tbl><w:tr><w:tc><w:p><m:oMath><m:r><m:t>z</m:t></m:r></m:oMath><m:oMath/></w:p></w:tc></w:tr></w:tbl>";
    // math inside a text box belongs to no body paragraph
    let boxed = r#"<w:p><w:r><w:pict><w:txbxContent><w:p><m:oMath><m:r><m:t>q</m:t></m:r></m:oMath></w:p></w:txbxContent></w:pict></w:r></w:p>"#;
    let body = format!("<w:p><w:r><w:t>a </w:t></w:r>{WORD_EQ}<w:r><w:t> b</w:t></w:r></w:p><w:p>{display}</w:p>{cell}{boxed}");
    let doc = doc(&body);
    let found: Vec<_> = doc
        .equations()
        .iter()
        .map(|e| (e.target.as_str(), e.display, e.latex.as_str()))
        .collect();
    assert_eq!(
        found,
        [
            ("/body/p[1]/math[1]", false, r"y=\frac{1}{\text{sinθ}}"),
            ("/body/p[2]/math[1]", true, r"\sqrt[3]{x+1}"),
            ("/body/p[2]/math[2]", true, r"\sum_{k} \left[a|b\right."),
            ("/body/tbl[1]/tr[1]/tc[1]/p[1]/math[1]", false, "z"),
            ("/body/tbl[1]/tr[1]/tc[1]/p[1]/math[2]", false, ""),
        ]
    );
    let first = &doc.equations()[0];
    let fraction = MathNode::Frac {
        num: runs("1"),
        den: vec![MathNode::Raw("sinθ".into())],
    };
    assert_eq!(first.nodes, vec![run("y="), fraction]);
    assert_eq!(doc.equations()[2].index, 1);
    assert_eq!(body_text(&doc), ["a  b", "", ""]);
    // a document without math has no equations
    assert!(plain_doc(&para("text")).equations().is_empty());
}

#[test]
fn an_equation_no_edit_names_stays_byte_identical() {
    let second = "<m:oMath><m:r><m:t>a</m:t></m:r></m:oMath>";
    let tail = r#"<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve"> tail</w:t></w:r>"#;
    let body =
        format!("<w:p>{WORD_EQ}</w:p><w:p><w:r><w:t>second </w:t></w:r>{second}{tail}</w:p>");
    let doc = doc(&body);
    assert_eq!(doc.equations().len(), 2);

    // text of the other paragraph is edited
    let edited = try_apply(&doc, &[set_text("/body/p[2]", "changed ")]).unwrap();
    let xml = main_xml(&edited);
    assert!(xml.contains(&format!("<w:p>{WORD_EQ}</w:p>")));
    assert_eq!(open(edited).equations()[0], doc.equations()[0]);

    // an equation is added to the other paragraph
    let added = try_apply(&doc, &[insert("/body/p[2]", r"\frac{1}{2}", false)]).unwrap();
    let xml = main_xml(&added);
    assert!(xml.contains(&format!("<w:p>{WORD_EQ}</w:p>")));
    let new = latex_to_omml(r"\frac{1}{2}", false).unwrap();
    assert!(xml.contains(&format!(
        "<w:r><w:t>second </w:t></w:r>{second}{tail}{new}</w:p>"
    )));
    let reopened = open(added);
    assert_eq!(reopened.equations()[0], doc.equations()[0]);
    assert_eq!(reopened.equations()[2].target, "/body/p[2]/math[2]");
    assert_eq!(reopened.equations()[2].latex, r"\frac{1}{2}");

    // the equation of the other paragraph is replaced: what stands beside it stays too
    let replaced = try_apply(&doc, &[set("/body/p[2]/math[1]", "b^2")]).unwrap();
    let xml = main_xml(&replaced);
    assert!(xml.contains(&format!("<w:p>{WORD_EQ}</w:p>")));
    let new = latex_to_omml("b^2", false).unwrap();
    assert!(xml.contains(&format!(
        "<w:p><w:r><w:t>second </w:t></w:r>{new}{tail}</w:p>"
    )));
    assert_eq!(
        xml.len(),
        main_xml(doc.source_bytes()).len() - second.len() + new.len()
    );
}

#[test]
fn insert_equation_declares_the_math_namespace_once() {
    let body = format!(
        "{}<w:p/><w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>",
        para("Area: ")
    );
    let doc = plain_doc(&body);
    assert!(!main_xml(doc.source_bytes()).contains("xmlns:m"));

    let edits = [
        insert("/body/p[1]", r"\pi r^2", false),
        insert("/body/p[2]", r"\sum_{i=1}^{n} i", true),
        insert("/body/tbl[1]/tr[1]/tc[1]/p[1]", "x", false),
    ];
    let (bytes, outcome) = doc
        .apply_edits_bytes(&edits, &EditOptions::default())
        .unwrap();
    assert_eq!(outcome.applied, 3);
    let xml = main_xml(&bytes);
    assert_eq!(xml.matches("xmlns:m=").count(), 1);
    assert!(xml.contains(&format!("<w:document {W} {M}><w:body>")));
    let inline = latex_to_omml(r"\pi r^2", false).unwrap();
    assert!(xml.contains(&format!("<w:p><w:r><w:t>Area: </w:t></w:r>{inline}</w:p>")));
    let display = latex_to_omml(r"\sum_{i=1}^{n} i", true).unwrap();
    assert!(display.starts_with("<m:oMathPara><m:oMath>"));
    assert!(xml.contains(&format!("<w:p>{display}</w:p>")));

    let reopened = open(bytes);
    let found: Vec<_> = reopened
        .equations()
        .iter()
        .map(|e| (e.target.as_str(), e.display, e.latex.as_str()))
        .collect();
    assert_eq!(
        found,
        [
            ("/body/p[1]/math[1]", false, r"\pi r^2"),
            ("/body/p[2]/math[1]", true, r"\sum_{i=1}^{n} i"),
            ("/body/tbl[1]/tr[1]/tc[1]/p[1]/math[1]", false, "x"),
        ]
    );
    assert_eq!(body_text(&reopened), ["Area: ", ""]);

    // a document that declares it already is left with its one declaration
    let declared = self::doc(&para("a"));
    let xml = main_xml(&try_apply(&declared, &[insert("/body/p[1]", "x", false)]).unwrap());
    assert_eq!(xml.matches("xmlns:m=").count(), 1);
}

#[test]
fn bad_equation_edits_change_nothing() {
    let doc = plain_doc(&format!(
        "{}<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>",
        para("a")
    ));
    // malformed LaTeX refuses the whole batch, also behind an edit that would have applied
    for latex in [r"\frac{a}{b", r"\frac{a}", "x^", r"\nope", ""] {
        let edits = [
            set_text("/body/p[1]", "b"),
            insert("/body/p[1]", latex, false),
        ];
        let err = try_apply(&doc, &edits).unwrap_err();
        assert!(matches!(err, DocxError::InvalidEdit(_)), "{latex:?}: {err}");
        let err = try_apply(&doc, &[set("/body/p[1]/math[1]", latex)]).unwrap_err();
        assert!(matches!(err, DocxError::InvalidEdit(_)), "{latex:?}: {err}");
    }
    let err = try_apply(&doc, &[insert("/body/p[1]", "x\u{1}", false)]).unwrap_err();
    assert!(matches!(err, DocxError::InvalidEdit(_)));

    let err = try_apply(&doc, &[insert("/body/p[9]", "x", false)]).unwrap_err();
    assert!(matches!(err, DocxError::TargetNotFound(_)));
    let err = try_apply(&doc, &[insert("/body/tbl[1]", "x", false)]).unwrap_err();
    assert!(matches!(err, DocxError::InvalidEdit(_)));
    for target in ["/body/p[1]/math[1]", "/body/p[1]", "math[1]"] {
        let err = try_apply(&doc, &[set(target, "x")]).unwrap_err();
        assert!(matches!(err, DocxError::TargetNotFound(_)), "{target}");
    }
}

#[test]
fn set_equation_replaces_the_one_it_names() {
    let eq = |text: &str| format!("<m:oMath><m:r><m:t>{text}</m:t></m:r></m:oMath>");
    let props = r#"<m:oMathParaPr><m:jc m:val="left"/></m:oMathParaPr>"#;
    let body = format!(
        "<w:p>{}<w:r><w:t>, </w:t></w:r>{}</w:p><w:p><m:oMathPara>{props}{}</m:oMathPara></w:p>",
        eq("a"),
        eq("b"),
        eq("c")
    );
    let doc = doc(&body);
    let edits = [
        set("/body/p[1]/math[2]", r"\sqrt{b}"),
        set(" /body/p[2]/math[1] ", r"\left[c\right]"),
    ];
    let bytes = try_apply(&doc, &edits).unwrap();
    let xml = main_xml(&bytes);
    let (root, fenced) = (
        latex_to_omml(r"\sqrt{b}", false).unwrap(),
        latex_to_omml(r"\left[c\right]", false).unwrap(),
    );
    assert!(xml.contains(&format!(
        "<w:p>{}<w:r><w:t>, </w:t></w:r>{root}</w:p>",
        eq("a")
    )));
    assert!(xml.contains(&format!(
        "<w:p><m:oMathPara>{props}{fenced}</m:oMathPara></w:p>"
    )));

    let reopened = open(bytes);
    let found: Vec<_> = reopened
        .equations()
        .iter()
        .map(|e| (e.display, e.latex.as_str()))
        .collect();
    assert_eq!(
        found,
        [
            (false, "a"),
            (false, r"\sqrt{b}"),
            (true, r"\left[c\right]")
        ]
    );
}

#[test]
fn equation_edits_follow_protection_and_signatures() {
    let eq = "<w:p><m:oMath><m:r><m:t>a</m:t></m:r></m:oMath></w:p>";
    let read_only = r#"<w:documentProtection w:edit="readOnly" w:enforcement="1"/>"#;
    let protected = open(package(&format!("{W} {M}"), eq, read_only, &[]));
    for edit in [
        insert("/body/p[1]", "x", false),
        set("/body/p[1]/math[1]", "x"),
    ] {
        let err = try_apply(&protected, std::slice::from_ref(&edit)).unwrap_err();
        let kind = ProtectionKind::ReadOnly;
        assert!(matches!(err, DocxError::ProtectedDocument { kind: k, .. } if k == kind));
        let forced = EditOptions {
            force_unprotect: true,
            ..EditOptions::default()
        };
        let (bytes, _) = protected.apply_edits_bytes(&[edit], &forced).unwrap();
        assert!(open(bytes).equations().iter().any(|e| e.latex == "x"));
    }

    let signed = open(package(
        &format!("{W} {M}"),
        eq,
        "",
        &[("_xmlsignatures/origin.sigs", "")],
    ));
    assert!(signed.outline().digitally_signed);
    assert!(try_apply(&signed, &[set("/body/p[1]/math[1]", "x")]).is_err());
    let strip = EditOptions {
        strip_signatures: true,
        ..EditOptions::default()
    };
    let (bytes, outcome) = signed
        .apply_edits_bytes(&[set("/body/p[1]/math[1]", "x")], &strip)
        .unwrap();
    assert!(outcome.signature_stripped);
    assert_eq!(open(bytes).equations()[0].latex, "x");
}

// ---- symbol-font characters ----

fn sym(font: &str, code: &str) -> String {
    format!(r#"<w:sym w:font="{font}" w:char="{code}"/>"#)
}

#[test]
fn map_sym_reads_the_three_fonts() {
    let symbol = [
        ("F0B1", '±'),
        ("F061", 'α'),
        ("F0B4", '×'),
        ("41", 'Α'),
        ("57", 'Ω'),
        ("7A", 'ζ'),
        ("A3", '≤'),
        ("A5", '∞'),
        ("AB", '↔'),
        ("AC", '←'),
        ("AD", '↑'),
        ("AE", '→'),
        ("AF", '↓'),
        ("B0", '°'),
        ("B3", '≥'),
        ("B5", '∝'),
        ("B6", '∂'),
        ("B7", '•'),
        ("B8", '÷'),
        ("B9", '≠'),
        ("BA", '≡'),
        ("BB", '≈'),
        ("BC", '…'),
        ("C4", '⊗'),
        ("C5", '⊕'),
        ("C6", '∅'),
        ("C7", '∩'),
        ("C8", '∪'),
        ("CE", '∈'),
        ("CF", '∉'),
        ("D0", '∠'),
        ("D1", '∇'),
        ("D5", '∏'),
        ("D6", '√'),
        ("D7", '⋅'),
        ("DB", '⇔'),
        ("DC", '⇐'),
        ("DE", '⇒'),
        ("E5", '∑'),
        ("F2", '∫'),
        ("20", ' '),
    ];
    for (code, expected) in symbol {
        assert_eq!(map_sym("Symbol", code), Some(expected), "Symbol {code}");
    }
    let wingdings = [
        ("F0FE", '☑'),
        ("F0FC", '✓'),
        ("F0E8", '➔'),
        ("21", '✏'),
        ("22", '✂'),
        ("28", '☎'),
        ("2A", '✉'),
        ("4A", '☺'),
        ("4C", '☹'),
        ("6C", '●'),
        ("6E", '■'),
        ("6F", '□'),
        ("71", '❑'),
        ("72", '❒'),
        ("75", '◆'),
        ("76", '❖'),
        ("78", '⌧'),
        ("A7", '▪'),
        ("AB", '★'),
        ("D8", '➢'),
        ("E0", '➔'),
        ("F0", '⇨'),
        ("FB", '✗'),
        ("FD", '☒'),
    ];
    for (code, expected) in wingdings {
        assert_eq!(
            map_sym("Wingdings", code),
            Some(expected),
            "Wingdings {code}"
        );
    }
    let webdings = [
        ("F061", '✓'),
        ("33", '◀'),
        ("34", '▶'),
        ("35", '▲'),
        ("36", '▼'),
        ("63", '□'),
        ("67", '■'),
        ("69", 'ℹ'),
        ("72", '✕'),
        ("73", '?'),
        ("7E", '⚡'),
    ];
    for (code, expected) in webdings {
        assert_eq!(map_sym("Webdings", code), Some(expected), "Webdings {code}");
    }

    // the font is matched in any case, the code in either range and any case
    assert_eq!(map_sym("SYMBOL", "f0b1"), Some('±'));
    assert_eq!(map_sym(" wingdings ", "fe"), Some('☑'));
    assert_eq!(map_sym("Symbol", "00B1"), Some('±'));
    // every code of every table is a character or nothing, never a panic
    for font in ["Symbol", "Wingdings", "Webdings", "Arial"] {
        for code in 0..=0x1_00FFu32 {
            let _ = map_sym(font, &format!("{code:X}"));
        }
    }
    for (font, code) in [
        ("Arial", "F0B1"),
        ("Wingdings 2", "F0FE"),
        ("", "B1"),
        ("Symbol", ""),
        ("Symbol", "xyz"),
        ("Symbol", "+B1"),
        ("Symbol", "0x41"),
        ("Symbol", "1F"),
        ("Symbol", "60"),
        ("Symbol", "FF"),
        ("Symbol", "7F"),
        ("Symbol", "E0B1"),
        ("Symbol", "FFFFFFFFF"),
    ] {
        assert_eq!(map_sym(font, code), None, "{font:?} {code:?}");
    }
}

#[test]
fn known_symbols_read_as_text_and_unknown_ones_stay_as_written() {
    let unknown_font = sym("Marlett", "F072");
    let unknown_code = sym("Symbol", "F060");
    let body = format!(
        "<w:p><w:r><w:t>a </w:t>{}<w:t> b </w:t></w:r><w:r><w:rPr><w:b/></w:rPr>{}{}</w:r></w:p>\
         <w:p><w:r>{}{}{}</w:r><w:r>{}</w:r></w:p>\
         <w:p><w:r><w:t>x</w:t>{unknown_font}{unknown_code}<w:t>y</w:t></w:r></w:p>\
         <w:tbl><w:tr><w:tc><w:p><w:r>{}</w:r></w:p></w:tc></w:tr></w:tbl>",
        sym("Symbol", "F0B1"),
        sym("Symbol", "F061"),
        sym("Symbol", "F0B4"),
        sym("Wingdings", "F0FE"),
        sym("Wingdings", "F0FC"),
        sym("Wingdings", "F0E8"),
        sym("Webdings", "F061"),
        sym("symbol", "B1"),
    );
    let doc = plain_doc(&body);
    assert_eq!(body_text(&doc), ["a ± b α×", "☑✓➔✓", "xy"]);

    let found: Vec<_> = doc
        .symbols()
        .iter()
        .map(|s| {
            (
                s.para_path.as_str(),
                s.font.as_str(),
                s.char_hex.as_str(),
                s.unicode,
            )
        })
        .collect();
    assert_eq!(
        found,
        [
            ("/body/p[1]", "Symbol", "F0B1", Some('±')),
            ("/body/p[1]", "Symbol", "F061", Some('α')),
            ("/body/p[1]", "Symbol", "F0B4", Some('×')),
            ("/body/p[2]", "Wingdings", "F0FE", Some('☑')),
            ("/body/p[2]", "Wingdings", "F0FC", Some('✓')),
            ("/body/p[2]", "Wingdings", "F0E8", Some('➔')),
            ("/body/p[2]", "Webdings", "F061", Some('✓')),
            ("/body/p[3]", "Marlett", "F072", None),
            ("/body/p[3]", "Symbol", "F060", None),
            ("/body/tbl[1]/tr[1]/tc[1]/p[1]", "symbol", "B1", Some('±')),
        ]
    );

    // the symbol takes the formatting of its run
    let BodyBlock::Paragraph(first) = &doc.blocks()[0] else {
        panic!("not a paragraph");
    };
    let bold: Vec<_> = first
        .segments
        .iter()
        .filter_map(|s| match s {
            bitefoundry_docx::InlineSegment::Text { text, bold, .. } => {
                Some((text.as_str(), *bold))
            }
            _ => None,
        })
        .collect();
    assert_eq!(
        bold,
        [
            ("a ", false),
            ("±", false),
            (" b ", false),
            ("α", true),
            ("×", true)
        ]
    );

    // an edit elsewhere leaves every <w:sym> as written
    let edited = try_apply(&doc, &[set_text("/body/p[2]", "plain")]).unwrap();
    let xml = main_xml(&edited);
    assert!(xml.contains(&format!(
        "<w:t>x</w:t>{unknown_font}{unknown_code}<w:t>y</w:t>"
    )));
    assert!(xml.contains(&format!(
        "<w:t>a </w:t>{}<w:t> b </w:t>",
        sym("Symbol", "F0B1")
    )));
    let reopened = open(edited);
    assert_eq!(body_text(&reopened), ["a ± b α×", "plain", "xy"]);
    assert_eq!(reopened.symbols().len(), 6);

    // an edit of its own paragraph keeps the character: as its element when the edit keeps
    // the formatting of what it does not change, as text when it sets the paragraph anew
    let DocEdit::SetParagraph { path, runs, .. } = set_text("/body/p[1]", "a ± c α×") else {
        unreachable!();
    };
    let keeping = DocEdit::SetParagraph {
        path,
        runs,
        align: None,
        spacing: None,
        indent: None,
        page_break_before: None,
        edit_hyperlinks: false,
        preserve_base_style: true,
    };
    let edited = try_apply(&doc, &[keeping]).unwrap();
    let xml = main_xml(&edited);
    assert!(xml.contains(&sym("Symbol", "F0B1")));
    let reopened = open(edited);
    assert_eq!(body_text(&reopened)[0], "a ± c α×");
    // the two in the bold run are restyled by the plain text asked for, so they become text
    assert_eq!(reopened.symbols().len(), 8);

    let edited = try_apply(&doc, &[set_text("/body/p[1]", "a ± c α×")]).unwrap();
    assert!(main_xml(&edited).contains("<w:t xml:space=\"preserve\">a ± c α×</w:t>"));
    let reopened = open(edited);
    assert_eq!(body_text(&reopened)[0], "a ± c α×");
    assert_eq!(reopened.symbols().len(), 7);
}

#[test]
fn a_symbol_in_a_deleted_run_is_not_text() {
    let body = format!(
        r#"<w:p><w:r><w:t>kept</w:t></w:r><w:del w:id="1" w:author="a" w:date="2026-01-01T00:00:00Z"><w:r>{}</w:r></w:del></w:p>"#,
        sym("Symbol", "F0B1")
    );
    let doc = plain_doc(&body);
    assert_eq!(body_text(&doc), ["kept"]);
    assert_eq!(doc.symbols().len(), 1);
}
