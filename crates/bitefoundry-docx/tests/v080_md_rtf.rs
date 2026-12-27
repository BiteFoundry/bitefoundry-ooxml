//! v0.8.0: clean GFM export, the `MarkdownDoc` to `.docx` builder, and the RTF 1.9.1 export.

use bitefoundry_docx::{
    BodyBlock, CleanMarkdownOptions, DocEdit, DocxDocument, DocxError, EditOptions,
    HeaderFooterAction, HeaderFooterKind, HeaderFooterSlot, InlineSegment, MarkdownBuildOptions,
    MarkdownDoc, MarkdownRevisionView, MdBlock, MdFootnote, MdInline, MdListItem, NoteKind,
    PageNumberStyle, ParagraphAlign, ParagraphData, PropChange, SdtKind, StyledRunInput,
};
use bitefoundry_opc::{OpcConfig, OpcPackage, PackagePatch};
use std::path::{Path, PathBuf};

const DOC: &str = "word/document.xml";
const RELS: &str = "word/_rels/document.xml.rels";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

fn open_bytes(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

fn part(doc: &DocxDocument, name: &str) -> String {
    String::from_utf8(doc.read_part_bytes(name).unwrap()).unwrap()
}

fn clean(doc: &DocxDocument) -> String {
    doc.to_clean_markdown(&CleanMarkdownOptions::default())
}

fn view(doc: &DocxDocument, revisions: MarkdownRevisionView) -> String {
    doc.to_clean_markdown(&CleanMarkdownOptions {
        revisions,
        ..CleanMarkdownOptions::default()
    })
}

/// A blank document whose body is `body` (WordprocessingML with the `w` and `r` prefixes).
fn raw(body: &str) -> DocxDocument {
    let blank = DocxDocument::create_blank().unwrap();
    let xml = part(&blank, DOC);
    let (head, tail) = xml.split_once("<w:p/>").unwrap();
    let mut patch = PackagePatch::default();
    patch.replace(DOC, format!("{head}{body}{tail}").into_bytes());
    let package = OpcPackage::from_bytes(blank.source_bytes().to_vec(), OpcConfig::default());
    open_bytes(package.unwrap().save_patched_to_bytes(&patch).unwrap())
}

fn p(inner: &str) -> String {
    format!("<w:p>{inner}</w:p>")
}

fn r(props: &str, text: &str) -> String {
    format!(r#"<w:r><w:rPr>{props}</w:rPr><w:t xml:space="preserve">{text}</w:t></w:r>"#)
}

fn t(text: &str) -> MdInline {
    MdInline::Text(text.to_string())
}

fn para(inlines: Vec<MdInline>) -> MdBlock {
    MdBlock::Paragraph(inlines)
}

fn item(blocks: Vec<MdBlock>) -> MdListItem {
    MdListItem {
        checked: None,
        blocks,
    }
}

fn list(ordered: bool, start: u64, items: Vec<MdListItem>) -> MdBlock {
    MdBlock::List {
        ordered,
        start,
        items,
    }
}

fn link(url: &str, text: &str) -> MdInline {
    MdInline::Link {
        url: url.to_string(),
        children: vec![t(text)],
    }
}

/// A unique path in the system temp directory.
fn temp(name: &str) -> PathBuf {
    let dir = std::env::temp_dir().join(format!("bf-docx-v080-{}", std::process::id()));
    std::fs::create_dir_all(&dir).unwrap();
    dir.join(name)
}

/// Every construct the builder knows, in Korean and English.
fn sample() -> MarkdownDoc {
    let nested = list(
        false,
        1,
        vec![
            item(vec![para(vec![t("중첩 항목")])]),
            item(vec![para(vec![t("deep")])]),
        ],
    );
    let blocks = vec![
        MdBlock::Heading {
            level: 1,
            inlines: vec![t("계약서 "), MdInline::Italic(vec![t("초안")])],
        },
        para(vec![
            t("일반 문장과 "),
            MdInline::Bold(vec![t("굵게")]),
            t(", "),
            MdInline::Italic(vec![t("기울임")]),
            t(", "),
            MdInline::Strike(vec![t("취소선")]),
            t(", "),
            MdInline::Code("let x = 1;".to_string()),
            t(" 그리고 "),
            link("https://example.com/a?b=1&c=2", "외부 링크"),
            t(" 및 "),
            link("#부록", "내부 링크"),
            t("."),
            MdInline::FootnoteRef("note".to_string()),
        ]),
        MdBlock::Heading {
            level: 2,
            inlines: vec![t("Lists")],
        },
        list(
            false,
            1,
            vec![
                item(vec![para(vec![t("첫째")]), nested]),
                item(vec![para(vec![t("둘째")])]),
            ],
        ),
        list(
            true,
            3,
            vec![
                item(vec![
                    para(vec![t("three")]),
                    list(true, 1, vec![item(vec![para(vec![t("sub one")])])]),
                ]),
                item(vec![para(vec![t("four")])]),
            ],
        ),
        MdBlock::BlockQuote(vec![
            para(vec![t("인용문 첫 줄")]),
            para(vec![t("second quote")]),
        ]),
        MdBlock::CodeBlock {
            lang: Some("rust".to_string()),
            text: "fn main() {\n    println!(\"안녕\");\n}\n".to_string(),
        },
        MdBlock::Table {
            headers: vec![vec![t("이름")], vec![t("Qty")], vec![t("Price")]],
            aligns: vec![
                ParagraphAlign::Left,
                ParagraphAlign::Center,
                ParagraphAlign::Right,
            ],
            rows: vec![
                vec![
                    vec![t("사과 | apple")],
                    vec![t("3")],
                    vec![MdInline::Bold(vec![t("1,000")])],
                ],
                vec![vec![t("배")], vec![t("12")]],
            ],
        },
        MdBlock::ThematicBreak,
        para(vec![
            t("줄"),
            MdInline::HardBreak,
            t("바꿈"),
            MdInline::SoftBreak,
            t("이어짐"),
            MdInline::FootnoteRef("second".to_string()),
            MdInline::FootnoteRef("note".to_string()),
            MdInline::FootnoteRef("missing".to_string()),
        ]),
    ];
    let footnotes = vec![
        MdFootnote {
            label: "unused".to_string(),
            blocks: vec![para(vec![t("never referenced")])],
        },
        MdFootnote {
            label: "second".to_string(),
            blocks: vec![para(vec![
                t("see "),
                link("https://example.com/note", "site"),
            ])],
        },
        MdFootnote {
            label: "note".to_string(),
            blocks: vec![para(vec![t("각주 내용 "), MdInline::Bold(vec![t("bold")])])],
        },
    ];
    MarkdownDoc { blocks, footnotes }
}

const SAMPLE_MD: &str = "# 계약서 *초안*

일반 문장과 **굵게**, *기울임*, ~~취소선~~, `let x = 1;` 그리고 [외부 링크](https://example.com/a?b=1&c=2) 및 [내부 링크](#부록).[^1]

## Lists

- 첫째
  - 중첩 항목
  - deep
- 둘째

3. three
   1. sub one
4. four

> 인용문 첫 줄
>
> second quote

```
fn main() {
    println!(\"안녕\");
}
```

| 이름 | Qty | Price |
| --- | :---: | ---: |
| 사과 \\| apple | 3 | **1,000** |
| 배 | 12 |  |

---

줄\\
바꿈 이어짐[^2][^1]\\[^missing\\]

[^1]: 각주 내용 **bold**
[^2]: see [site](https://example.com/note)
";

#[test]
fn markdown_doc_round_trips_to_clean_gfm() {
    let doc = DocxDocument::from_markdown_doc(&sample()).unwrap();
    assert_eq!(clean(&doc), SAMPLE_MD);
    // the bytes alone carry everything
    let bytes = DocxDocument::from_markdown_doc_bytes(&sample()).unwrap();
    assert_eq!(clean(&open_bytes(bytes)), SAMPLE_MD);
    // no revisions: every view is the same
    assert_eq!(view(&doc, MarkdownRevisionView::Original), SAMPLE_MD);
    assert_eq!(view(&doc, MarkdownRevisionView::Marked), SAMPLE_MD);
}

#[test]
fn task_lists_round_trip_as_word_checkboxes_and_gfm() {
    let child = MdListItem {
        checked: Some(false),
        blocks: vec![para(vec![link("https://example.com", "link")])],
    };
    let parent = MdListItem {
        checked: Some(true),
        blocks: vec![
            para(vec![MdInline::Bold(vec![t("bold")])]),
            list(false, 1, vec![child]),
        ],
    };
    let plain = item(vec![para(vec![t("plain")])]);
    let doc = DocxDocument::from_markdown_doc(&MarkdownDoc {
        blocks: vec![list(false, 1, vec![parent, plain])],
        ..Default::default()
    })
    .unwrap();
    assert_eq!(doc.sdts().len(), 2);
    let xml = part(&doc, DOC);
    let root = xml.split_once("<w:body>").unwrap().0;
    assert!(root.contains(r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml""#));
    assert!(xml.contains(r#"</w:sdt><w:r><w:t xml:space="preserve"> </w:t></w:r>"#));
    for (i, sdt) in doc.sdts().iter().enumerate() {
        assert_eq!(sdt.id, Some((i + 1).to_string()));
        assert_eq!(
            sdt.kind,
            SdtKind::Checkbox {
                checked: i == 0,
                checked_char: "☒".into(),
                unchecked_char: "☐".into(),
            }
        );
    }
    assert_eq!(
        clean(&doc),
        "- [x] **bold**\n  - [ ] [link](https://example.com)\n- plain\n"
    );
}

#[test]
fn word_tasks_require_a_leading_checkbox_in_a_list() {
    // Use the builder for the numbering part, then supply Word's paragraph XML.
    let doc = DocxDocument::from_markdown_doc(&MarkdownDoc {
        blocks: vec![
            list(false, 1, vec![item(vec![])]),
            list(true, 1, vec![item(vec![])]),
        ],
        ..Default::default()
    })
    .unwrap();
    let checkbox = |state, glyph| {
        format!(
            r#"<w:sdt xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:sdtPr><w14:checkbox><w14:checked w14:val="{state}"/><w14:checkedState w14:val="2611"/><w14:uncheckedState w14:val="25A1"/></w14:checkbox></w:sdtPr><w:sdtContent><w:r><w:rPr><w:b/></w:rPr><w:t>{glyph}</w:t></w:r></w:sdtContent></w:sdt>"#
        )
    };
    let yes = checkbox(1, "☑");
    let no = checkbox(0, "□");
    let other = yes.replace(
        "http://schemas.microsoft.com/office/word/2010/wordml",
        "urn:other",
    );
    let numbered = |id, runs| {
        p(&format!(
            r#"<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="{id}"/></w:numPr></w:pPr>{runs}"#
        ))
    };
    let cell = numbered(1, format!("{no}{}", r("", " cell")));
    let body = [
        numbered(1, format!("{yes}{}", r("<w:b/>", " done"))),
        numbered(1, format!("{no}{}", r("", "  todo"))),
        numbered(1, format!("{}{yes}", r("", "☑ later "))),
        numbered(1, format!("{other}{}", r("", " foreign"))),
        numbered(2, format!("{yes}{}", r("", "ordered"))),
        p(&format!("{no}{}", r("", " outside"))),
        format!("<w:tbl><w:tr><w:tc>{cell}</w:tc></w:tr></w:tbl>"),
    ]
    .concat();
    let xml = part(&doc, DOC);
    let (head, tail) = xml.split_once("<w:body>").unwrap();
    let (_, tail) = tail.split_once("<w:sectPr>").unwrap();
    let xml = format!("{head}<w:body>{body}<w:sectPr>{tail}");
    let mut patch = PackagePatch::default();
    patch.replace(DOC, xml.into_bytes());
    let package =
        OpcPackage::from_bytes(doc.source_bytes().to_vec(), OpcConfig::default()).unwrap();
    let doc = open_bytes(package.save_patched_to_bytes(&patch).unwrap());
    assert_eq!(
        clean(&doc),
        "- [x] **done**\n- [ ]  todo\n- ☑ later **☑**\n- **☑** foreign\n\n1. [x] ordered\n\n**□** outside\n\n| - **□** cell |\n| --- |\n"
    );
}

#[test]
fn literal_ballot_boxes_stay_literal() {
    let items = ["☐ literal", "☒ literal"].map(|s| item(vec![para(vec![t(s)])]));
    let doc = DocxDocument::from_markdown_doc(&MarkdownDoc {
        blocks: vec![list(false, 1, items.into())],
        ..Default::default()
    })
    .unwrap();
    assert!(doc.sdts().is_empty());
    assert!(!part(&doc, DOC).contains("xmlns:w14="));
    assert_eq!(clean(&doc), "- ☐ literal\n- ☒ literal\n");
}

#[test]
fn builder_writes_word_parts_for_lists_notes_links_and_tables() {
    let doc = DocxDocument::from_markdown_doc(&sample()).unwrap();

    let types = part(&doc, "[Content_Types].xml");
    for kind in [
        "document.main",
        "styles",
        "numbering",
        "footnotes",
        "settings",
    ] {
        assert!(
            types.contains(&format!("wordprocessingml.{kind}+xml")),
            "{kind}"
        );
    }
    let rels = part(&doc, RELS);
    for kind in ["styles", "numbering", "footnotes", "settings"] {
        assert!(
            rels.contains(&format!(r#"Type="{REL}/{kind}" Target="{kind}.xml""#)),
            "{kind}"
        );
    }
    assert!(rels.contains(
        r#"Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/a?b=1&amp;c=2" TargetMode="External""#
    ));

    // one definition and one instance per list, the numbered one starting at 3
    let numbering = part(&doc, "word/numbering.xml");
    assert_eq!(numbering.matches("<w:abstractNum ").count(), 4);
    assert_eq!(numbering.matches("<w:num w:numId=").count(), 4);
    assert_eq!(numbering.matches("<w:lvl ").count(), 36);
    assert!(numbering.contains(
        r#"<w:abstractNum w:abstractNumId="2"><w:multiLevelType w:val="hybridMultilevel"/><w:lvl w:ilvl="0"><w:start w:val="3"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>"#
    ));
    assert!(
        numbering.contains(r#"<w:lvl w:ilvl="8"><w:start w:val="1"/><w:numFmt w:val="bullet"/>"#)
    );
    assert!(numbering.contains(r#"<w:num w:numId="3"><w:abstractNumId w:val="2"/></w:num>"#));

    // Word's two separators, then the referenced footnotes in reference order
    let notes = part(&doc, "word/footnotes.xml");
    assert!(notes.contains(r#"<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0">"#));
    assert!(notes.contains(r#"<w:footnote w:id="1"><w:p><w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr><w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>"#));
    assert!(notes.contains(r#"<w:footnote w:id="2">"#) && !notes.contains(r#"w:id="3""#));
    assert!(!notes.contains("never referenced"));
    let note_rels = part(&doc, "word/_rels/footnotes.xml.rels");
    assert!(note_rels.contains(r#"Id="rId5""#) && note_rels.contains("https://example.com/note"));
    assert!(part(&doc, "word/settings.xml")
        .contains(r#"<w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr>"#));

    let styles = part(&doc, "word/styles.xml");
    for id in [
        "Normal",
        "Heading1",
        "Heading6",
        "Quote",
        "CodeBlock",
        "Hyperlink",
        "FootnoteReference",
        "FootnoteText",
        "TableGrid",
    ] {
        assert!(styles.contains(&format!(r#"w:styleId="{id}""#)), "{id}");
    }

    let xml = part(&doc, DOC);
    assert!(xml.contains(r#"<w:hyperlink r:id="rId5" w:history="1"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr>"#));
    assert!(xml.contains(r#"<w:hyperlink w:anchor="부록" w:history="1">"#));
    assert!(xml.contains(r#"<w:numPr><w:ilvl w:val="1"/><w:numId w:val="2"/></w:numPr>"#));
    assert!(xml.contains(r#"<w:footnoteReference w:id="2"/>"#));
    assert!(xml.contains(r#"<w:pPr><w:pStyle w:val="CodeBlock"/></w:pPr><w:r><w:t xml:space="preserve">fn main() {</w:t><w:br/><w:t xml:space="preserve">    println!(&quot;안녕&quot;);</w:t><w:br/>"#));
    assert!(xml.contains(r#"<w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="9026" w:type="dxa"/><w:tblBorders><w:top w:val="single""#));
    assert!(xml.contains(r#"<w:tblGrid><w:gridCol w:w="3008"/><w:gridCol w:w="3008"/><w:gridCol w:w="3010"/></w:tblGrid><w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:tcPr><w:tcW w:w="3008" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="F3F4F6"/></w:tcPr>"#));
    assert!(xml.contains(r#"<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:bCs/></w:rPr><w:t xml:space="preserve">Qty</w:t>"#));
    assert!(xml.contains(r#"<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="CCCCCC"/></w:pBdr></w:pPr></w:p>"#));
    assert!(xml.ends_with(r#"<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>"#));

    // and the reader sees the same document
    let headings: Vec<(u8, &str)> = doc
        .outline()
        .headings
        .iter()
        .map(|h| (h.level, h.text.as_str()))
        .collect();
    assert_eq!(headings, [(1, "계약서 초안"), (2, "Lists")]);
    let body: Vec<&ParagraphData> = doc
        .blocks()
        .iter()
        .filter_map(|b| match b {
            BodyBlock::Paragraph(p) => Some(p),
            BodyBlock::Table(_) => None,
        })
        .collect();
    let markers: Vec<(u8, &str, bool)> = body
        .iter()
        .filter_map(|p| p.list.as_ref())
        .map(|m| (m.ilvl, m.marker.as_str(), m.ordered))
        .collect();
    assert_eq!(
        markers,
        [
            (0, "•", false),
            (1, "◦", false),
            (1, "◦", false),
            (0, "•", false),
            (0, "3.", true),
            (1, "1.", true),
            (0, "4.", true)
        ]
    );
    let links: Vec<&str> = body[1]
        .segments
        .iter()
        .filter_map(|s| match s {
            InlineSegment::Text { hyperlink, .. } => hyperlink.as_deref(),
            _ => None,
        })
        .collect();
    assert_eq!(links, ["https://example.com/a?b=1&c=2", "#부록"]);
    assert_eq!(
        body.iter()
            .filter(|p| p.style.as_deref() == Some("Quote"))
            .count(),
        2
    );
    let notes: Vec<(NoteKind, &str)> = doc
        .notes()
        .iter()
        .map(|n| (n.kind, n.text.as_str()))
        .collect();
    assert_eq!(
        notes,
        [
            (NoteKind::Footnote, "각주 내용 bold"),
            (NoteKind::Footnote, "see site")
        ]
    );
    let table = doc.blocks().iter().find_map(|b| match b {
        BodyBlock::Table(t) => Some(t),
        BodyBlock::Paragraph(_) => None,
    });
    let table = table.unwrap();
    assert_eq!(table.grid_cols_dxa.iter().sum::<u32>(), 9026);
    let header: Vec<bool> = table.rows.iter().map(|r| r.tbl_header).collect();
    assert_eq!(header, [true, false, false]);
    assert!(table.rows.iter().all(|r| r.cells.len() == 3));
}

#[test]
fn builder_keeps_every_story_valid_at_its_edges() {
    // an empty document still has a paragraph before the section properties
    let empty = DocxDocument::from_markdown_doc(&MarkdownDoc::default()).unwrap();
    assert!(part(&empty, DOC).contains("<w:body><w:p/><w:sectPr>"));
    assert!(empty.read_part_bytes("word/numbering.xml").is_err());
    assert!(empty.read_part_bytes("word/footnotes.xml").is_err());
    assert_eq!(clean(&empty), "");

    // two tables are kept apart, a table never ends a story, and a footnote that starts with a
    // table still has a paragraph for its number
    let table = || MdBlock::Table {
        headers: vec![vec![t("a")]],
        aligns: Vec::new(),
        rows: vec![vec![vec![t("1")], vec![t("넘침")]]],
    };
    let md = MarkdownDoc {
        blocks: vec![
            para(vec![
                t("탭\t과 제어\u{1}문자"),
                MdInline::FootnoteRef("t".to_string()),
            ]),
            MdBlock::Table {
                headers: Vec::new(),
                aligns: Vec::new(),
                rows: Vec::new(),
            },
            table(),
            table(),
        ],
        footnotes: vec![MdFootnote {
            label: "t".to_string(),
            blocks: vec![table()],
        }],
    };
    let doc = DocxDocument::from_markdown_doc(&md).unwrap();
    let xml = part(&doc, DOC);
    assert!(xml.contains(
        r#"<w:t xml:space="preserve">탭</w:t><w:tab/><w:t xml:space="preserve">과 제어문자</w:t>"#
    ));
    assert_eq!(xml.matches("</w:tbl><w:p/>").count(), 2);
    assert!(xml.contains("</w:tbl><w:p/><w:sectPr>"));
    assert!(part(&doc, "word/footnotes.xml").contains(
        r#"<w:footnote w:id="1"><w:p><w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr><w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> </w:t></w:r></w:p><w:tbl>"#
    ));
    // the wider row sets the column count; the header row is padded
    assert_eq!(
        clean(&doc),
        "탭    과 제어문자[^1]\n\n| a |  |\n| --- | --- |\n| 1 | 넘침 |\n\n| a |  |\n| --- | --- |\n| 1 | 넘침 |\n\n[^1]: **a**\n\n    1\n\n    넘침\n"
    );
}

#[test]
fn from_markdown_doc_save_replaces_the_destination() {
    let dst = temp("saved.docx");
    std::fs::write(&dst, b"not a package").unwrap();
    DocxDocument::from_markdown_doc_save(&sample(), &dst).unwrap();
    assert_eq!(clean(&DocxDocument::open(&dst).unwrap()), SAMPLE_MD);
    let short = MarkdownDoc {
        blocks: vec![para(vec![t("두 번째 저장")])],
        footnotes: Vec::new(),
    };
    DocxDocument::from_markdown_doc_save(&short, &dst).unwrap();
    assert_eq!(clean(&DocxDocument::open(&dst).unwrap()), "두 번째 저장\n");
    assert!(no_temp_files(&dst));
}

fn no_temp_files(next_to: &Path) -> bool {
    let dir = std::fs::read_dir(next_to.parent().unwrap()).unwrap();
    let stem = next_to.file_name().unwrap().to_string_lossy().into_owned();
    dir.flatten().all(|e| {
        let name = e.file_name().to_string_lossy().into_owned();
        !(name.starts_with(&stem) && name.ends_with(".tmp"))
    })
}

const INS: &str = r#"<w:ins w:id="1" w:author="검토자" w:date="2026-01-01T00:00:00Z"><w:r><w:t>30일</w:t></w:r></w:ins>"#;
const DEL: &str = r#"<w:del w:id="2" w:author="검토자" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>14일</w:delText></w:r></w:del>"#;

fn redline() -> DocxDocument {
    raw(&p(&format!(
        "{}{INS}{DEL}{}",
        r("", "지급 기한은 "),
        r("", " 이내로 한다.")
    )))
}

#[test]
fn clean_markdown_shows_the_chosen_side_of_tracked_changes() {
    let doc = redline();
    assert_eq!(doc.revisions().len(), 2);
    assert_eq!(clean(&doc), "지급 기한은 30일 이내로 한다.\n");
    assert_eq!(view(&doc, MarkdownRevisionView::Accepted), clean(&doc));
    assert_eq!(
        view(&doc, MarkdownRevisionView::Original),
        "지급 기한은 14일 이내로 한다.\n"
    );
    assert_eq!(
        view(&doc, MarkdownRevisionView::Marked),
        "지급 기한은 {++30일++}~~14일~~ 이내로 한다.\n"
    );
    assert_eq!(
        CleanMarkdownOptions::default().revisions,
        MarkdownRevisionView::Accepted
    );
}

#[test]
fn clean_markdown_escapes_syntax_and_leaves_prose_alone() {
    let lines = [
        "2024년 3월. 평범한 한국어 문장입니다! (괄호), \"따옴표\", 50% #해시태그 a-b a+b 1.5배",
        "Plain English prose: nothing to escape here, is there? Yes/No.",
        "1. 서론은 *별표*와 _밑줄_, snake_case, [대괄호], 10~20명, a &lt; b, &lt;div&gt;, AT&amp;T, &amp;copy;",
        "# 제목 아님",
        "- 목록 아님",
        "&gt; 인용 아님",
        "---",
        r"C:\dir `code`",
    ];
    let body: String = lines.iter().map(|l| p(&r("", l))).collect();
    let expected = [
        "2024년 3월. 평범한 한국어 문장입니다! (괄호), \"따옴표\", 50% #해시태그 a-b a+b 1.5배",
        "Plain English prose: nothing to escape here, is there? Yes/No.",
        r"1\. 서론은 \*별표\*와 \_밑줄\_, snake_case, \[대괄호\], 10\~20명, a < b, \<div>, AT&T, \&copy;",
        r"\# 제목 아님",
        r"\- 목록 아님",
        r"\> 인용 아님",
        r"\---",
        r"C:\\dir \`code\`",
    ];
    assert_eq!(clean(&raw(&body)), expected.join("\n\n") + "\n");
}

#[test]
fn clean_markdown_renders_runs_breaks_images_and_tables() {
    const DML: &str = "http://schemas.openxmlformats.org/drawingml/2006";
    let sup = r#"<w:vertAlign w:val="superscript"/>"#;
    let sub = r#"<w:vertAlign w:val="subscript"/>"#;
    let mono = r#"<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/>"#;
    let image = format!(
        r#"<w:r><w:drawing><wp:inline xmlns:wp="{DML}/wordprocessingDrawing"><wp:extent cx="5" cy="6"/><wp:docPr id="1" name="로고"/><a:graphic xmlns:a="{DML}/main"><a:graphicData uri="{DML}/picture"><pic:pic xmlns:pic="{DML}/picture"><pic:blipFill><a:blip r:embed="rIdImg"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"#
    );
    let cell = |inner: &str| format!("<w:tc>{inner}</w:tc>");
    let body = [
        // Word splits one span into several runs; outer spaces stay outside the marks
        p(&[
            r("<w:b/>", "굵은 "),
            r("<w:b/>", "글씨 "),
            r("", "뒤 "),
            r("<w:b/><w:i/><w:strike/>", "all"),
        ]
        .concat()),
        p(&[
            r("", "E=mc"),
            r(sup, "2"),
            r("", " H"),
            r(sub, "2"),
            r("", "O "),
            r(mono, "a|b `c`"),
        ]
        .concat()),
        p(&[
            r("", "앞"),
            r#"<w:r><w:br/></w:r>"#.to_string(),
            r("", "줄"),
            r#"<w:r><w:br w:type="page"/></w:r>"#.to_string(),
            r("", "뒤"),
        ]
        .concat()),
        p(&format!(
            "<w:pPr><w:pageBreakBefore/></w:pPr>{}{image}",
            r("", "새 쪽 ")
        )),
        p(&format!(
            r#"<w:pPr><w:pStyle w:val="IntenseQuote"/></w:pPr>{}"#,
            r("", "강한 인용")
        )),
        p(""),
        format!(
            "<w:tbl><w:tr>{}{}</w:tr><w:tr>{}</w:tr></w:tbl>",
            cell(
                &[
                    p(&r("", "a|b")),
                    p(&[
                        r("", "둘째"),
                        "<w:r><w:br/></w:r>".to_string(),
                        r(mono, "x|y")
                    ]
                    .concat())
                ]
                .concat()
            ),
            cell(&p(&r("<w:b/>", "H"))),
            cell(&format!(
                r#"<w:tcPr><w:gridSpan w:val="2"/></w:tcPr>{}"#,
                p(&r("", "병합"))
            )),
        ),
    ];
    let expected = "**굵은 글씨** 뒤 ***~~all~~***

E=mc<sup>2</sup> H<sub>2</sub>O `` a|b `c` ``

앞\\
줄

---

뒤

---

새 쪽 ![로고](rIdImg)

> 강한 인용

| a\\|b<br>둘째<br>`x\\|y` | **H** |
| --- | --- |
| 병합 |  |
";
    assert_eq!(clean(&raw(&body.concat())), expected);
}

#[test]
fn clean_markdown_has_no_anchors_or_comments_and_labels_endnotes() {
    let fixture = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../bitefoundry-opc/tests/fixtures/contract_kr.docx");
    let doc = DocxDocument::open(fixture).unwrap();
    assert!(!doc.comments().is_empty());
    let annotated = doc
        .to_annotated_markdown(&bitefoundry_docx::DocTarget::Body)
        .unwrap();
    assert!(annotated.contains("<!-- /body/p[1] -->") && annotated.contains("## Comments"));
    let md = clean(&doc);
    assert!(!md.contains("<!--") && !md.contains("## Comments") && !md.contains("[^c"));
    assert!(md.ends_with('\n') && !md.ends_with("\n\n"));

    let one = MarkdownDoc {
        blocks: vec![para(vec![t("본문")])],
        footnotes: Vec::new(),
    };
    let doc = DocxDocument::from_markdown_doc(&one).unwrap();
    let note = |kind, text: &str| DocEdit::AddNote {
        kind,
        path: "/body/p[1]".to_string(),
        at_char: None,
        text: text.to_string(),
    };
    let edits = [
        note(NoteKind::Endnote, "미주 내용"),
        note(NoteKind::Footnote, "각주\n둘째 문단"),
    ];
    let (bytes, _) = doc
        .apply_edits_bytes(&edits, &EditOptions::default())
        .unwrap();
    assert_eq!(
        clean(&open_bytes(bytes)),
        "본문[^en1][^1]\n\n[^en1]: 미주 내용\n[^1]: 각주\n\n    둘째 문단\n"
    );
}

// ---- RTF ----

/// Braces balance once escaped ones are set aside, and never close more than was opened.
fn balanced(rtf: &str) -> bool {
    let (mut depth, mut escaped) = (0i32, false);
    for ch in rtf.chars() {
        match ch {
            _ if escaped => escaped = false,
            '\\' => escaped = true,
            '{' => depth += 1,
            '}' => depth -= 1,
            _ => {}
        }
        if depth < 0 {
            return false;
        }
    }
    depth == 0
}

/// The sample with a line of awkward characters, a centred header and a `Page N of M` footer.
fn rtf_source() -> DocxDocument {
    let mut md = sample();
    md.blocks
        .push(para(vec![t("가 😀 {brace} back\\slash\ttab")]));
    let doc = DocxDocument::from_markdown_doc(&md).unwrap();
    let slot = |kind, action| DocEdit::SetHeaderFooter {
        section_index: None,
        kind,
        slot: HeaderFooterSlot::Default,
        action,
    };
    let header = HeaderFooterAction::Set {
        text_runs: vec![StyledRunInput {
            text: "머리글 {x}".to_string(),
            color: Some("FF0000".to_string()),
            ..StyledRunInput::default()
        }],
        align: Some(ParagraphAlign::Center),
        page_numbers: None,
    };
    let footer = HeaderFooterAction::Set {
        text_runs: Vec::new(),
        align: None,
        page_numbers: Some(PageNumberStyle::PageOfTotal),
    };
    let edits = [
        slot(HeaderFooterKind::Header, header),
        slot(HeaderFooterKind::Footer, footer),
    ];
    let (bytes, _) = doc
        .apply_edits_bytes(&edits, &EditOptions::default())
        .unwrap();
    open_bytes(bytes)
}

#[test]
fn rtf_export_is_strict_rtf_1_9_1() {
    let rtf = rtf_source().to_rtf().unwrap();
    assert!(rtf.starts_with("{\\rtf1\\ansi\\ansicpg949\\deff0\\nouicompat\\uc1\n{\\fonttbl{\\f0\\fnil\\fcharset129 Malgun Gothic;}"), "{}", &rtf[..120]);
    assert!(rtf.is_ascii() && balanced(&rtf) && rtf.ends_with("}\n"));
    assert_eq!(rtf.matches("\\uc1").count(), 1);

    // signed UTF-16 units: U+AC00, then the surrogate pair of U+1F600; braces and backslash escaped
    assert!(rtf.contains(" \\u-21504? \\u-10179?\\u-8704? \\{brace\\} back\\\\slash}\\tab {"));
    assert!(!rtf.contains('가'));

    assert!(
        rtf.contains("{\\colortbl ;")
            && rtf.contains("\\red243\\green244\\blue246;")
            && rtf.contains("\\red255\\green0\\blue0;")
    );
    assert!(rtf.contains("\n\\paperw11906\\paperh16838\\margl1440\\margr1440\\margt1440\\margb1440\\headery720\\footery720\n{\\header\\pard\\plain\\qc"));
    assert!(!rtf.contains("\\landscape"));
    // header text in its colour, footer with the page fields
    assert!(rtf.contains("\\u-17864?\\u-18004?\\u-20992? \\{x\\}}\\par\n}\n{\\footer\\pard\\plain"));
    assert!(
        rtf.contains("\\chpgn ") && rtf.contains("{\\field{\\*\\fldinst NUMPAGES}{\\fldrslt 1}}")
    );

    // body: heading run, list marker, links, code shading, footnote
    assert!(rtf.contains("\\b\\i \\u-13048?\\u-15032?}\\par"));
    assert!(rtf.contains("\\li720\\fi-360 3.\\tab {"));
    assert!(rtf.contains(
        "{\\field{\\*\\fldinst HYPERLINK \"https://example.com/a?b=1&c=2\"}{\\fldrslt {"
    ));
    assert!(
        rtf.contains("{\\field{\\*\\fldinst HYPERLINK \\\\l \"\\u-17024?\\u-18339?\"}{\\fldrslt {")
    );
    assert!(rtf.contains("\\chshdng0\\chcbpat2 let x = 1;}"));
    assert!(rtf.contains("\\strike ") && rtf.contains("\\line "));
    assert!(rtf.contains("{\\super\\chftn}{\\footnote\\pard\\plain\\fs20 {\\super\\chftn} "));
    assert_eq!(rtf.matches("{\\footnote").count(), 3);

    // table: header row, shaded header cells, right edges of the three columns, alignment
    assert!(rtf.contains("\\trowd\\trgaph108\\trhdr\\clbrdrt\\brdrs\\brdrw10"));
    assert!(
        rtf.contains("\\clcbpat2\\cellx3008")
            && rtf.contains("\\cellx6016")
            && rtf.contains("\\cellx9026\n")
    );
    assert!(rtf.contains("\\pard\\plain\\intbl\\qc") && rtf.contains("| apple}\\cell\n"));
    assert_eq!(rtf.matches("\\row\n").count(), 3);
    assert_eq!(rtf.matches("\\cell\n").count(), 9);
}

#[test]
fn rtf_export_follows_page_setup_and_accepts_revisions() {
    let landscape = DocEdit::SetPageSetup {
        section_index: None,
        width_twips: Some(16838),
        height_twips: Some(11906),
        landscape: Some(true),
        margin_top_twips: Some(720),
        margin_bottom_twips: None,
        margin_left_twips: Some(1000),
        margin_right_twips: None,
        margin_header_twips: None,
        margin_footer_twips: Some(500),
        margin_gutter_twips: None,
        different_first_page: None,
        page_num_start: PropChange::Keep,
        page_num_fmt: PropChange::Keep,
    };
    let (bytes, _) = redline()
        .apply_edits_bytes(&[landscape], &EditOptions::default())
        .unwrap();
    let rtf = open_bytes(bytes).to_rtf().unwrap();
    assert!(rtf.contains("\\paperw16838\\paperh11906\\margl1000\\margr1440\\margt720\\margb1440\\headery720\\footery500\\landscape\n"));
    assert!(!rtf.contains("{\\header") && !rtf.contains("{\\footer") && balanced(&rtf));
    // 30일 was inserted, 14일 deleted
    assert!(rtf.contains(" }30\\u-14468?{\\f0"), "{rtf}");
    assert!(!rtf.contains("14\\u-14468?"));
}

#[test]
fn export_rtf_save_writes_atomically_and_refuses_the_source() {
    let src = temp("rtf-source.docx");
    DocxDocument::from_markdown_doc_save(&sample(), &src).unwrap();
    let before = std::fs::read(&src).unwrap();
    let doc = DocxDocument::open(&src).unwrap();
    assert!(matches!(
        doc.export_rtf_save(&src),
        Err(DocxError::SameSourceAndOutput(_))
    ));
    assert_eq!(std::fs::read(&src).unwrap(), before);

    let dst = temp("out.rtf");
    std::fs::write(&dst, "old").unwrap();
    doc.export_rtf_save(&dst).unwrap();
    assert_eq!(
        std::fs::read_to_string(&dst).unwrap(),
        doc.to_rtf().unwrap()
    );
    assert!(no_temp_files(&dst));
    // a document from memory has no source to protect
    open_bytes(before).export_rtf_save(&dst).unwrap();
    let missing = temp("no-such-dir").join("out.rtf");
    assert!(matches!(
        doc.export_rtf_save(&missing),
        Err(DocxError::Opc(_))
    ));
}

#[cfg(feature = "serde")]
#[test]
fn markdown_types_are_serde() {
    fn both<T: serde::Serialize + serde::de::DeserializeOwned>() {}
    both::<MarkdownDoc>();
    both::<MdBlock>();
    both::<MdInline>();
    both::<MdFootnote>();
    both::<MdListItem>();
    both::<CleanMarkdownOptions>();
    both::<MarkdownRevisionView>();
}

#[test]
fn trailing_paragraph_after_a_table_is_optional_for_the_body_only() {
    let table = || MdBlock::Table {
        headers: vec![vec![t("h")]],
        aligns: vec![Default::default()],
        rows: vec![],
    };
    let build = |blocks: Vec<MdBlock>, omit_trailing_empty_para_after_table| {
        let md = MarkdownDoc {
            blocks,
            footnotes: vec![MdFootnote {
                label: "n".into(),
                blocks: vec![table()],
            }],
        };
        let opts = MarkdownBuildOptions {
            omit_trailing_empty_para_after_table,
        };
        open_bytes(DocxDocument::from_markdown_doc_bytes_with_options(&md, &opts).unwrap())
    };
    let empty = |doc: &DocxDocument| part(doc, DOC).matches("<w:p/>").count();

    // one paragraph between the tables, and one at the end unless left out
    let tables = || vec![table(), table()];
    let kept = build(tables(), false);
    assert_eq!(empty(&kept), 2);
    assert!(part(&kept, DOC).contains("</w:tbl><w:p/><w:sectPr>"));
    let omitted = build(tables(), true);
    assert_eq!(empty(&omitted), 1);
    assert!(part(&omitted, DOC).contains("</w:tbl><w:sectPr>"));

    assert_eq!(empty(&build(vec![], true)), 1);

    let noted = build(
        vec![para(vec![MdInline::FootnoteRef("n".into())]), table()],
        true,
    );
    assert!(part(&noted, DOC).contains("</w:tbl><w:sectPr>"));
    assert!(part(&noted, "word/footnotes.xml").contains("</w:tbl><w:p/></w:footnote>"));
}
