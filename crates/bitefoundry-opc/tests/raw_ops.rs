//! Raw XML reads and changes, added parts, and the relationship ids later edits take from them.

use bitefoundry_opc::*;

const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const W14: &str = "http://schemas.microsoft.com/office/word/2010/wordml";
const S: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const DOC: &str = "word/document.xml";
const SHEET: &str = "xl/worksheets/sheet1.xml";
const RELS: &str = "word/_rels/document.xml.rels";

fn package(parts: &[(&str, &str)]) -> OpcPackage {
    let types = r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>"#;
    let mut all = vec![("[Content_Types].xml", types.as_bytes())];
    all.extend(parts.iter().map(|(name, xml)| (*name, xml.as_bytes())));
    OpcPackage::create(&all).unwrap()
}

/// A document that spells the namespaces with prefixes nobody expects.
fn doc() -> OpcPackage {
    let xml = format!(
        "\u{feff}<?xml version=\"1.0\"?>\n<z:document xmlns:z=\"{W}\" xmlns:q=\"{W14}\"><z:body><z:p q:paraId='0A'><z:r><z:t>a</z:t></z:r><z:r><z:t>&amp;</z:t></z:r></z:p><z:p q:paraId=\"0B\" z:x=\"it's\"><z:r><z:t>가</z:t></z:r></z:p><z:p/></z:body></z:document>"
    );
    package(&[(DOC, &xml)])
}

fn get(p: &OpcPackage, part: &str, xpath: &str) -> Vec<String> {
    let raw = raw_xml(p, part, Some(xpath), None, None).unwrap();
    let xml = String::from_utf8(p.read_part(part).unwrap()).unwrap();
    assert_eq!(raw.matches, raw.spans.len());
    let text = |s: &std::ops::Range<usize>| xml[s.clone()].to_string();
    let all: Vec<_> = raw.spans.iter().map(text).collect();
    assert_eq!(all.join("\n"), raw.xml);
    all
}

#[test]
fn xpath_selects_by_namespace_position_and_attribute() {
    let p = doc();
    let count = |xpath: &str| get(&p, DOC, xpath).len();
    assert_eq!(count("/w:document/w:body/w:p"), 3);
    assert_eq!(count("w:body/w:p"), 3);
    assert_eq!(count("w:document/w:body"), 1);
    assert_eq!(count("//z:p"), 3);
    assert_eq!(count("//p"), 3);
    assert_eq!(count("//w:r[1]"), 2);
    assert_eq!(count("/w:body"), 0);
    assert_eq!(count("//a:p"), 0);
    assert_eq!(get(&p, DOC, "//w:r[2]/w:t"), ["<z:t>&amp;</z:t>"]);
    assert_eq!(get(&p, DOC, "(//w:t)[3]"), ["<z:t>가</z:t>"]);
    assert_eq!(count("(//w:t)[4]"), 0);
    assert_eq!(
        get(&p, DOC, "//w:p[@w14:paraId='0B']//w:t"),
        ["<z:t>가</z:t>"]
    );
    assert_eq!(count(r#"//w:p[@w:x="it's"]"#), 1);
    assert_eq!(count("//w:p[@w14:paraId='0B'][1]"), 1);
    assert_eq!(count("//w:p[1][@w14:paraId='0B']"), 0);
    for bad in [
        "",
        "/",
        "//",
        "/a[0]",
        "/a[last()]",
        "a|b",
        "/a/@b",
        "/a[@b=c]",
        "/*",
        "(//a)",
        "/a[1",
        "/a]",
    ] {
        let e = raw_xml(&p, DOC, Some(bad), None, None).unwrap_err();
        assert!(matches!(e, OpcError::Raw { .. }), "{bad}: {e}");
    }
    let e = raw_xml(&p, DOC, Some("//nope:p"), None, None).unwrap_err();
    assert!(e.to_string().contains("nope"), "{e}");
}

#[test]
fn default_namespace_is_matched_with_and_without_a_prefix() {
    let xml = format!(
        r#"<worksheet xmlns="{S}"><sheetData><row r="1"><c r="A1"/><c r="B1"/></row></sheetData><o xmlns="urn:o"><c/></o></worksheet>"#
    );
    let p = package(&[(SHEET, &xml)]);
    for xpath in [
        "//c",
        "//x:c",
        "//s:c",
        "//sml:c",
        "/worksheet/sheetData/row/c",
    ] {
        assert_eq!(
            get(&p, SHEET, xpath),
            [r#"<c r="A1"/>"#, r#"<c r="B1"/>"#],
            "{xpath}"
        );
    }
    assert_eq!(get(&p, SHEET, "//c[@r='B1']"), [r#"<c r="B1"/>"#]);
}

#[test]
fn offset_and_limit_cut_characters() {
    let p = package(&[("a.xml", "<a>가나다<b/></a>")]);
    let read = |o, l| raw_xml(&p, "/A.XML", None, o, l).unwrap();
    let all = read(None, None);
    assert_eq!(
        (all.xml.as_str(), all.total_chars, all.next_offset),
        ("<a>가나다<b/></a>", 14, None)
    );
    let cut = read(Some(3), Some(2));
    assert_eq!(
        (cut.xml.as_str(), cut.total_chars, cut.next_offset),
        ("가나", 14, Some(5))
    );
    assert_eq!(read(Some(5), Some(99)).xml, "다<b/></a>");
    assert_eq!(read(Some(99), None).xml, "");
}

fn op(xpath: &str, action: RawAction, fragment: Option<&str>) -> RawSet {
    let xml_fragment = fragment.map(String::from);
    RawSet {
        xml_fragment,
        ..RawSet::new("a.xml", xpath, action)
    }
}

fn attr(xpath: &str, name: &str, value: &str) -> RawSet {
    let (attr_name, attr_value) = (Some(name.into()), Some(value.into()));
    RawSet {
        attr_name,
        attr_value,
        ..RawSet::new("a.xml", xpath, RawAction::SetAttr)
    }
}

/// The part after `op`.
fn set(xml: &str, op: RawSet) -> Result<String, OpcError> {
    let p = package(&[("a.xml", xml)]);
    let change = AddedParts::default().raw_set(&p, 0, &op)?;
    assert_eq!(change.part, "a.xml");
    assert!(!change.drops_macros);
    Ok(String::from_utf8(change.bytes).unwrap())
}

#[test]
fn every_action_changes_only_its_place() {
    use RawAction::*;
    let xml = "\u{feff}<?xml version='1.0'?><!-- c -->\r\n<a  k = '1' ><b/>t<c >x</c ></a>\n";
    let run = |op| set(xml, op).unwrap();
    let with = |from: &str, to: &str| xml.replacen(from, to, 1);
    assert_eq!(
        run(op("/a", Append, Some("<n/>u"))),
        with("</a>", "<n/>u</a>")
    );
    assert_eq!(
        run(op("/a", Prepend, Some("<n/>"))),
        with("<b/>", "<n/><b/>")
    );
    assert_eq!(
        run(op("/a/b", Append, Some("<n/>"))),
        with("<b/>", "<b><n/></b>")
    );
    assert_eq!(
        run(op("/a/b", InsertBefore, Some("<n/>"))),
        with("<b/>", "<n/><b/>")
    );
    assert_eq!(
        run(op("/a/b", InsertAfter, Some("<n/>"))),
        with("<b/>", "<b/><n/>")
    );
    assert_eq!(
        run(op("/a/c", Replace, Some("<n/>"))),
        with("<c >x</c >", "<n/>")
    );
    assert_eq!(run(op("/a/c", Remove, None)), with("<c >x</c >", ""));
    assert_eq!(
        run(attr("/a", "k", "<\"'&")),
        with("'1'", "'&lt;&quot;&apos;&amp;'")
    );
    assert_eq!(run(attr("/a/b", "n", "2")), with("<b/>", r#"<b n="2"/>"#));
}

#[test]
fn a_target_has_to_be_the_only_match() {
    let xml = "<a><b/><b/></a>";
    for (xpath, said) in [("//c", "no element"), ("//b", "matches 2 elements")] {
        let e = set(xml, op(xpath, RawAction::Remove, None)).unwrap_err();
        assert!(e.to_string().contains(said), "{e}");
    }
    let e = set(xml, op("//b", RawAction::Remove, None)).unwrap_err();
    assert!(e.to_string().contains("[n]"), "{e}");
    assert_eq!(
        set(xml, attr("//b[2]", "k", "1")).unwrap(),
        r#"<a><b/><b k="1"/></a>"#
    );
}

#[test]
fn arguments_have_to_fit_the_action() {
    use RawAction::*;
    let mut both = attr("/a", "k", "1");
    both.attr_value_from_op = Some(0);
    let mut none = attr("/a", "k", "1");
    none.attr_value = None;
    let mut extra = attr("/a", "k", "1");
    extra.action = Remove;
    let bad = [
        both,
        none,
        extra,
        op("/a", Append, None),
        op("/a", Remove, Some("<b/>")),
        attr("/a", "1k", "v"),
    ];
    for op in bad {
        let e = set("<a/>", op.clone()).unwrap_err();
        assert!(matches!(e, OpcError::Raw { .. }), "{op:?}: {e}");
    }
}

#[test]
fn known_prefixes_are_declared_where_they_are_missing() {
    use RawAction::*;
    let xml = format!(r#"<w:document xmlns:w="{W}"><w:p/></w:document>"#);
    let out = set(
        &xml,
        op(
            "//w:p",
            Append,
            Some(r#"<w:r w14:x="1"/><w:r><mc:A w14:y="2"/></w:r>"#),
        ),
    )
    .unwrap();
    let mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    let new = format!(
        r#"<w:p><w:r xmlns:w14="{W14}" w14:x="1"/><w:r xmlns:w14="{W14}" xmlns:mc="{mc}"><mc:A w14:y="2"/></w:r></w:p>"#
    );
    let (a, b) = (r#" xmlns:w14="#, r#" xmlns:mc="#);
    assert_eq!(out.matches(a).count(), 2);
    assert_eq!(out.matches(b).count(), 1);
    assert_eq!(out.len(), xml.len() - "<w:p/>".len() + new.len());

    let out = set(&xml, attr("//w:p", "w14:paraId", "0A")).unwrap();
    assert!(
        out.contains(&format!(r#"<w:p xmlns:w14="{W14}" w14:paraId="0A"/>"#)),
        "{out}"
    );
    // the same attribute under another prefix is changed, not doubled
    let other = xml.replace("<w:p/>", &format!(r#"<w:p xmlns:q="{W14}" q:paraId="1"/>"#));
    let out = set(&other, attr("//w:p", "w14:paraId", "0A")).unwrap();
    assert_eq!(out, other.replace(r#""1""#, r#""0A""#));

    let strict = r#"<w:document xmlns:w="http://purl.oclc.org/ooxml/wordprocessingml/main"/>"#;
    let out = set(strict, op("/w:document", Append, Some(r#"<w:x r:id=""/>"#))).unwrap();
    assert!(
        out.contains(r#"xmlns:r="http://purl.oclc.org/ooxml/officeDocument/relationships""#),
        "{out}"
    );

    let e = set(&xml, op("//w:p", Append, Some("<foo:x/>"))).unwrap_err();
    assert!(e.to_string().contains("foo"), "{e}");
}

#[test]
fn a_result_that_is_not_well_formed_is_refused_with_its_place() {
    use RawAction::*;
    for bad in [
        "<n>",
        "</n>",
        "<n></m>",
        "</_><_>",
        "<n a='1' a='2'/>",
        "<n a=1/>",
        "<n a='<'/>",
        "&nbsp;",
        "&#1;",
        "]]>",
        "<!-- -- -->",
        "<?xml version='1.0'?>",
        "\u{1}",
    ] {
        let e = set("<a><b/></a>", op("//b", InsertAfter, Some(bad))).unwrap_err();
        assert!(matches!(e, OpcError::Xml { .. }), "{bad}: {e}");
        assert!(e.to_string().contains("at byte offset"), "{bad}: {e}");
    }
    let e = set("<a><b/></a>", op("//b", InsertAfter, Some("<n></m>"))).unwrap_err();
    assert!(e.to_string().contains("offset 3"), "{e}");
    for (xpath, action) in [("//b", InsertAfter), ("/a", Replace), ("/a", InsertBefore)] {
        let e = set("<a><b/></a>", op(xpath, action, Some("<!DOCTYPE a><n/>"))).unwrap_err();
        assert!(matches!(e, OpcError::DtdForbidden(_)), "{e}");
        assert!(e.to_string().contains("offset 0"), "{e}");
    }
    // the root element can be neither removed nor joined by a second one
    assert!(set("<a/>", op("/a", Remove, None)).is_err());
    assert!(set("<a/>", op("/a", InsertAfter, Some("<b/>"))).is_err());
    // what is wrong elsewhere in the part is found too
    let e = set("<a><b/><c></a>", op("//b", Remove, None)).unwrap_err();
    assert!(e.to_string().contains("at byte offset"), "{e}");
}

#[test]
fn check_xml_covers_the_whole_document() {
    let good = ["<a/>", "\u{feff}<?xml version=\"1.0\"?><!--c--><?p q?>\n<a b='&#x41;&lt;' xml:space='preserve'><![CDATA[<]]>&amp;</a>\n<!--d-->"];
    for xml in good {
        check_xml("a.xml", xml.as_bytes()).unwrap();
    }
    let bad = [
        "",
        "<!--c-->",
        "<a/><b/>",
        "<a/>x",
        "x<a/>",
        "<a>",
        "<a><b></a></b>",
        " <?xml version='1.0'?><a/>",
        "<a b='1'c='2'/>",
        "<q:a/>",
        "<a q:b=''/>",
        "<a xmlns:p='u' xmlns:q='u' p:b='' q:b=''/>",
        "<a>&x;</a>",
        "<a>&</a>",
        "<a/>&amp;",
    ];
    for xml in bad {
        let e = check_xml("a.xml", xml.as_bytes()).unwrap_err();
        assert!(
            e.to_string()
                .starts_with("a.xml: malformed XML: at byte offset "),
            "{xml}: {e}"
        );
    }
    let e = check_xml("a.xml", b"<a>\xff</a>").unwrap_err();
    assert!(matches!(e, OpcError::InvalidUtf8 { .. }));
    let e = check_xml("a.xml", b"<!DOCTYPE a [<!ENTITY x 'y'>]><a/>").unwrap_err();
    assert!(matches!(e, OpcError::DtdForbidden(_)));
}

fn added(parent: &str, part: &str, content_type: &str, bytes: &[u8]) -> AddPart {
    AddPart {
        parent_part: parent.into(),
        part_path: part.into(),
        content_type: content_type.into(),
        rel_type: format!("{REL}/image"),
        bytes: bytes.into(),
    }
}

fn save(p: &OpcPackage, patch: &PackagePatch) -> OpcPackage {
    OpcPackage::from_bytes(
        p.save_patched_to_bytes(patch).unwrap(),
        OpcConfig::default(),
    )
    .unwrap()
}

#[test]
fn add_part_writes_the_part_its_type_and_its_relationship() {
    let bytes = b"\x89PNG\0<not xml";
    let p = doc();
    let (patch, part) = add_part(
        &p,
        &added(
            "/word/DOCUMENT.xml",
            "/word/media/i.png",
            "image/png",
            bytes,
        ),
    )
    .unwrap();
    let want = AddedPart {
        parent_part: DOC.into(),
        part_path: "word/media/i.png".into(),
        rel_id: "rId1".into(),
    };
    assert_eq!(part, want);
    let p = save(&p, &patch);
    assert_eq!(p.read_part("word/media/i.png").unwrap(), bytes);
    let types = p.read_part_xml_utf8("[Content_Types].xml").unwrap();
    assert!(
        types.contains(r#"PartName="/word/media/i.png" ContentType="image/png""#),
        "{types}"
    );

    // the next id, and targets relative to the folder of the parent
    let (patch, part) = add_part(
        &p,
        &added(DOC, "customXml/item1.xml", "application/xml", b"<a/>"),
    )
    .unwrap();
    assert_eq!(part.rel_id, "rId2");
    let p = save(&p, &patch);
    let rels = parse_relationships(RELS, &p.read_part(RELS).unwrap()).unwrap();
    let targets: Vec<_> = rels.iter().map(|r| r.target.as_str()).collect();
    assert_eq!(targets, ["media/i.png", "../customXml/item1.xml"]);
    let (patch, _) = add_part(&p, &added("", "docProps/x.bin", "a/b", b"")).unwrap();
    let p = save(&p, &patch);
    assert_eq!(p.audit_relationships().unwrap(), []);
    assert_eq!(p.read_part("docProps/x.bin").unwrap(), b"");
}

#[test]
fn add_part_refuses_bad_xml_and_bad_names() {
    let p = doc();
    let try_add =
        |part: &str, ty: &str, bytes: &[u8]| add_part(&p, &added(DOC, part, ty, bytes)).map(drop);
    for ty in [
        "application/x+xml",
        "application/xml",
        "TEXT/XML; charset=utf-8",
    ] {
        let e = try_add("word/n.xml", ty, b"<root><item></root>").unwrap_err();
        assert!(
            matches!(e, OpcError::Xml { .. }) && e.to_string().contains("byte offset"),
            "{e}"
        );
        let e = try_add("word/n.xml", ty, b"<!DOCTYPE a><a/>").unwrap_err();
        assert!(matches!(e, OpcError::DtdForbidden(_)), "{e}");
    }
    try_add(
        "word/n.bin",
        "application/octet-stream",
        b"<root><item></root>",
    )
    .unwrap();
    for name in [
        "",
        "../x.png",
        "word//x.png",
        "word/_rels/x.xml.rels",
        "[content_types].xml",
        "_xmlsignatures/s.xml",
        "word/a b.png",
        "WORD/document.XML",
    ] {
        assert!(try_add(name, "image/png", b"x").is_err(), "{name}");
    }
    assert!(matches!(
        add_part(&p, &added("word/no.xml", "word/x.png", "image/png", b"x")),
        Err(OpcError::PartNotFound(_))
    ));
}

#[test]
fn a_relationship_id_is_taken_only_while_it_leads_to_the_added_part() {
    let p = doc();
    let (patch, part) = add_part(&p, &added(DOC, "word/media/i.png", "image/png", b"x")).unwrap();
    let p = save(&p, &patch);
    let mut parts = AddedParts::default();
    parts.record(0, part);
    let mut take = attr("//w:p[1]", "r:embed", "");
    (take.attr_value, take.attr_value_from_op, take.part_path) = (None, Some(0), DOC.into());
    let xml = String::from_utf8(parts.raw_set(&p, 1, &take).unwrap().bytes).unwrap();
    assert!(
        xml.contains(&format!(r#"xmlns:r="{REL}" r:embed="rId1""#)),
        "{xml}"
    );

    let fails = |parts: &AddedParts, p: &OpcPackage, op: &RawSet, said: &str| {
        let e = parts.raw_set(p, 7, op).unwrap_err().to_string();
        assert!(e.contains("edit 7") && e.contains(said), "{e}");
    };
    let from = |n| RawSet {
        attr_value_from_op: Some(n),
        ..take.clone()
    };
    fails(&parts, &p, &from(3), "not an earlier add_part");
    let types = RawSet {
        part_path: "[Content_Types].xml".into(),
        xpath: "/ct:Types".into(),
        ..take.clone()
    };
    fails(&parts, &p, &types, "not of this part");
    // retargeted, removed or made external since
    let rels = p.read_part_xml_utf8(RELS).unwrap();
    for new in [
        rels.replace("media/i.png", "media/j.png"),
        rels.replace("rId1", "rId2"),
        rels.replace("/>", r#" TargetMode="External"/>"#),
    ] {
        let mut patch = PackagePatch::default();
        patch.replace(RELS, new);
        fails(&parts, &save(&p, &patch), &take, "no longer leads");
    }
    // deleted: a new part under the same name and id does not bring it back
    parts.part_removed("WORD/media/I.png");
    fails(&parts, &p, &take, "deleted");
}

#[test]
fn the_main_part_stays_and_a_dropped_macro_project_is_reported() {
    let rel = |id: &str, kind: &str, target: &str| {
        format!(r#"<Relationship Id="{id}" Type="{REL}/{kind}" Target="{target}"/>"#)
    };
    let rels = |list: String| {
        format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{list}</Relationships>"#
        )
    };
    let root = rels(rel("rId1", "officeDocument", "word/document.xml"));
    let main = rels(rel("rId1", "vbaProject", "vbaProject.bin") + &rel("rId2", "x", "y.xml"));
    let p = package(&[("_rels/.rels", &root), (RELS, &main)]);
    let run = |part: &str, id: &str, op: RawSet| {
        let xpath = format!("//rel:Relationship[@Id='{id}']");
        AddedParts::default().raw_set(
            &p,
            0,
            &RawSet {
                part_path: part.into(),
                xpath,
                ..op
            },
        )
    };
    assert!(run("_rels/.rels", "rId1", op("", RawAction::Remove, None)).is_err());
    assert!(run("_rels/.rels", "rId1", attr("", "Target", "word/other.xml")).is_err());
    assert!(run(
        "_rels/.rels",
        "rId1",
        attr("", "Target", "/word/document.xml")
    )
    .is_ok());
    assert!(
        run(RELS, "rId1", op("", RawAction::Remove, None))
            .unwrap()
            .drops_macros
    );
    assert!(
        !run(RELS, "rId2", op("", RawAction::Remove, None))
            .unwrap()
            .drops_macros
    );
}
