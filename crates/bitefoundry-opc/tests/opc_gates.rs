//! Phase 0 gates for `bitefoundry-opc`: lossless saves of the golden fixtures, surgical
//! calcChain cleanup, `.rels` resolution, and the security refusals. Fixtures are only read;
//! every output goes to `target/tmp/opc_gates/<test>/`.

use bitefoundry_opc::{
    parse_relationships, reject_doctype, rels_path_for, remove_content_type_override,
    remove_relationship_by_target, resolve_rel_target, xml_escape_text, OpcConfig, OpcError,
    OpcPackage, PackagePatch, DEFAULT_MAX_COMPRESSED_BYTES, DEFAULT_MAX_UNPACKED_BYTES,
};
use std::fs;
use std::io::{Cursor, Read, Write};
use std::path::{Path, PathBuf};
use std::time::Instant;
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, DateTime, ZipArchive, ZipWriter};

const SHEET: &str = "xl/worksheets/sheet1.xml";
const CALC_CHAIN_OVERRIDE: &str = r#"<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/>"#;

fn fixture(name: &str) -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("tests/fixtures")
        .join(name)
}

/// A fresh, empty output directory for one test.
fn scratch(test: &str) -> PathBuf {
    let dir = Path::new(env!("CARGO_TARGET_TMPDIR"))
        .join("opc_gates")
        .join(test);
    let _ = fs::remove_dir_all(&dir);
    fs::create_dir_all(&dir).unwrap();
    dir
}

fn open_err(opened: Result<OpcPackage, OpcError>) -> OpcError {
    match opened {
        Ok(_) => panic!("expected the package to be refused"),
        Err(e) => e,
    }
}

fn leftover_tmp(dir: &Path) -> Vec<PathBuf> {
    let paths = fs::read_dir(dir).unwrap().map(|e| e.unwrap().path());
    paths
        .filter(|p| p.extension().is_some_and(|x| x == "tmp"))
        .collect()
}

fn zip_with(entries: &[(&str, &[u8])]) -> Vec<u8> {
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    for (name, bytes) in entries {
        writer
            .start_file(
                *name,
                SimpleFileOptions::default().compression_method(CompressionMethod::Stored),
            )
            .unwrap();
        writer.write_all(bytes).unwrap();
    }
    writer.finish().unwrap().into_inner()
}

/// One entry exactly as stored: metadata plus the raw (still compressed) payload.
#[derive(Debug, PartialEq)]
struct RawEntry {
    name: String,
    method: CompressionMethod,
    crc32: u32,
    size: u64,
    modified: Option<DateTime>,
    raw: Vec<u8>,
}

fn raw_entries(zip_bytes: &[u8]) -> Vec<RawEntry> {
    let mut zip = ZipArchive::new(Cursor::new(zip_bytes)).unwrap();
    (0..zip.len())
        .map(|i| {
            let mut entry = zip.by_index_raw(i).unwrap();
            let mut raw = Vec::new();
            entry.read_to_end(&mut raw).unwrap();
            let name = entry.name().unwrap().into_owned();
            let (method, crc32, size, modified) = (
                entry.compression(),
                entry.crc32(),
                entry.size(),
                entry.last_modified(),
            );
            RawEntry {
                name,
                method,
                crc32,
                size,
                modified,
                raw,
            }
        })
        .collect()
}

/// Asserts every entry of `after` not in `changed` is raw-identical to its original; returns how many.
fn assert_untouched_identical(before: &[RawEntry], after: &[RawEntry], changed: &[&str]) -> usize {
    let untouched: Vec<_> = after
        .iter()
        .filter(|e| !changed.contains(&e.name.as_str()))
        .collect();
    for entry in &untouched {
        let original = before
            .iter()
            .find(|b| b.name == entry.name)
            .expect("entry exists in the original");
        assert_eq!(*entry, original, "{} was not raw-copied", entry.name);
    }
    untouched.len()
}

fn font_parts(entries: &[RawEntry]) -> usize {
    let is_font = |n: &str| {
        n.contains("/fonts/")
            || [".ttf", ".otf", ".odttf", ".fntdata"]
                .iter()
                .any(|x| n.ends_with(x))
    };
    entries
        .iter()
        .filter(|e| is_font(&e.name.to_ascii_lowercase()))
        .count()
}

/// `xml` with the single occurrence of `element` cut out.
fn without_once(xml: &[u8], element: &str) -> Vec<u8> {
    let text = std::str::from_utf8(xml).unwrap();
    assert_eq!(text.matches(element).count(), 1, "{element}");
    text.replacen(element, "", 1).into_bytes()
}

#[test]
fn golden_fixtures_raw_copy_every_untouched_entry() {
    let dir = scratch("golden");
    let b2 = ("<c r=\"B2\"><v>1000</v>", "<c r=\"B2\"><v>1200</v>");
    let cases = [
        ("budget_kr.xlsx", SHEET, b2),
        ("budget_excel_chart.xlsx", SHEET, b2),
        ("budget_macro.xlsm", SHEET, b2),
        (
            "contract_kr.docx",
            "word/document.xml",
            ("과(와) 체결합니다.", "과(와) 체결했습니다."),
        ),
        (
            "deck_kr.pptx",
            "ppt/slides/slide1.xml",
            ("Q4 매출: ₩10.0B", "Q4 매출: ₩12.4B"),
        ),
    ];
    for (file, part, (old, new)) in cases {
        let original = fs::read(fixture(file)).unwrap();
        let package = OpcPackage::open(fixture(file)).unwrap();
        let xml = package.read_part_xml_utf8(part).unwrap();
        assert_eq!(xml.matches(old).count(), 1, "{file}: edit anchor");
        let edited = xml.replacen(old, new, 1);
        let mut patch = PackagePatch::default();
        patch.replace(part, edited.clone());
        let out = dir.join(file);
        package.save_patched(&out, &patch).unwrap();

        let (before, after) = (
            raw_entries(&original),
            raw_entries(&fs::read(&out).unwrap()),
        );
        let names =
            |entries: &[RawEntry]| entries.iter().map(|e| e.name.clone()).collect::<Vec<_>>();
        assert_eq!(
            names(&after),
            names(&before),
            "{file}: same entries in the same order"
        );
        assert_eq!(
            assert_untouched_identical(&before, &after, &[part]),
            before.len() - 1,
            "{file}"
        );
        let find = |entries: &[RawEntry]| entries.iter().position(|e| e.name == part).unwrap();
        let (b, a) = (&before[find(&before)], &after[find(&after)]);
        assert_eq!(
            (a.method, a.modified),
            (b.method, b.modified),
            "{file}: edited part keeps method and time"
        );
        assert_eq!(
            OpcPackage::open(&out).unwrap().read_part(part).unwrap(),
            edited.as_bytes(),
            "{file}"
        );
        let added_font_parts = font_parts(&after).saturating_sub(font_parts(&before));
        assert_eq!(added_font_parts, 0, "{file}");
        assert_eq!(
            fs::read(fixture(file)).unwrap(),
            original,
            "{file}: fixture untouched"
        );
    }
}

#[test]
fn calc_chain_removal_is_surgical_and_the_rest_is_raw_copied() {
    for file in ["budget_kr.xlsx", "budget_excel_chart.xlsx"] {
        let original = fs::read(fixture(file)).unwrap();
        let package = OpcPackage::from_bytes(original.clone(), OpcConfig::default()).unwrap();
        let rels_part = rels_path_for("xl/workbook.xml");
        let rels = package.read_part(&rels_part).unwrap();
        let content_types = package.read_part("[Content_Types].xml").unwrap();

        let calc = parse_relationships(&rels_part, &rels)
            .unwrap()
            .into_iter()
            .find(|r| r.rel_type.ends_with("/calcChain"));
        let calc = calc.expect("workbook has a calcChain relationship");
        assert_eq!(
            resolve_rel_target("xl/workbook.xml", &calc.target).unwrap(),
            "xl/calcChain.xml"
        );
        let new_rels = remove_relationship_by_target(&rels, &calc.target)
            .unwrap()
            .unwrap();
        let new_content_types = remove_content_type_override(&content_types, "xl/calcChain.xml")
            .unwrap()
            .unwrap();

        let element = format!(
            r#"<Relationship Id="{}" Type="{}" Target="{}"/>"#,
            calc.id, calc.rel_type, calc.target
        );
        assert_eq!(
            new_rels,
            without_once(&rels, &element),
            "{file}: only the element is cut"
        );
        assert_eq!(
            new_content_types,
            without_once(&content_types, CALC_CHAIN_OVERRIDE),
            "{file}"
        );
        assert_eq!(
            remove_relationship_by_target(&new_rels, &calc.target).unwrap(),
            None
        );
        assert_eq!(
            remove_content_type_override(&new_content_types, "/xl/calcChain.xml").unwrap(),
            None
        );

        let mut patch = PackagePatch::default();
        patch
            .remove("xl/calcChain.xml")
            .replace(rels_part.as_str(), new_rels.clone())
            .replace("[Content_Types].xml", new_content_types.clone())
            .add(
                "customXml/item1.xml",
                format!("<bf>{}</bf>", xml_escape_text("R&D <draft>")),
            );
        let saved_bytes = package.save_patched_to_bytes(&patch).unwrap();
        let saved = OpcPackage::from_bytes(saved_bytes.clone(), OpcConfig::default()).unwrap();

        let mut expected: Vec<String> = package
            .entry_names()
            .iter()
            .filter(|n| *n != "xl/calcChain.xml")
            .cloned()
            .collect();
        expected.push("customXml/item1.xml".into());
        assert_eq!(
            saved.entry_names(),
            expected,
            "{file}: removed part gone, added part appended"
        );
        assert_eq!(saved.read_part(&rels_part).unwrap(), new_rels);
        assert_eq!(
            saved.read_part("[Content_Types].xml").unwrap(),
            new_content_types
        );
        assert_eq!(
            saved.read_part_xml_utf8("customXml/item1.xml").unwrap(),
            "<bf>R&amp;D &lt;draft&gt;</bf>"
        );
        let changed = [
            rels_part.as_str(),
            "[Content_Types].xml",
            "customXml/item1.xml",
        ];
        let compared = assert_untouched_identical(
            &raw_entries(&original),
            &raw_entries(&saved_bytes),
            &changed,
        );
        assert_eq!(compared, package.entry_names().len() - 3, "{file}");
    }
}

#[test]
fn rels_targets_resolve_inside_the_package() {
    assert_eq!(rels_path_for(""), "_rels/.rels");
    assert_eq!(
        rels_path_for("xl/workbook.xml"),
        "xl/_rels/workbook.xml.rels"
    );
    assert_eq!(
        rels_path_for("ppt/slides/slide1.xml"),
        "ppt/slides/_rels/slide1.xml.rels"
    );

    let slide = "ppt/slides/slide1.xml";
    assert_eq!(
        resolve_rel_target(slide, "../media/image.png").unwrap(),
        "ppt/media/image.png"
    );
    assert_eq!(
        resolve_rel_target(slide, "/ppt/media/image.png").unwrap(),
        "ppt/media/image.png"
    );
    assert_eq!(
        resolve_rel_target("", "xl/workbook.xml").unwrap(),
        "xl/workbook.xml"
    );
    assert_eq!(
        resolve_rel_target("xl/workbook.xml", "./worksheets/sheet1.xml").unwrap(),
        SHEET
    );
    for (source, target) in [
        ("xl/workbook.xml", "../../escape.txt"),
        (slide, "../../../escape.txt"),
        ("", "../escape.txt"),
    ] {
        let resolved = resolve_rel_target(source, target);
        assert!(
            matches!(&resolved, Err(OpcError::UnsafeEntryPath(t)) if t == target),
            "{source} + {target}: {resolved:?}"
        );
    }
    // Two folders deep, `../../` lands exactly on the package root, which is still inside.
    assert_eq!(
        resolve_rel_target(slide, "../../escape.txt").unwrap(),
        "escape.txt"
    );

    // The real deck mixes relative and absolute targets; each resolves to a part that exists.
    let deck = OpcPackage::open(fixture("deck_kr.pptx")).unwrap();
    let rels_part = rels_path_for(slide);
    let rels = parse_relationships(&rels_part, &deck.read_part(&rels_part).unwrap()).unwrap();
    assert_eq!(rels.len(), 3);
    for rel in rels {
        let part = resolve_rel_target(slide, &rel.target).unwrap();
        assert!(deck.has_part(&part), "{} -> {part}", rel.target);
    }
}

#[test]
fn unsafe_entry_paths_are_refused() {
    let err = open_err(OpcPackage::open(fixture("negative/zip_traversal.xlsx")));
    assert!(
        matches!(&err, OpcError::UnsafeEntryPath(n) if n == "../evil.txt"),
        "{err}"
    );
    for name in [
        "/abs.xml",
        "dir\\evil.xml",
        "C:evil.xml",
        "a/../../evil.xml",
        "nul\0.xml",
    ] {
        let err = open_err(OpcPackage::from_bytes(
            zip_with(&[(name, b"<x/>")]),
            OpcConfig::default(),
        ));
        assert!(
            matches!(&err, OpcError::UnsafeEntryPath(n) if n == name),
            "{name:?}: {err}"
        );
    }
    let package = OpcPackage::open(fixture("budget_kr.xlsx")).unwrap();
    let mut patch = PackagePatch::default();
    patch.add("../outside.xml", "<x/>");
    assert!(matches!(
        package.save_patched_to_bytes(&patch),
        Err(OpcError::UnsafeEntryPath(_))
    ));
}

#[test]
fn compressed_budget_rejects_oversized_file_with_path() {
    let path = fixture("budget_kr.xlsx");
    let cfg = OpcConfig {
        max_compressed_bytes: fs::metadata(&path).unwrap().len() - 1,
        ..OpcConfig::default()
    };
    let err = open_err(OpcPackage::open_with_config(&path, cfg));
    assert!(
        matches!(&err, OpcError::CompressedBudgetExceeded { path: Some(p), limit }
            if p == &path && *limit == cfg.max_compressed_bytes),
        "{err}"
    );
}

#[test]
fn compressed_budget_rejects_oversized_bytes_before_zip_parsing() {
    let cfg = OpcConfig {
        max_compressed_bytes: 3,
        ..OpcConfig::default()
    };
    let err = open_err(OpcPackage::from_bytes(vec![0; 4], cfg));
    assert!(
        matches!(
            err,
            OpcError::CompressedBudgetExceeded {
                path: None,
                limit: 3
            }
        ),
        "{err}"
    );
}

#[test]
fn compressed_budget_accepts_exact_limit_on_disk_and_in_memory() {
    assert_eq!(DEFAULT_MAX_COMPRESSED_BYTES, 512 * 1024 * 1024);
    assert_eq!(
        OpcConfig::default().max_compressed_bytes,
        DEFAULT_MAX_COMPRESSED_BYTES
    );
    let path = fixture("budget_kr.xlsx");
    let bytes = fs::read(&path).unwrap();
    let cfg = OpcConfig {
        max_compressed_bytes: bytes.len() as u64,
        ..OpcConfig::default()
    };
    OpcPackage::open_with_config(&path, cfg).unwrap();
    OpcPackage::from_bytes(bytes, cfg).unwrap();
}

#[test]
fn zip_bomb_is_refused_while_streaming() {
    let path = scratch("bomb").join("bomb.xlsx");
    let mut writer = ZipWriter::new(fs::File::create(&path).unwrap());
    writer
        .start_file("[Content_Types].xml", SimpleFileOptions::default())
        .unwrap();
    writer.write_all(b"<Types/>").unwrap();
    writer
        .start_file("xl/worksheets/bomb.xml", SimpleFileOptions::default())
        .unwrap();
    let zeros = vec![0u8; 1 << 20];
    for _ in 0..600 {
        writer.write_all(&zeros).unwrap();
    }
    writer.finish().unwrap();
    let on_disk = fs::metadata(&path).unwrap().len();
    assert!(
        on_disk < 2 << 20,
        "600 MiB of zeros compress to {on_disk} bytes"
    );

    let started = Instant::now();
    let err = open_err(OpcPackage::open(&path));
    let refused_in = started.elapsed();
    let bomb = "xl/worksheets/bomb.xml";
    assert!(
        matches!(&err, OpcError::UnpackedBudgetExceeded { entry, limit } if entry == bomb && *limit == DEFAULT_MAX_UNPACKED_BYTES),
        "{err}"
    );
    eprintln!("600 MiB bomb ({on_disk} bytes on disk) refused in {refused_in:?}: {err}");

    // The budget is shared by all entries: no single part of this workbook reaches 4 KiB.
    let small = OpcConfig {
        max_unpacked_bytes: 4096,
        ..OpcConfig::default()
    };
    let err = open_err(OpcPackage::open_with_config(
        fixture("budget_kr.xlsx"),
        small,
    ));
    assert!(
        matches!(err, OpcError::UnpackedBudgetExceeded { limit: 4096, .. }),
        "{err}"
    );
}

#[test]
fn doctype_is_refused_on_read_and_on_save() {
    let xxe = OpcPackage::open(fixture("negative/xxe_dtd.docx")).unwrap();
    let read = xxe.read_part_xml_utf8("word/document.xml");
    assert!(
        matches!(&read, Err(OpcError::DtdForbidden(p)) if p == "word/document.xml"),
        "{read:?}"
    );

    let dir = scratch("doctype");
    let path = dir.join("contract.docx");
    fs::copy(fixture("contract_kr.docx"), &path).unwrap();
    let original = fs::read(&path).unwrap();
    let package = OpcPackage::open(&path).unwrap();
    let mut patch = PackagePatch::default();
    patch.replace(
        "word/document.xml",
        xxe.read_part("word/document.xml").unwrap(),
    );
    assert!(matches!(
        package.save_patched(&path, &patch),
        Err(OpcError::DtdForbidden(_))
    ));
    assert_eq!(fs::read(&path).unwrap(), original);
    assert_eq!(leftover_tmp(&dir), Vec::<PathBuf>::new());

    let dtd = br#"<?xml version="1.0"?><!DOCTYPE r [<!ENTITY x "y">]><Relationships/>"#;
    assert!(matches!(
        reject_doctype("a.xml", dtd),
        Err(OpcError::DtdForbidden(_))
    ));
    assert!(matches!(
        parse_relationships("_rels/.rels", dtd),
        Err(OpcError::DtdForbidden(_))
    ));
    assert!(matches!(
        remove_relationship_by_target(dtd, "x"),
        Err(OpcError::DtdForbidden(_))
    ));
    assert!(matches!(
        remove_content_type_override(dtd, "x"),
        Err(OpcError::DtdForbidden(_))
    ));
}

#[test]
fn signed_packages_refuse_every_save_and_stay_byte_identical() {
    let dir = scratch("signed");
    let signed = dir.join("signed_doc.docx");
    fs::copy(fixture("negative/signed_doc.docx"), &signed).unwrap();

    // A signature stored outside `_xmlsignatures/`: only the package origin relationship shows it.
    let custom = dir.join("custom_path_signature.docx");
    let contract = OpcPackage::open(fixture("contract_kr.docx")).unwrap();
    let origin = r#"<Relationship Id="rIdSig" Type="http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin" Target="custom/sig/origin.sigs"/></Relationships>"#;
    let rels = contract
        .read_part_xml_utf8("_rels/.rels")
        .unwrap()
        .replacen("</Relationships>", origin, 1);
    let mut patch = PackagePatch::default();
    patch
        .replace("_rels/.rels", rels)
        .add("custom/sig/origin.sigs", Vec::new())
        .add("custom/sig/sig1.xml", "<Signature/>");
    contract.save_patched(&custom, &patch).unwrap();

    for path in [&signed, &custom] {
        let original = fs::read(path).unwrap();
        let package = OpcPackage::open(path).unwrap();
        let why = package
            .is_digitally_signed()
            .unwrap()
            .expect("signature detected");
        let mut edit = PackagePatch::default();
        edit.replace(
            "word/document.xml",
            package.read_part("word/document.xml").unwrap(),
        );
        assert!(
            matches!(
                package.save_patched(path, &edit),
                Err(OpcError::DigitallySigned(_))
            ),
            "{why}"
        );
        assert!(
            matches!(
                package.save_patched_to_bytes(&edit),
                Err(OpcError::DigitallySigned(_))
            ),
            "{why}"
        );
        assert_eq!(
            fs::read(path).unwrap(),
            original,
            "{why}: original bytes unchanged"
        );
    }
    let custom_package = OpcPackage::open(&custom).unwrap();
    assert!(!custom_package
        .entry_names()
        .iter()
        .any(|n| n.starts_with("_xmlsignatures/")));
    assert_eq!(
        custom_package.is_digitally_signed().unwrap().as_deref(),
        Some("_rels/.rels relationship rIdSig -> custom/sig/origin.sigs")
    );
    assert_eq!(leftover_tmp(&dir), Vec::<PathBuf>::new());
}

#[test]
fn duplicate_entries_are_refused() {
    // `ZipWriter` refuses duplicates, so write two names and rename the second one in place.
    let mut forged = zip_with(&[("xl/a.xml", b"<a/>"), ("xl/b.xml", b"<b/>")]);
    let at: Vec<usize> = forged
        .windows(8)
        .enumerate()
        .filter(|(_, w)| *w == b"xl/b.xml")
        .map(|(i, _)| i)
        .collect();
    assert_eq!(at.len(), 2, "local header and central directory");
    for i in at {
        forged[i..i + 8].copy_from_slice(b"xl/a.xml");
    }
    let err = open_err(OpcPackage::from_bytes(forged, OpcConfig::default()));
    assert!(matches!(err, OpcError::DuplicatePart(_)), "{err}");

    // OPC part names are case-insensitive, so these two entries are the same part.
    let bytes = zip_with(&[("xl/workbook.xml", b"<a/>"), ("xl/Workbook.xml", b"<b/>")]);
    let err = open_err(OpcPackage::from_bytes(bytes, OpcConfig::default()));
    assert!(
        matches!(&err, OpcError::DuplicatePart(n) if n == "xl/Workbook.xml"),
        "{err}"
    );

    let package = OpcPackage::open(fixture("budget_kr.xlsx")).unwrap();
    let mut patch = PackagePatch::default();
    patch.add("xl/Styles.xml", "<x/>");
    assert!(
        matches!(package.save_patched_to_bytes(&patch), Err(OpcError::DuplicatePart(n)) if n == "xl/Styles.xml")
    );
    let mut patch = PackagePatch::default();
    patch.replace("xl/missing.xml", "<x/>");
    assert!(
        matches!(package.save_patched_to_bytes(&patch), Err(OpcError::PartNotFound(n)) if n == "xl/missing.xml")
    );
}

#[test]
fn in_place_save_replaces_the_file_atomically() {
    let dir = scratch("in_place");
    let path = dir.join("budget.xlsx");
    fs::copy(fixture("budget_kr.xlsx"), &path).unwrap();
    let package = OpcPackage::open(&path).unwrap();
    let mut patch = PackagePatch::default();
    patch.replace(
        SHEET,
        package
            .read_part_xml_utf8(SHEET)
            .unwrap()
            .replace("<v>1000</v>", "<v>1200</v>"),
    );

    package.save_patched(&path, &patch).unwrap();
    assert!(OpcPackage::open(&path)
        .unwrap()
        .read_part_xml_utf8(SHEET)
        .unwrap()
        .contains("<v>1200</v>"));
    assert_eq!(
        fs::read(&path).unwrap(),
        package.save_patched_to_bytes(&patch).unwrap(),
        "file and bytes saves agree"
    );
    assert_eq!(leftover_tmp(&dir), Vec::<PathBuf>::new());
}

#[test]
fn failed_save_leaves_the_original_untouched() {
    let dir = scratch("failed_save");
    let path = dir.join("deck.pptx");
    fs::copy(fixture("deck_kr.pptx"), &path).unwrap();
    let original = fs::read(&path).unwrap();
    let package = OpcPackage::open(&path).unwrap();
    let slide = "ppt/slides/slide1.xml";
    let mut patch = PackagePatch::default();
    patch.replace(
        slide,
        package
            .read_part_xml_utf8(slide)
            .unwrap()
            .replace("₩10.0B", "₩12.4B"),
    );

    // The whole temp file is written, then the final rename fails: `dst` is a directory.
    let blocked = dir.join("blocked.pptx");
    fs::create_dir(&blocked).unwrap();
    fs::write(blocked.join("keep.txt"), "x").unwrap();
    let err = package.save_patched(&blocked, &patch).unwrap_err();
    assert!(
        matches!(&err, OpcError::Io { path: Some(p), .. } if *p == blocked),
        "{err}"
    );
    assert!(blocked.join("keep.txt").is_file());

    // Office keeps an open document locked like this; replacing it must fail cleanly.
    #[cfg(windows)]
    {
        use std::os::windows::fs::OpenOptionsExt;
        let lock = fs::OpenOptions::new()
            .read(true)
            .share_mode(0)
            .open(&path)
            .unwrap();
        let err = package.save_patched(&path, &patch).unwrap_err();
        assert!(
            matches!(&err, OpcError::Io { path: Some(p), .. } if *p == path),
            "{err}"
        );
        drop(lock);
    }
    assert_eq!(
        fs::read(&path).unwrap(),
        original,
        "original bytes unchanged"
    );
    assert_eq!(
        leftover_tmp(&dir),
        Vec::<PathBuf>::new(),
        "temp files cleaned up"
    );

    // With the lock gone the same in-place save succeeds.
    package.save_patched(&path, &patch).unwrap();
    assert!(OpcPackage::open(&path)
        .unwrap()
        .read_part_xml_utf8(slide)
        .unwrap()
        .contains("₩12.4B"));
}

#[test]
fn strip_signatures_handles_bom_and_custom_origin_graph() {
    use bitefoundry_opc::{
        add_relationship, ensure_content_type_default, ensure_content_type_override,
        ContentTypeUpdate,
    };

    // 1. Real signed_doc.docx has UTF-8 BOMs in `_rels/.rels` and `[Content_Types].xml`.
    let signed = OpcPackage::open(fixture("negative/signed_doc.docx")).unwrap();
    assert!(signed.is_digitally_signed().unwrap().is_some());
    assert!(signed
        .read_part("_rels/.rels")
        .unwrap()
        .starts_with(b"\xEF\xBB\xBF"));
    assert!(signed
        .read_part("[Content_Types].xml")
        .unwrap()
        .starts_with(b"\xEF\xBB\xBF"));

    let mut patch = PackagePatch::default();
    patch.strip_signatures();
    let stripped_bytes = signed.save_patched_to_bytes(&patch).unwrap();
    let reopened = OpcPackage::from_bytes(stripped_bytes, OpcConfig::default()).unwrap();
    assert!(reopened.is_digitally_signed().unwrap().is_none());
    assert!(!reopened
        .entry_names()
        .iter()
        .any(|n| n.to_ascii_lowercase().starts_with("_xmlsignatures/")));
    let rels_xml = reopened.read_part_xml_utf8("_rels/.rels").unwrap();
    assert!(!rels_xml.contains("digital-signature/origin"));
    let ct_xml = reopened.read_part_xml_utf8("[Content_Types].xml").unwrap();
    assert!(!ct_xml.contains("_xmlsignatures"));

    // 2. Custom-path signature graph (origin -> sig -> cert + paired tags + image content-type edit).
    let contract = OpcPackage::open(fixture("contract_kr.docx")).unwrap();
    let root_rels = contract.read_part("_rels/.rels").unwrap();
    let root_rels_sig = add_relationship(
        &root_rels,
        "rIdSig",
        "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin",
        "custom/sig/origin.sigs",
    )
    .unwrap();
    let origin_rels = br#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/signature" Target="sig1.xml"></Relationship></Relationships>"#;
    let sig_rels = br#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdC" Type="http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/certificate" Target="cert1.cer"/></Relationships>"#;
    let ct = contract.read_part("[Content_Types].xml").unwrap();
    let ct_with_sig = ensure_content_type_override(&ct, "/custom/sig/sig1.xml", "application/xml")
        .unwrap()
        .unwrap();
    let mut make_custom = PackagePatch::default();
    make_custom
        .replace("_rels/.rels", root_rels_sig)
        .replace("[Content_Types].xml", ct_with_sig)
        .add("custom/sig/origin.sigs", Vec::new())
        .add("custom/sig/_rels/origin.sigs.rels", origin_rels.to_vec())
        .add("custom/sig/sig1.xml", b"<Signature/>".to_vec())
        .add("custom/sig/_rels/sig1.xml.rels", sig_rels.to_vec())
        .add("custom/sig/cert1.cer", b"CERT".to_vec());
    let custom_bytes = contract.save_patched_to_bytes(&make_custom).unwrap();
    let custom_pkg = OpcPackage::from_bytes(custom_bytes, OpcConfig::default()).unwrap();
    assert!(custom_pkg.is_digitally_signed().unwrap().is_some());

    // Compose signature stripping with a pending `[Content_Types].xml` PNG Default addition.
    let ct2 = custom_pkg.read_part("[Content_Types].xml").unwrap();
    let ContentTypeUpdate::Updated(ct_png) =
        ensure_content_type_default(&ct2, "png", "image/png").unwrap()
    else {
        panic!("expected png default to be added");
    };
    let mut strip_patch = PackagePatch::default();
    strip_patch
        .replace("[Content_Types].xml", ct_png)
        .strip_signatures();
    let clean_bytes = custom_pkg.save_patched_to_bytes(&strip_patch).unwrap();
    let clean_pkg = OpcPackage::from_bytes(clean_bytes, OpcConfig::default()).unwrap();
    assert!(clean_pkg.is_digitally_signed().unwrap().is_none());
    for gone in [
        "custom/sig/origin.sigs",
        "custom/sig/_rels/origin.sigs.rels",
        "custom/sig/sig1.xml",
        "custom/sig/_rels/sig1.xml.rels",
        "custom/sig/cert1.cer",
    ] {
        assert!(!clean_pkg.has_part(gone), "expected {gone} to be stripped");
    }
    let final_ct = clean_pkg.read_part_xml_utf8("[Content_Types].xml").unwrap();
    assert!(final_ct.contains(r#"Extension="png""#));
    assert!(!final_ct.contains("custom/sig/sig1.xml"));
}

#[test]
fn create_and_manifest_splice_helpers_handle_bom_empty_roots_and_conflicts() {
    use bitefoundry_opc::{
        add_relationship, ensure_content_type_default, ensure_content_type_override,
        ContentTypeUpdate,
    };

    let empty_rels = b"\xEF\xBB\xBF<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"/>";
    let with_rel = add_relationship(empty_rels, "rId1", "urn:test", "media/a&b.png").unwrap();
    let parsed = parse_relationships("t.rels", &with_rel).unwrap();
    assert_eq!(parsed.len(), 1);
    assert_eq!(parsed[0].target, "media/a&b.png");

    let ct = b"\xEF\xBB\xBF<?xml version=\"1.0\" encoding=\"UTF-8\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"xml\" ContentType=\"application/xml\"/></Types>";
    assert_eq!(
        ensure_content_type_default(ct, "XML", "application/xml").unwrap(),
        ContentTypeUpdate::Unchanged
    );
    assert!(matches!(
        ensure_content_type_default(ct, "xml", "text/xml").unwrap(),
        ContentTypeUpdate::Conflict { existing } if existing == "application/xml"
    ));
    let ContentTypeUpdate::Updated(ct2) =
        ensure_content_type_default(ct, "png", "image/png").unwrap()
    else {
        panic!("expected Updated");
    };
    let ct3 = ensure_content_type_override(&ct2, "word/media/image1.png", "image/png")
        .unwrap()
        .unwrap();
    assert!(
        ensure_content_type_override(&ct3, "/word/media/image1.png", "image/png")
            .unwrap()
            .is_none()
    );

    let created =
        OpcPackage::create(&[("[Content_Types].xml", &ct3), ("_rels/.rels", &with_rel)]).unwrap();
    assert!(created.has_part("[Content_Types].xml"));
    assert!(created.has_part("_rels/.rels"));
}
