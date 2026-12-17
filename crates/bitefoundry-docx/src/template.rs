//! Template instantiation: a new `.docx` / `.docm` from a `.dotx` / `.dotm` package. The main part's
//! content type becomes the document one, and a macro-free output drops the VBA project with
//! the parts it owns; every other part is copied as it is.

use crate::types::{DocxError, EditOptions};
use crate::DocxDocument;
use bitefoundry_opc::{
    ensure_content_type_override, parse_relationships, rels_path_for, remove_content_type_default,
    remove_content_type_override, remove_relationship_by_id, resolve_rel_target, OpcError,
    OpcPackage, PackagePatch, Relationship,
};
use std::fs::{self, OpenOptions};
use std::io::{self, Write};
use std::path::Path;

const CONTENT_TYPES: &str = "[Content_Types].xml";
const DOCUMENT_CT: &str =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";
const MACRO_DOCUMENT_CT: &str = "application/vnd.ms-word.document.macroEnabled.main+xml";

pub(crate) fn instantiate_bytes(
    doc: &DocxDocument,
    keep_macros: bool,
    opts: &EditOptions,
) -> Result<Vec<u8>, DocxError> {
    let patch = build_patch(doc, keep_macros, opts)?;
    Ok(doc.package.save_patched_to_bytes(&patch)?)
}

pub(crate) fn build_patch(
    doc: &DocxDocument,
    keep_macros: bool,
    opts: &EditOptions,
) -> Result<PackagePatch, DocxError> {
    let mut patch = PackagePatch::default();
    let mut types = doc.package.read_part(CONTENT_TYPES)?;
    if !keep_macros {
        strip_macros(doc, &mut patch, &mut types)?;
    }
    let content_type = if keep_macros {
        MACRO_DOCUMENT_CT
    } else {
        DOCUMENT_CT
    };
    if let Some(swapped) = ensure_content_type_override(&types, &doc.main_part, content_type)? {
        types = swapped;
    }
    patch.replace(CONTENT_TYPES, types);
    if opts.strip_signatures && doc.outline.digitally_signed {
        patch.strip_signatures();
    }
    crate::protection::strip_if_forced(doc, opts, &mut patch)?;
    Ok(patch)
}

/// Writes the instantiated document to `dst`, which must not exist yet; a `.docm` destination
/// keeps macros, any other extension strips them. Nothing is created when instantiation fails.
pub(crate) fn instantiate_save(
    doc: &DocxDocument,
    dst: &Path,
    opts: &EditOptions,
) -> Result<(), DocxError> {
    let io_error = |source: io::Error| {
        DocxError::Opc(OpcError::Io {
            path: Some(dst.to_path_buf()),
            source,
        })
    };
    if dst.symlink_metadata().is_ok() {
        return Err(io_error(io::Error::new(
            io::ErrorKind::AlreadyExists,
            "destination already exists; refusing to overwrite it",
        )));
    }
    let keep_macros = dst
        .extension()
        .is_some_and(|ext| ext.eq_ignore_ascii_case("docm"));
    let bytes = instantiate_bytes(doc, keep_macros, opts)?;
    // create_new closes the gap between the check above and the write.
    let mut file = OpenOptions::new()
        .write(true)
        .create_new(true)
        .open(dst)
        .map_err(io_error)?;
    let written = file.write_all(&bytes).and_then(|()| file.sync_all());
    drop(file);
    written.map_err(|e| {
        let _ = fs::remove_file(dst);
        io_error(e)
    })
}

/// Stages the removal of every VBA project related from the main part, with the supplemental
/// data and signature parts each project's own relationships name, their `.rels`, overrides and
/// the main part's relationships to them. `<Default Extension="bin">` goes only when no `.bin`
/// part is left to need it.
fn strip_macros(
    doc: &DocxDocument,
    patch: &mut PackagePatch,
    types: &mut Vec<u8>,
) -> Result<(), DocxError> {
    let package = &doc.package;
    let Some(main_rels) = entry_name(package, &rels_path_for(&doc.main_part)) else {
        return Ok(());
    };
    let mut rels_xml = package.read_part(main_rels)?;
    let mut vba_parts = Vec::new();
    for rel in parse_relationships(main_rels, &rels_xml)? {
        if is_external(&rel) || !rel.rel_type.ends_with("/vbaProject") {
            continue;
        }
        if let Some(cut) = remove_relationship_by_id(&rels_xml, &rel.id)? {
            rels_xml = cut;
        }
        let project = resolve_rel_target(&doc.main_part, &rel.target)?;
        if let Some(project_rels) = entry_name(package, &rels_path_for(&project)) {
            for owned in parse_relationships(project_rels, &package.read_part(project_rels)?)? {
                let kind = owned.rel_type.rsplit('/').next().unwrap_or_default();
                if !is_external(&owned)
                    && (kind == "wordVbaData" || kind.starts_with("vbaProjectSignature"))
                {
                    vba_parts.push(resolve_rel_target(&project, &owned.target)?);
                }
            }
        }
        vba_parts.push(project);
    }
    if vba_parts.is_empty() {
        return Ok(());
    }
    patch.replace(main_rels, rels_xml);
    for part in &vba_parts {
        if let Some(cut) = remove_content_type_override(types, part)? {
            *types = cut;
        }
        for name in [part.clone(), rels_path_for(part)] {
            if let Some(entry) = entry_name(package, &name) {
                patch.remove(entry);
            }
        }
    }
    let is_bin = |name: &str| {
        Path::new(name)
            .extension()
            .is_some_and(|ext| ext.eq_ignore_ascii_case("bin"))
    };
    let mut kept = package.entry_names().iter();
    if !kept.any(|name| is_bin(name) && !patch.removed.contains(name)) {
        if let Some(cut) = remove_content_type_default(types, "bin")? {
            *types = cut;
        }
    }
    Ok(())
}

/// The package entry named `part`, compared ASCII case-insensitively as OPC part names are.
fn entry_name<'a>(package: &'a OpcPackage, part: &str) -> Option<&'a str> {
    let mut names = package.entry_names().iter();
    names
        .find(|name| name.eq_ignore_ascii_case(part))
        .map(String::as_str)
}

fn is_external(rel: &Relationship) -> bool {
    rel.target_mode
        .as_deref()
        .is_some_and(|mode| mode.eq_ignore_ascii_case("External"))
}
