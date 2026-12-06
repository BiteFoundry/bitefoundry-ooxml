//! Lossless OPC (ZIP) package access for the BiteFoundry OOXML format crates.
//!
//! [`OpcPackage`] checks every entry when a package is opened (safe names, no duplicates, a
//! streamed unpacked-size budget). Saving raw-copies every entry the [`PackagePatch`] does not
//! touch, so its compressed bytes, CRC32, compression method and timestamps stay byte-identical.
//!
//! ```
//! use bitefoundry_opc::{parse_relationships, rels_path_for, resolve_rel_target};
//! use bitefoundry_opc::{OpcConfig, OpcPackage, PackagePatch};
//!
//! # fn main() -> Result<(), bitefoundry_opc::OpcError> {
//! let package = OpcPackage::open("tests/fixtures/budget_kr.xlsx")?;
//! let rels_part = rels_path_for("xl/workbook.xml");
//! let rels = parse_relationships(&rels_part, &package.read_part(&rels_part)?)?;
//! let sheet = resolve_rel_target("xl/workbook.xml", &rels[0].target)?;
//! assert_eq!(sheet, "xl/worksheets/sheet1.xml");
//!
//! let xml = package.read_part_xml_utf8(&sheet)?;
//! let mut patch = PackagePatch::default();
//! patch.replace(&sheet, xml.replace("<v>1000</v>", "<v>1200</v>"));
//! let saved = OpcPackage::from_bytes(package.save_patched_to_bytes(&patch)?, OpcConfig::default())?;
//! assert!(saved.read_part_xml_utf8(&sheet)?.contains("<v>1200</v>"));
//! # Ok(())
//! # }
//! ```

use quick_xml::events::attributes::Attribute;
use quick_xml::events::Event;
use quick_xml::{Reader, XmlVersion};
use std::borrow::Cow;
use std::collections::{BTreeMap, BTreeSet, HashSet};
use std::fmt;
use std::fs::{self, File, OpenOptions};
use std::io::{self, Cursor, Read, Write};
use std::ops::Range;
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicU64, Ordering};
use std::sync::Arc;
use zip::result::ZipError;
use zip::write::SimpleFileOptions;
use zip::{ZipArchive, ZipWriter};

/// Default total number of bytes all entries of one package may inflate to (512 MiB).
pub const DEFAULT_MAX_UNPACKED_BYTES: u64 = 512 * 1024 * 1024;

const SIGNATURE_PREFIX: &str = "_xmlsignatures/";
const SIGNATURE_ORIGIN_SUFFIX: &str = "/digital-signature/origin";

/// Limits applied while a package is opened.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct OpcConfig {
    /// Total bytes all entries may inflate to. Counted while streaming; nothing is buffered.
    pub max_unpacked_bytes: u64,
}

impl Default for OpcConfig {
    fn default() -> Self {
        Self {
            max_unpacked_bytes: DEFAULT_MAX_UNPACKED_BYTES,
        }
    }
}

/// Why a package could not be read, checked or saved.
#[derive(Debug)]
pub enum OpcError {
    /// File-system or stream failure; `path` is the file or ZIP entry involved.
    Io {
        path: Option<PathBuf>,
        source: io::Error,
    },
    /// The ZIP container is malformed or uses an unsupported feature.
    Zip(ZipError),
    /// An entry or part name that could leave the package root.
    UnsafeEntryPath(String),
    /// Two entries name the same part (OPC compares part names case-insensitively).
    DuplicatePart(String),
    /// The package inflates to more than `limit` bytes; `entry` is where the budget ran out.
    UnpackedBudgetExceeded { entry: String, limit: u64 },
    /// The package is digitally signed; any edit would invalidate the signature.
    DigitallySigned(String),
    /// An XML part declares `<!DOCTYPE>`; DTDs and entities are never processed.
    DtdForbidden(String),
    /// The named part is not in the package.
    PartNotFound(String),
    /// The part is not UTF-8.
    InvalidUtf8 {
        part: String,
        source: std::str::Utf8Error,
    },
    /// The part is not well-formed XML.
    Xml { part: String, message: String },
}

impl fmt::Display for OpcError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Io {
                path: Some(path),
                source,
            } => write!(f, "{}: {source}", path.display()),
            Self::Io { path: None, source } => write!(f, "I/O error: {source}"),
            Self::Zip(e) => write!(f, "invalid ZIP package: {e}"),
            Self::UnsafeEntryPath(name) => write!(f, "unsafe entry path {name:?}"),
            Self::DuplicatePart(name) => write!(f, "duplicate part: {name}"),
            Self::UnpackedBudgetExceeded { entry, limit } => {
                write!(
                    f,
                    "{entry}: package unpacks to more than the {limit}-byte budget"
                )
            }
            Self::DigitallySigned(why) => {
                write!(
                    f,
                    "package is digitally signed ({why}); editing would invalidate it"
                )
            }
            Self::DtdForbidden(part) => {
                write!(f, "{part}: <!DOCTYPE> is not allowed in OOXML parts")
            }
            Self::PartNotFound(part) => write!(f, "part {part:?} not found in package"),
            Self::InvalidUtf8 { part, source } => write!(f, "{part}: not UTF-8: {source}"),
            Self::Xml { part, message } => write!(f, "{part}: malformed XML: {message}"),
        }
    }
}

/// `Display` already includes the underlying error, so `source()` stays `None` (no duplicate
/// lines when the error is reported as a chain).
impl std::error::Error for OpcError {}

impl From<io::Error> for OpcError {
    fn from(source: io::Error) -> Self {
        Self::Io { path: None, source }
    }
}

impl From<ZipError> for OpcError {
    fn from(e: ZipError) -> Self {
        Self::Zip(e)
    }
}

/// A checked OPC package, held in memory as its original (compressed) bytes.
pub struct OpcPackage {
    bytes: Arc<[u8]>,
    zip: ZipArchive<Cursor<Arc<[u8]>>>,
    names: Vec<String>,
}

impl OpcPackage {
    /// Opens and checks the package at `path` with [`OpcConfig::default`].
    pub fn open(path: impl AsRef<Path>) -> Result<Self, OpcError> {
        Self::open_with_config(path, OpcConfig::default())
    }

    /// Opens and checks the package at `path`.
    pub fn open_with_config(path: impl AsRef<Path>, cfg: OpcConfig) -> Result<Self, OpcError> {
        let path = path.as_ref();
        let bytes = fs::read(path).map_err(|e| io_error(path, e))?;
        Self::from_bytes(bytes, cfg)
    }

    /// Checks every entry: a safe name, no duplicate part, and the total inflated size streamed
    /// through `cfg.max_unpacked_bytes` (reading each entry to its end also verifies its CRC32).
    pub fn from_bytes(bytes: Vec<u8>, cfg: OpcConfig) -> Result<Self, OpcError> {
        let bytes = Arc::<[u8]>::from(bytes);
        let mut zip = ZipArchive::new(Cursor::new(Arc::clone(&bytes)))?;
        if zip.has_duplicate_names() {
            return Err(OpcError::DuplicatePart(
                "two ZIP entries have the same name".into(),
            ));
        }
        let mut names = Vec::with_capacity(zip.len());
        let mut seen = HashSet::new();
        let mut left = cfg.max_unpacked_bytes;
        for index in 0..zip.len() {
            let entry = zip.by_index(index)?;
            let name = entry.name()?.into_owned();
            check_entry_name(&name)?;
            if !seen.insert(name.to_ascii_lowercase()) {
                return Err(OpcError::DuplicatePart(name));
            }
            let inflated = io::copy(&mut entry.take(left.saturating_add(1)), &mut io::sink())
                .map_err(|e| io_error(name.as_str(), e))?;
            if inflated > left {
                return Err(OpcError::UnpackedBudgetExceeded {
                    entry: name,
                    limit: cfg.max_unpacked_bytes,
                });
            }
            left -= inflated;
            names.push(name);
        }
        Ok(Self { bytes, zip, names })
    }

    /// The original compressed package bytes.
    pub fn source_bytes(&self) -> &[u8] {
        &self.bytes
    }

    /// Entry names in archive order.
    pub fn entry_names(&self) -> &[String] {
        &self.names
    }

    /// Whether an entry with exactly this name exists.
    pub fn has_part(&self, name: &str) -> bool {
        self.names.iter().any(|n| n == name)
    }

    /// The inflated bytes of part `name`.
    pub fn read_part(&self, name: &str) -> Result<Vec<u8>, OpcError> {
        let index = self.index_of(name)?;
        let mut zip = self.zip.clone();
        let mut bytes = Vec::new();
        let mut entry = zip.by_index(index)?;
        entry
            .read_to_end(&mut bytes)
            .map_err(|e| io_error(name, e))?;
        Ok(bytes)
    }

    /// Part `name` as UTF-8 XML text; refuses a part that declares `<!DOCTYPE>`.
    pub fn read_part_xml_utf8(&self, name: &str) -> Result<String, OpcError> {
        let bytes = self.read_part(name)?;
        reject_doctype(name, &bytes)?;
        String::from_utf8(bytes).map_err(|e| OpcError::InvalidUtf8 {
            part: name.into(),
            source: e.utf8_error(),
        })
    }

    /// `Some(reason)` when the package has an `_xmlsignatures/` entry or a package relationship
    /// of type `.../digital-signature/origin` (which finds signatures stored under any path).
    pub fn is_digitally_signed(&self) -> Result<Option<String>, OpcError> {
        if let Some(name) = self.names.iter().find(|n| n.starts_with(SIGNATURE_PREFIX)) {
            return Ok(Some(format!("entry {name}")));
        }
        let rels_part = rels_path_for("");
        if !self.has_part(&rels_part) {
            return Ok(None);
        }
        let rels = parse_relationships(&rels_part, &self.read_part(&rels_part)?)?;
        Ok(rels
            .into_iter()
            .find(|r| r.rel_type.ends_with(SIGNATURE_ORIGIN_SUFFIX))
            .map(|r| format!("{rels_part} relationship {} -> {}", r.id, r.target)))
    }

    /// The patched package as bytes: entries keep their order, untouched ones are raw-copied,
    /// replaced ones keep their compression method and timestamp, added ones are appended.
    ///
    /// Refuses signed packages, `<!DOCTYPE>` in written XML parts, patches naming missing parts,
    /// and added parts that are unsafe or already present.
    pub fn save_patched_to_bytes(&self, patch: &PackagePatch) -> Result<Vec<u8>, OpcError> {
        self.check_patch(patch)?;
        let mut zip = self.zip.clone();
        let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
        for (index, name) in self.names.iter().enumerate() {
            if patch.removed.contains(name) {
                continue;
            }
            let entry = zip.by_index_raw(index)?;
            let Some(bytes) = patch.modified.get(name) else {
                writer.raw_copy_file(entry)?;
                continue;
            };
            let options = SimpleFileOptions::default()
                .compression_method(entry.compression())
                .last_modified_time(entry.last_modified().unwrap_or_default());
            writer.start_file(name.as_str(), options)?;
            writer.write_all(bytes)?;
        }
        for (name, bytes) in &patch.added {
            writer.start_file(name.as_str(), SimpleFileOptions::default())?;
            writer.write_all(bytes)?;
        }
        Ok(writer.finish()?.into_inner())
    }

    /// Saves [`OpcPackage::save_patched_to_bytes`] to `dst`, which may be the file this package
    /// was opened from. A sibling temp file replaces `dst` only once it is complete and synced;
    /// on any failure `dst` is left untouched and the temp file is removed.
    pub fn save_patched(
        &self,
        dst: impl AsRef<Path>,
        patch: &PackagePatch,
    ) -> Result<(), OpcError> {
        let (dst, bytes) = (dst.as_ref(), self.save_patched_to_bytes(patch)?);
        let (tmp, file) = create_sibling_temp(dst).map_err(|e| io_error(dst, e))?;
        write_synced(file, &bytes)
            .and_then(|()| fs::rename(&tmp, dst))
            .map_err(|e| {
                let _ = fs::remove_file(&tmp);
                io_error(dst, e)
            })
    }

    fn index_of(&self, name: &str) -> Result<usize, OpcError> {
        self.names
            .iter()
            .position(|n| n == name)
            .ok_or_else(|| OpcError::PartNotFound(name.into()))
    }

    fn check_patch(&self, patch: &PackagePatch) -> Result<(), OpcError> {
        if let Some(why) = self.is_digitally_signed()? {
            return Err(OpcError::DigitallySigned(why));
        }
        for name in patch.modified.keys().chain(&patch.removed) {
            self.index_of(name)?;
        }
        let kept = self.names.iter().filter(|n| !patch.removed.contains(*n));
        let mut taken: HashSet<String> = kept.map(|n| n.to_ascii_lowercase()).collect();
        for name in patch.added.keys() {
            check_entry_name(name)?;
            if !taken.insert(name.to_ascii_lowercase()) {
                return Err(OpcError::DuplicatePart(name.clone()));
            }
        }
        for (name, bytes) in patch.modified.iter().chain(&patch.added) {
            if is_xml_part(name) {
                reject_doctype(name, bytes)?;
            }
        }
        Ok(())
    }
}

/// Edits to apply when saving: replaced, removed and added parts.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct PackagePatch {
    /// New bytes for existing parts; each keeps its position, compression method and timestamp.
    pub modified: BTreeMap<String, Vec<u8>>,
    /// Existing parts to drop.
    pub removed: BTreeSet<String>,
    /// New parts, appended after the existing entries.
    pub added: BTreeMap<String, Vec<u8>>,
}

impl PackagePatch {
    /// Replaces the bytes of an existing part (cancels an earlier `remove` of it).
    pub fn replace(&mut self, part: impl Into<String>, bytes: impl Into<Vec<u8>>) -> &mut Self {
        let part = part.into();
        self.removed.remove(&part);
        self.modified.insert(part, bytes.into());
        self
    }

    /// Drops an existing part (cancels an earlier `replace` of it).
    pub fn remove(&mut self, part: impl Into<String>) -> &mut Self {
        let part = part.into();
        self.modified.remove(&part);
        self.removed.insert(part);
        self
    }

    /// Adds a new part.
    pub fn add(&mut self, part: impl Into<String>, bytes: impl Into<Vec<u8>>) -> &mut Self {
        self.added.insert(part.into(), bytes.into());
        self
    }
}

/// One `<Relationship>` of a `.rels` part, with attribute values unescaped.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct Relationship {
    pub id: String,
    pub rel_type: String,
    pub target: String,
    pub target_mode: Option<String>,
}

/// Refuses `xml` if its prolog declares `<!DOCTYPE>` (XML allows a DTD only before the root
/// element, so scanning stops there).
pub fn reject_doctype(part: &str, xml: &[u8]) -> Result<(), OpcError> {
    let mut reader = Reader::from_reader(xml);
    loop {
        match reader.read_event().map_err(|err| xml_error(part, err))? {
            Event::DocType(_) => return Err(OpcError::DtdForbidden(part.into())),
            Event::Start(_) | Event::Empty(_) | Event::Eof => return Ok(()),
            _ => {}
        }
    }
}

/// The relationships part of `part`: `""` gives `_rels/.rels`, `xl/workbook.xml` gives
/// `xl/_rels/workbook.xml.rels`.
pub fn rels_path_for(part: &str) -> String {
    match part.rsplit_once('/') {
        Some((dir, file)) => format!("{dir}/_rels/{file}.rels"),
        None => format!("_rels/{part}.rels"),
    }
}

/// Parses the `.rels` part named `part`.
pub fn parse_relationships(part: &str, xml: &[u8]) -> Result<Vec<Relationship>, OpcError> {
    let mut reader = Reader::from_reader(xml);
    let mut rels = Vec::new();
    loop {
        match reader.read_event().map_err(|err| xml_error(part, err))? {
            Event::DocType(_) => return Err(OpcError::DtdForbidden(part.into())),
            Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == "Relationship" => {
                let mut rel = Relationship::default();
                for attr in e.attributes() {
                    let attr = attr.map_err(|err| xml_error(part, err))?;
                    let value = attr_text(part, &attr)?;
                    match attr.key.as_ref() {
                        "Id" => rel.id = value,
                        "Type" => rel.rel_type = value,
                        "Target" => rel.target = value,
                        "TargetMode" => rel.target_mode = Some(value),
                        _ => {}
                    }
                }
                rels.push(rel);
            }
            Event::Eof => return Ok(rels),
            _ => {}
        }
    }
}

/// Resolves an internal relationship `target` of `source_part` (`""` for package relationships)
/// to a part name: `../media/image.png` from `ppt/slides/slide1.xml` is `ppt/media/image.png`,
/// `/ppt/media/image.png` is `ppt/media/image.png`. A target that climbs above the package root
/// is refused. Do not pass `TargetMode="External"` targets.
pub fn resolve_rel_target(source_part: &str, target: &str) -> Result<String, OpcError> {
    let (mut segments, relative): (Vec<&str>, &str) = match target.strip_prefix('/') {
        Some(absolute) => (Vec::new(), absolute),
        None => (
            source_part
                .rsplit_once('/')
                .map_or(Vec::new(), |(dir, _)| dir.split('/').collect()),
            target,
        ),
    };
    for segment in relative.split('/') {
        match segment {
            "" | "." => {}
            ".." => {
                if segments.pop().is_none() {
                    return Err(OpcError::UnsafeEntryPath(target.into()));
                }
            }
            name => segments.push(name),
        }
    }
    let part = segments.join("/");
    check_entry_name(&part)?;
    Ok(part)
}

/// Cuts the first `<Relationship>` whose `Target` equals `target` (compared after unescaping)
/// out of `rels_xml`; every other byte is kept. `None` if no relationship matches.
pub fn remove_relationship_by_target(
    rels_xml: &[u8],
    target: &str,
) -> Result<Option<Vec<u8>>, OpcError> {
    let span = find_element(
        "relationships part",
        rels_xml,
        "Relationship",
        "Target",
        target,
    )?;
    Ok(span.map(|span| cut(rels_xml, span)))
}

/// Cuts the `<Override>` for `part_name` (`xl/calcChain.xml` or `/xl/calcChain.xml`) out of
/// `[Content_Types].xml`; every other byte is kept. `None` if there is no such override.
pub fn remove_content_type_override(
    ct_xml: &[u8],
    part_name: &str,
) -> Result<Option<Vec<u8>>, OpcError> {
    let part_name = format!("/{}", part_name.trim_start_matches('/'));
    let span = find_element(
        "[Content_Types].xml",
        ct_xml,
        "Override",
        "PartName",
        &part_name,
    )?;
    Ok(span.map(|span| cut(ct_xml, span)))
}

/// Escapes `&`, `<`, `>` (and `\r`, so it survives parsing) for splicing into XML text content.
pub fn xml_escape_text(s: &str) -> Cow<'_, str> {
    quick_xml::escape::partial_escape(s)
}

/// Byte span of the first empty-element `<local .../>` whose `attr` equals `value`.
fn find_element(
    part: &str,
    xml: &[u8],
    local: &str,
    attr: &str,
    value: &str,
) -> Result<Option<Range<usize>>, OpcError> {
    let mut reader = Reader::from_reader(xml);
    loop {
        let start = reader.buffer_position() as usize;
        match reader.read_event().map_err(|err| xml_error(part, err))? {
            Event::DocType(_) => return Err(OpcError::DtdForbidden(part.into())),
            Event::Empty(e) if e.local_name().as_ref() == local => {
                let found = e
                    .try_get_attribute(attr)
                    .map_err(|err| xml_error(part, err))?;
                if found.map(|a| attr_text(part, &a)).transpose()?.as_deref() == Some(value) {
                    return Ok(Some(start..reader.buffer_position() as usize));
                }
            }
            Event::Eof => return Ok(None),
            _ => {}
        }
    }
}

/// An attribute value with entity references resolved.
fn attr_text(part: &str, attr: &Attribute<'_>) -> Result<String, OpcError> {
    let value = attr.normalized_value(XmlVersion::Implicit1_0);
    Ok(value.map_err(|err| xml_error(part, err))?.into_owned())
}

fn cut(xml: &[u8], span: Range<usize>) -> Vec<u8> {
    [&xml[..span.start], &xml[span.end..]].concat()
}

/// Refuses names that could leave the package root when extracted or resolved.
fn check_entry_name(name: &str) -> Result<(), OpcError> {
    let drive = matches!(name.as_bytes(), [letter, b':', ..] if letter.is_ascii_alphabetic());
    if name.is_empty()
        || name.starts_with('/')
        || name.contains(['\\', '\0'])
        || drive
        || name.split('/').any(|s| s == "..")
    {
        return Err(OpcError::UnsafeEntryPath(name.into()));
    }
    Ok(())
}

fn is_xml_part(name: &str) -> bool {
    let ext = name.rsplit_once('.').map_or("", |(_, ext)| ext);
    matches!(ext.to_ascii_lowercase().as_str(), "xml" | "rels" | "vml")
}

fn xml_error(part: &str, err: impl fmt::Display) -> OpcError {
    OpcError::Xml {
        part: part.into(),
        message: err.to_string(),
    }
}

/// An I/O failure at a file path or ZIP entry name.
fn io_error(path: impl Into<PathBuf>, source: io::Error) -> OpcError {
    let path = Some(path.into());
    OpcError::Io { path, source }
}

/// Writes `bytes` and syncs them to disk; the file is closed on return.
fn write_synced(mut file: File, bytes: &[u8]) -> io::Result<()> {
    file.write_all(bytes)?;
    file.sync_all()
}

fn create_sibling_temp(dst: &Path) -> io::Result<(PathBuf, File)> {
    static NEXT: AtomicU64 = AtomicU64::new(0);
    let file_name = dst.file_name().unwrap_or_default().to_string_lossy();
    loop {
        let n = NEXT.fetch_add(1, Ordering::Relaxed);
        let tmp = dst.with_file_name(format!("{file_name}.{}-{n}.tmp", std::process::id()));
        match OpenOptions::new().write(true).create_new(true).open(&tmp) {
            Err(e) if e.kind() == io::ErrorKind::AlreadyExists => {}
            opened => return opened.map(|file| (tmp, file)),
        }
    }
}
