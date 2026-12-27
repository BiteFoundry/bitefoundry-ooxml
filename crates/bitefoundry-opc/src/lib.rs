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
use std::sync::{Arc, OnceLock};
use zip::result::ZipError;
use zip::write::SimpleFileOptions;
use zip::{ZipArchive, ZipWriter};

mod raw;
mod rels_audit;
mod validate;

pub use raw::{
    add_part, check_xml, raw_xml, xml_attributes, AddPart, AddedPart, AddedParts, PartView,
    RawAction, RawChange, RawSet, RawXml,
};
pub use rels_audit::{RelationshipIssue, RelationshipIssueKind};
pub use validate::{
    has_root, rel_target, validate_package, validate_package_with, ValidationIssue,
    ValidationReport,
};

/// Default total number of bytes all entries of one package may inflate to (512 MiB).
pub const DEFAULT_MAX_UNPACKED_BYTES: u64 = 512 * 1024 * 1024;

/// Default maximum compressed package size accepted by [`OpcPackage::open_with_config`] and
/// [`OpcPackage::from_bytes`] (512 MiB).
pub const DEFAULT_MAX_COMPRESSED_BYTES: u64 = DEFAULT_MAX_UNPACKED_BYTES;

const SIGNATURE_PREFIX: &str = "_xmlsignatures/";
const SIGNATURE_ORIGIN_SUFFIX: &str = "/digital-signature/origin";
const SIGNATURE_SIG_SUFFIX: &str = "/digital-signature/signature";
const SIGNATURE_CERT_SUFFIX: &str = "/digital-signature/certificate";
/// The first bytes of an OLE2 compound file (CFBF), the container of password-encrypted OOXML
/// (MS-OFFCRYPTO) and of legacy binary `.doc`/`.xls`/`.ppt` files.
const OLE2_CFBF_MAGIC: &[u8; 8] = b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1";

/// Strips a leading UTF-8 BOM (`\xEF\xBB\xBF`) so `quick_xml` byte offsets can be mapped back
/// to the original slice by adding the returned byte offset (`0` or `3`).
pub fn strip_utf8_bom(bytes: &[u8]) -> (&[u8], usize) {
    if let Some(rest) = bytes.strip_prefix(b"\xEF\xBB\xBF") {
        (rest, 3)
    } else {
        (bytes, 0)
    }
}

/// Limits applied while a package is opened.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct OpcConfig {
    /// Total bytes all entries may inflate to. Counted while streaming; nothing is buffered.
    pub max_unpacked_bytes: u64,
    /// Maximum compressed archive size read from disk or accepted in memory.
    pub max_compressed_bytes: u64,
}

impl Default for OpcConfig {
    fn default() -> Self {
        Self {
            max_unpacked_bytes: DEFAULT_MAX_UNPACKED_BYTES,
            max_compressed_bytes: DEFAULT_MAX_COMPRESSED_BYTES,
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
    /// The bytes are an OLE2 compound file, not a ZIP: a password-encrypted OOXML document
    /// (MS-OFFCRYPTO) or a legacy binary `.doc`/`.xls`/`.ppt` file.
    UnsupportedOle2Container,
    /// An entry or part name that could leave the package root.
    UnsafeEntryPath(String),
    /// Two entries name the same part (OPC compares part names case-insensitively).
    DuplicatePart(String),
    /// The compressed archive exceeds `limit` bytes. In-memory input has no path.
    CompressedBudgetExceeded { path: Option<PathBuf>, limit: u64 },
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
    /// A raw XML operation on the part cannot be done: its xpath or arguments do not fit.
    Raw { part: String, message: String },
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
            Self::UnsupportedOle2Container => f.write_str(
                "not an OOXML ZIP package but an OLE2 compound file: either a password-encrypted \
                 document (MS-OFFCRYPTO) or a legacy binary .doc/.xls/.ppt file; remove the \
                 password or save it as .docx/.xlsx/.pptx first",
            ),
            Self::UnsafeEntryPath(name) => write!(f, "unsafe entry path {name:?}"),
            Self::DuplicatePart(name) => write!(f, "duplicate part: {name}"),
            Self::CompressedBudgetExceeded { path, limit } => {
                if let Some(path) = path {
                    write!(f, "{}: ", path.display())?;
                }
                write!(f, "compressed package exceeds the {limit}-byte budget")
            }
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
            Self::Raw { part, message } => write!(f, "{part}: {message}"),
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

/// Source of [`OpcPackage::revision`]: every distinct package view gets the next number.
static NEXT_REVISION: AtomicU64 = AtomicU64::new(1);

/// The next number from [`NEXT_REVISION`]; view revisions and part revisions share it.
fn next_revision() -> u64 {
    NEXT_REVISION.fetch_add(1, Ordering::Relaxed)
}

/// The original archive a package was read from, shared by every view derived from it.
#[derive(Clone)]
struct BaseArchive {
    /// [`OpcPackage::part_revision`] of every entry still read from this archive.
    id: u64,
    bytes: Arc<[u8]>,
    zip: ZipArchive<Cursor<Arc<[u8]>>>,
    /// Inflated size of each entry, by physical index.
    inflated_sizes: Arc<[u64]>,
}

/// Where the current bytes of one logical part live.
#[derive(Clone)]
enum PartSource {
    /// The untouched entry at this physical index of the base archive.
    Base(usize),
    /// New bytes for a base entry; saving keeps the entry's compression method and timestamp.
    /// `rev` is the revision of the view that wrote them.
    ReplacedBase {
        base_index: usize,
        bytes: Arc<[u8]>,
        rev: u64,
    },
    /// A part added after the base entries, with the revision of the view that wrote it; saved
    /// with default options.
    Added(Arc<[u8]>, u64),
}

/// A checked OPC package: its original (compressed) bytes plus any edits applied in memory
/// with [`OpcPackage::apply_patch_in_memory`]. Cloning shares the original archive.
#[derive(Clone)]
pub struct OpcPackage {
    base: BaseArchive,
    cfg: OpcConfig,
    /// Logical part order, aligned with `sources`.
    names: Vec<String>,
    sources: Vec<PartSource>,
    /// Total inflated size of the parts in this view.
    unpacked_bytes: u64,
    has_overlay: bool,
    /// Cached `Ok` answer of [`OpcPackage::is_digitally_signed`] for this view.
    signed_reason: Arc<OnceLock<Option<String>>>,
    revision: u64,
}

impl OpcPackage {
    /// Opens and checks the package at `path` with [`OpcConfig::default`].
    pub fn open(path: impl AsRef<Path>) -> Result<Self, OpcError> {
        Self::open_with_config(path, OpcConfig::default())
    }

    /// Opens and checks the package at `path`.
    pub fn open_with_config(path: impl AsRef<Path>, cfg: OpcConfig) -> Result<Self, OpcError> {
        let path = path.as_ref();
        let file = File::open(path).map_err(|e| io_error(path, e))?;
        let limit = cfg.max_compressed_bytes;
        let too_large = || OpcError::CompressedBudgetExceeded {
            path: Some(path.to_path_buf()),
            limit,
        };
        if file.metadata().map_err(|e| io_error(path, e))?.len() > limit {
            return Err(too_large());
        }

        // The file can grow after the metadata check. One extra byte detects overflow.
        let mut bytes = Vec::new();
        file.take(limit.saturating_add(1))
            .read_to_end(&mut bytes)
            .map_err(|e| io_error(path, e))?;
        if bytes.len() as u64 > limit {
            return Err(too_large());
        }
        Self::from_bytes(bytes, cfg)
    }

    /// Checks every entry: a safe name, no duplicate part, and the total inflated size streamed
    /// through `cfg.max_unpacked_bytes` (reading each entry to its end also verifies its CRC32).
    pub fn from_bytes(bytes: Vec<u8>, cfg: OpcConfig) -> Result<Self, OpcError> {
        if bytes.len() as u64 > cfg.max_compressed_bytes {
            return Err(OpcError::CompressedBudgetExceeded {
                path: None,
                limit: cfg.max_compressed_bytes,
            });
        }
        if bytes.starts_with(OLE2_CFBF_MAGIC) {
            return Err(OpcError::UnsupportedOle2Container);
        }
        let bytes = Arc::<[u8]>::from(bytes);
        let mut zip = ZipArchive::new(Cursor::new(Arc::clone(&bytes)))?;
        if zip.has_duplicate_names() {
            return Err(OpcError::DuplicatePart(
                "two ZIP entries have the same name".into(),
            ));
        }
        let mut names = Vec::with_capacity(zip.len());
        let mut inflated_sizes = Vec::with_capacity(zip.len());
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
            inflated_sizes.push(inflated);
        }
        Ok(Self {
            sources: (0..names.len()).map(PartSource::Base).collect(),
            names,
            unpacked_bytes: cfg.max_unpacked_bytes - left,
            base: BaseArchive {
                id: next_revision(),
                bytes,
                zip,
                inflated_sizes: inflated_sizes.into(),
            },
            cfg,
            has_overlay: false,
            signed_reason: Arc::default(),
            revision: next_revision(),
        })
    }

    /// Creates a new checked OPC package in memory from `(part_name, bytes)` entries.
    pub fn create(entries: &[(&str, &[u8])]) -> Result<Self, OpcError> {
        let mut seen = HashSet::new();
        let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
        for &(name, bytes) in entries {
            check_entry_name(name)?;
            if !seen.insert(name.to_ascii_lowercase()) {
                return Err(OpcError::DuplicatePart(name.into()));
            }
            if is_xml_part(name) {
                reject_doctype(name, bytes)?;
            }
            writer.start_file(name, SimpleFileOptions::default())?;
            writer.write_all(bytes)?;
        }
        let zip_bytes = writer.finish()?.into_inner();
        Self::from_bytes(zip_bytes, OpcConfig::default())
    }

    /// The original compressed package bytes (unchanged by in-memory edits).
    pub fn source_bytes(&self) -> &[u8] {
        &self.base.bytes
    }

    /// The limits this package was opened with.
    pub fn config(&self) -> OpcConfig {
        self.cfg
    }

    /// Identifies this view: new for every opened package and every non-empty in-memory edit,
    /// kept by `clone()` and by an in-memory edit that changes nothing.
    pub fn revision(&self) -> u64 {
        self.revision
    }

    /// Whether edits were applied in memory since the package was opened.
    pub fn has_overlay(&self) -> bool {
        self.has_overlay
    }

    /// Entry names in logical order: kept entries in archive order, then added parts in the
    /// order they were added.
    pub fn entry_names(&self) -> &[String] {
        &self.names
    }

    /// Whether an entry with exactly this name exists.
    pub fn has_part(&self, name: &str) -> bool {
        self.names.iter().any(|n| n == name)
    }

    /// The inflated bytes of part `name`.
    pub fn read_part(&self, name: &str) -> Result<Vec<u8>, OpcError> {
        match &self.sources[self.index_of(name)?] {
            PartSource::Base(index) => {
                let mut zip = self.base.zip.clone();
                let mut bytes = Vec::new();
                let mut entry = zip.by_index(*index)?;
                entry
                    .read_to_end(&mut bytes)
                    .map_err(|e| io_error(name, e))?;
                Ok(bytes)
            }
            PartSource::ReplacedBase { bytes, .. } | PartSource::Added(bytes, _) => {
                Ok(bytes.to_vec())
            }
        }
    }

    /// Identifies the current bytes of part `name`, or `None` when it is missing. Parts still
    /// read from the archive share that archive's number; a part replaced or added in memory
    /// takes the [`OpcPackage::revision`] of the edit that wrote it and keeps it through later
    /// edits that leave it alone. Numbers come from the same counter as `revision`, so they
    /// never repeat within a process.
    pub fn part_revision(&self, name: &str) -> Option<u64> {
        let index = self.names.iter().position(|n| n == name)?;
        match &self.sources[index] {
            PartSource::Base(_) => Some(self.base.id),
            PartSource::ReplacedBase { rev, .. } | PartSource::Added(_, rev) => Some(*rev),
        }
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
    /// Part names are compared ASCII case-insensitively, as OPC requires.
    /// An `Ok` answer is cached for this view.
    pub fn is_digitally_signed(&self) -> Result<Option<String>, OpcError> {
        if let Some(reason) = self.signed_reason.get() {
            return Ok(reason.clone());
        }
        let reason = self.detect_signature()?;
        Ok(self.signed_reason.get_or_init(|| reason).clone())
    }

    fn detect_signature(&self) -> Result<Option<String>, OpcError> {
        if let Some(name) = self.names.iter().find(|n| is_signature_prefix(n)) {
            return Ok(Some(format!("entry {name}")));
        }
        let Some(rels_part) = self.find_part_ci(&rels_path_for("")) else {
            return Ok(None);
        };
        let rels = parse_relationships(rels_part, &self.read_part(rels_part)?)?;
        Ok(rels
            .into_iter()
            .find(|r| r.rel_type.ends_with(SIGNATURE_ORIGIN_SUFFIX))
            .map(|r| format!("{rels_part} relationship {} -> {}", r.id, r.target)))
    }

    /// The patched package as bytes: entries keep their order, untouched ones are raw-copied,
    /// replaced ones keep their compression method and timestamp, added ones are appended.
    ///
    /// Refuses signed packages (unless [`PackagePatch::strip_signatures`] is set), `<!DOCTYPE>`
    /// in written XML parts, patches naming missing parts, and added parts that are unsafe or
    /// already present.
    pub fn save_patched_to_bytes(&self, patch: &PackagePatch) -> Result<Vec<u8>, OpcError> {
        self.apply_patch_in_memory(patch)?.serialize_view()
    }

    /// Applies `patch` to a new in-memory view of this package without building a ZIP; the view
    /// reads and saves like the package [`OpcPackage::save_patched_to_bytes`] would produce.
    /// Refuses what that refuses, and a view inflating past `max_unpacked_bytes`. A patch that
    /// changes nothing returns a clone with the same [`OpcPackage::revision`].
    pub fn apply_patch_in_memory(&self, patch: &PackagePatch) -> Result<Self, OpcError> {
        let effective = self.resolve_effective_patch(patch)?;
        let patch = effective.as_ref();
        self.check_patch(patch)?;
        if patch.modified.is_empty() && patch.removed.is_empty() && patch.added.is_empty() {
            return Ok(self.clone());
        }
        self.compose_view(patch)
    }

    /// This view as package bytes: the original bytes when nothing was applied in memory,
    /// otherwise the edited package, which is refused while the view is digitally signed.
    pub fn to_zip_bytes(&self) -> Result<Vec<u8>, OpcError> {
        if !self.has_overlay {
            return self.within_compressed_budget(self.base.bytes.to_vec());
        }
        if let Some(why) = self.is_digitally_signed()? {
            return Err(OpcError::DigitallySigned(why));
        }
        self.serialize_view()
    }

    /// This view as a saved package plus its bytes, as if [`OpcPackage::to_zip_bytes`] were
    /// written and reopened: refuses what that refuses, and the result has no overlay and keeps
    /// this view's config and entry order. Without an overlay the original bytes are shared, not
    /// copied; otherwise only the new central directory is read (the view was checked already).
    pub fn to_saved_package(&self) -> Result<(Self, Arc<[u8]>), OpcError> {
        if !self.has_overlay {
            let bytes = self.within_compressed_budget(Arc::clone(&self.base.bytes))?;
            return Ok((self.clone(), bytes));
        }
        let bytes: Arc<[u8]> = self.to_zip_bytes()?.into();
        let zip = ZipArchive::new(Cursor::new(Arc::clone(&bytes)))?;
        // `serialize_view` writes exactly one entry per name, in `names` order.
        debug_assert_eq!(zip.len(), self.names.len());
        let inflated_sizes = self.sources.iter().map(|s| self.part_size(s)).collect();
        let saved = Self {
            base: BaseArchive {
                id: next_revision(),
                bytes: Arc::clone(&bytes),
                zip,
                inflated_sizes,
            },
            cfg: self.cfg,
            names: self.names.clone(),
            sources: (0..self.names.len()).map(PartSource::Base).collect(),
            unpacked_bytes: self.unpacked_bytes,
            has_overlay: false,
            signed_reason: Arc::clone(&self.signed_reason),
            revision: next_revision(),
        };
        Ok((saved, bytes))
    }

    /// `patch` (already resolved and checked) applied to a new view. Removed and replaced sizes
    /// leave the unpacked budget before new sizes enter it.
    fn compose_view(&self, patch: &PackagePatch) -> Result<Self, OpcError> {
        let limit = self.cfg.max_unpacked_bytes;
        let revision = next_revision();
        let mut unpacked = self.unpacked_bytes;
        let mut names = Vec::with_capacity(self.names.len() + patch.added.len());
        let mut sources = Vec::with_capacity(names.capacity());
        for (name, source) in self.names.iter().zip(&self.sources) {
            let removed = patch.removed.contains(name);
            let replaced = patch.modified.get(name);
            if removed || replaced.is_some() {
                unpacked -= self.part_size(source);
            }
            if removed {
                continue;
            }
            names.push(name.clone());
            sources.push(match (source, replaced) {
                (_, None) => source.clone(),
                (
                    PartSource::Base(base_index) | PartSource::ReplacedBase { base_index, .. },
                    Some(bytes),
                ) => PartSource::ReplacedBase {
                    base_index: *base_index,
                    bytes: bytes.as_slice().into(),
                    rev: revision,
                },
                (PartSource::Added(..), Some(bytes)) => {
                    PartSource::Added(bytes.as_slice().into(), revision)
                }
            });
        }
        let replaced = patch
            .modified
            .iter()
            .filter(|(n, _)| !patch.removed.contains(*n));
        for (name, bytes) in replaced.chain(&patch.added) {
            unpacked = unpacked
                .checked_add(bytes.len() as u64)
                .filter(|&total| total <= limit)
                .ok_or_else(|| OpcError::UnpackedBudgetExceeded {
                    entry: name.clone(),
                    limit,
                })?;
        }
        for (name, bytes) in &patch.added {
            names.push(name.clone());
            sources.push(PartSource::Added(bytes.as_slice().into(), revision));
        }
        // Only `_rels/.rels` and `_xmlsignatures/` parts decide whether a view is signed.
        let touches_signature = (patch.modified.keys().chain(&patch.removed))
            .chain(patch.added.keys())
            .any(|n| n.eq_ignore_ascii_case("_rels/.rels") || is_signature_prefix(n));
        Ok(Self {
            base: self.base.clone(),
            cfg: self.cfg,
            names,
            sources,
            unpacked_bytes: unpacked,
            has_overlay: true,
            signed_reason: if touches_signature {
                Arc::default()
            } else {
                Arc::clone(&self.signed_reason)
            },
            revision,
        })
    }

    /// Writes this view: base entries are raw-copied, replaced ones keep their compression method
    /// and timestamp, added ones use default options.
    fn serialize_view(&self) -> Result<Vec<u8>, OpcError> {
        let mut zip = self.base.zip.clone();
        let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
        for (name, source) in self.names.iter().zip(&self.sources) {
            match source {
                PartSource::Base(index) => writer.raw_copy_file(zip.by_index_raw(*index)?)?,
                PartSource::ReplacedBase {
                    base_index, bytes, ..
                } => {
                    let entry = zip.by_index_raw(*base_index)?;
                    let options = SimpleFileOptions::default()
                        .compression_method(entry.compression())
                        .last_modified_time(entry.last_modified().unwrap_or_default());
                    writer.start_file(name.as_str(), options)?;
                    writer.write_all(bytes)?;
                }
                PartSource::Added(bytes, _) => {
                    writer.start_file(name.as_str(), SimpleFileOptions::default())?;
                    writer.write_all(bytes)?;
                }
            }
        }
        self.within_compressed_budget(writer.finish()?.into_inner())
    }

    fn within_compressed_budget<B: AsRef<[u8]>>(&self, zip_bytes: B) -> Result<B, OpcError> {
        if zip_bytes.as_ref().len() as u64 > self.cfg.max_compressed_bytes {
            return Err(OpcError::CompressedBudgetExceeded {
                path: None,
                limit: self.cfg.max_compressed_bytes,
            });
        }
        Ok(zip_bytes)
    }

    fn part_size(&self, source: &PartSource) -> u64 {
        match source {
            PartSource::Base(index) => self.base.inflated_sizes[*index],
            PartSource::ReplacedBase { bytes, .. } | PartSource::Added(bytes, _) => {
                bytes.len() as u64
            }
        }
    }

    /// The patch [`OpcPackage::save_patched_to_bytes`] applies: `patch` itself or, when
    /// [`PackagePatch::strip_signatures`] is set and this view is signed, `patch` plus removing
    /// every signature part and its origin relationship and content-type overrides.
    pub fn resolve_effective_patch<'a>(
        &self,
        patch: &'a PackagePatch,
    ) -> Result<Cow<'a, PackagePatch>, OpcError> {
        if !patch.strip_signatures || self.is_digitally_signed()?.is_none() {
            return Ok(Cow::Borrowed(patch));
        }
        let mut effective = patch.clone();
        let mut sig_parts_lower: HashSet<String> = HashSet::new();
        for name in &self.names {
            if is_signature_prefix(name) {
                sig_parts_lower.insert(name.to_ascii_lowercase());
            }
        }

        // Follow internal digital-signature origin -> signature -> certificate relationships.
        let mut queue: Vec<String> = Vec::new();
        let mut visited: HashSet<String> = HashSet::new();
        if let Some(root_rels_part) = self.find_part_ci(&rels_path_for("")) {
            let root_rels_bytes = effective
                .modified
                .get(root_rels_part)
                .cloned()
                .map_or_else(|| self.read_part(root_rels_part), Ok)?;
            let rels = parse_relationships(root_rels_part, &root_rels_bytes)?;
            for rel in rels {
                if !is_external(&rel) && rel.rel_type.ends_with(SIGNATURE_ORIGIN_SUFFIX) {
                    if let Ok(target) = resolve_rel_target("", &rel.target) {
                        queue.push(target);
                    }
                }
            }
            if let Some(cleaned) = remove_elements_matching(
                root_rels_part,
                &root_rels_bytes,
                "Relationship",
                "Type",
                |v| v.ends_with(SIGNATURE_ORIGIN_SUFFIX),
            )? {
                effective.replace(root_rels_part, cleaned);
            }
        }

        while let Some(part) = queue.pop() {
            let lower = part.to_ascii_lowercase();
            if !visited.insert(lower.clone()) {
                continue;
            }
            sig_parts_lower.insert(lower);
            let rels_part = rels_path_for(&part);
            if let Some(actual_rels) = self.find_part_ci(&rels_part) {
                sig_parts_lower.insert(actual_rels.to_ascii_lowercase());
                let rels_bytes = self.read_part(actual_rels)?;
                for rel in parse_relationships(actual_rels, &rels_bytes)? {
                    if !is_external(&rel)
                        && (rel.rel_type.ends_with(SIGNATURE_SIG_SUFFIX)
                            || rel.rel_type.ends_with(SIGNATURE_CERT_SUFFIX)
                            || rel.rel_type.ends_with(SIGNATURE_ORIGIN_SUFFIX))
                    {
                        if let Ok(target) = resolve_rel_target(&part, &rel.target) {
                            queue.push(target);
                        }
                    }
                }
            }
        }

        for name in &self.names {
            if sig_parts_lower.contains(&name.to_ascii_lowercase()) {
                effective.remove(name.clone());
            }
        }

        if let Some(ct_part) = self.find_part_ci("[Content_Types].xml") {
            let ct_bytes = effective
                .modified
                .get(ct_part)
                .cloned()
                .map_or_else(|| self.read_part(ct_part), Ok)?;
            if let Some(cleaned_ct) =
                remove_elements_matching(ct_part, &ct_bytes, "Override", "PartName", |v| {
                    let norm = v.trim_start_matches('/').to_ascii_lowercase();
                    is_signature_prefix(&norm) || sig_parts_lower.contains(&norm)
                })?
            {
                effective.replace(ct_part, cleaned_ct);
            }
        }

        Ok(Cow::Owned(effective))
    }

    /// Returns the spelling stored in the archive for an ASCII case-insensitive part name.
    pub fn find_part_ci(&self, name: &str) -> Option<&str> {
        self.names
            .iter()
            .find(|n| n.eq_ignore_ascii_case(name))
            .map(String::as_str)
    }

    /// Saves [`OpcPackage::save_patched_to_bytes`] to `dst`, which may be the file this package
    /// was opened from. A sibling temp file replaces `dst` only once it is complete and synced;
    /// on any failure `dst` is left untouched and the temp file is removed.
    pub fn save_patched(
        &self,
        dst: impl AsRef<Path>,
        patch: &PackagePatch,
    ) -> Result<(), OpcError> {
        let bytes = self.save_patched_to_bytes(patch)?;
        write_sibling_temp_atomic(dst.as_ref(), &bytes)
    }

    fn index_of(&self, name: &str) -> Result<usize, OpcError> {
        self.names
            .iter()
            .position(|n| n == name)
            .ok_or_else(|| OpcError::PartNotFound(name.into()))
    }

    fn check_patch(&self, patch: &PackagePatch) -> Result<(), OpcError> {
        if !patch.strip_signatures {
            if let Some(why) = self.is_digitally_signed()? {
                return Err(OpcError::DigitallySigned(why));
            }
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
    /// When `true`, removes existing digital signatures (`_xmlsignatures/` and signature origin
    /// relationships/parts/overrides) so the saved document is a valid unsigned package.
    pub strip_signatures: bool,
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

    /// Opts into stripping any digital signatures from the package on save.
    pub fn strip_signatures(&mut self) -> &mut Self {
        self.strip_signatures = true;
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

impl Relationship {
    /// Whether the target is external to the package.
    pub fn is_external(&self) -> bool {
        is_external(self)
    }
}

/// The next numeric ID for [`add_relationship`], starting at `rId1`.
pub fn next_rel_id(rels: &[Relationship]) -> String {
    let max = rels
        .iter()
        .filter_map(|r| r.id.strip_prefix("rId"))
        .filter(|id| id.bytes().all(|b| b.is_ascii_digit()))
        .map(|id| id.trim_start_matches('0'))
        .max_by_key(|id| (id.len(), *id))
        .unwrap_or("");
    // Relationship IDs have no machine integer width. Carry across any trailing nines.
    let mut digits = max.trim_end_matches('9').to_owned();
    let zeros = "0".repeat(max.len() - digits.len());
    let next = digits.pop().map_or('1', |c| (c as u8 + 1) as char);
    format!("rId{digits}{next}{zeros}")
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

/// Inverse of [`rels_path_for`]. The package root has the empty string as its source.
pub fn rels_source(rels_part: &str) -> Option<String> {
    let (dir, file) = rels_part.strip_suffix(".rels")?.rsplit_once('/')?;
    if rels_part == "_rels/.rels" {
        return Some(String::new());
    }
    let source = match dir {
        "_rels" => file.to_owned(),
        _ => format!("{}/{file}", dir.strip_suffix("/_rels")?),
    };
    check_entry_name(&source).ok()?;
    (!source.split('/').any(|s| s.is_empty() || s == ".")).then_some(source)
}

/// Resolves the first internal relationship of exactly this type, if present.
pub fn related_part(
    pkg: &OpcPackage,
    source_part: &str,
    rel_type: &str,
) -> Result<Option<String>, OpcError> {
    let Some(path) = pkg.find_part_ci(&rels_path_for(source_part)) else {
        return Ok(None);
    };
    parse_relationships(path, &pkg.read_part(path)?)?
        .iter()
        .find(|rel| !rel.is_external() && rel.rel_type == rel_type)
        .map(|rel| resolve_rel_target(source_part, &rel.target))
        .transpose()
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

/// Cuts every `<Relationship>` whose `Target` equals `target` (compared after unescaping) out
/// of `rels_xml`; every other byte is kept. Leading `./` is ignored on both sides for relative
/// targets, so `./foo.xml` and `foo.xml` match; a target with a scheme (`http://...`) only
/// matches exactly. `None` if no relationship matches.
pub fn remove_relationship_by_target(
    rels_xml: &[u8],
    target: &str,
) -> Result<Option<Vec<u8>>, OpcError> {
    fn relative(s: &str) -> Option<&str> {
        let mut rest = s;
        while let Some(stripped) = rest.strip_prefix("./") {
            rest = stripped;
        }
        (!s.contains(':')).then_some(rest)
    }
    let wanted = relative(target);
    remove_elements_matching(
        "relationships part",
        rels_xml,
        "Relationship",
        "Target",
        |v| v == target || (wanted.is_some() && relative(v) == wanted),
    )
}

/// Cuts the `<Relationship>` whose `Id` is exactly `id` out of `rels_xml`; every other byte is
/// kept. `None` if there is no such relationship.
pub fn remove_relationship_by_id(rels_xml: &[u8], id: &str) -> Result<Option<Vec<u8>>, OpcError> {
    remove_elements_matching("relationships part", rels_xml, "Relationship", "Id", |v| {
        v == id
    })
}

/// Cuts every internal `<Relationship>` of `source_part` (`""` for package relationships) whose
/// target resolves (see [`resolve_rel_target`]) to the part `resolved_target`, however the target
/// is spelled (`vbaProject.bin`, `./vbaProject.bin`, `/word/vbaProject.bin`); part names compare
/// ASCII case-insensitively. External relationships are never cut. `None` if nothing matches.
pub fn remove_relationships_by_resolved_target(
    rels_xml: &[u8],
    source_part: &str,
    resolved_target: &str,
) -> Result<Option<Vec<u8>>, OpcError> {
    const PART: &str = "relationships part";
    let wanted = resolved_target.trim_start_matches('/');
    let spans = find_elements_where(PART, rels_xml, "Relationship", |e| {
        let mut target = None;
        let mut external = false;
        for attr in e.attributes() {
            let attr = attr.map_err(|err| xml_error(PART, err))?;
            match attr.key.local_name().as_ref() {
                "Target" => target = Some(attr_text(PART, &attr)?),
                "TargetMode" => {
                    external = attr_text(PART, &attr)?.eq_ignore_ascii_case("External");
                }
                _ => {}
            }
        }
        Ok(!external
            && target
                .and_then(|t| resolve_rel_target(source_part, &t).ok())
                .is_some_and(|part| part.eq_ignore_ascii_case(wanted)))
    })?;
    Ok(cut_spans(rels_xml, spans))
}

/// Cuts every `<Override>` for `part_name` (`xl/calcChain.xml` or `/xl/calcChain.xml`, compared
/// ASCII case-insensitively) out of `[Content_Types].xml`; every other byte is kept. `None` if
/// there is no such override.
pub fn remove_content_type_override(
    ct_xml: &[u8],
    part_name: &str,
) -> Result<Option<Vec<u8>>, OpcError> {
    let wanted = part_name.trim_start_matches('/');
    remove_elements_matching("[Content_Types].xml", ct_xml, "Override", "PartName", |v| {
        v.trim_start_matches('/').eq_ignore_ascii_case(wanted)
    })
}

/// Cuts every `<Default>` for `extension` (`bin` or `.bin`, compared ASCII case-insensitively)
/// out of `[Content_Types].xml`; every other byte is kept. `None` if there is no such default.
pub fn remove_content_type_default(
    ct_xml: &[u8],
    extension: &str,
) -> Result<Option<Vec<u8>>, OpcError> {
    let wanted = extension.strip_prefix('.').unwrap_or(extension);
    remove_elements_matching("[Content_Types].xml", ct_xml, "Default", "Extension", |v| {
        v.eq_ignore_ascii_case(wanted)
    })
}

/// Result of [`ensure_content_type_default`].
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum ContentTypeUpdate {
    /// A matching `<Default>` with the same `ContentType` already exists.
    Unchanged,
    /// A new `<Default>` element was spliced into `[Content_Types].xml`.
    Updated(Vec<u8>),
    /// The extension already maps to a different `ContentType`; caller should add a per-part
    /// [`ensure_content_type_override`] instead of altering the existing default.
    Conflict { existing: String },
}

/// Splices a new `<Relationship Id="..." Type="..." Target="..."/>` right before `</Relationships>`
/// (expanding a self-closing `<Relationships .../>` if needed).
pub fn add_relationship(
    rels_xml: &[u8],
    id: &str,
    rel_type: &str,
    target: &str,
) -> Result<Vec<u8>, OpcError> {
    let snippet = format!(
        r#"<Relationship Id="{}" Type="{}" Target="{}"/>"#,
        xml_escape_attr(id),
        xml_escape_attr(rel_type),
        xml_escape_attr(target)
    );
    splice_into_root_element("relationships part", rels_xml, "Relationships", &snippet)
}

/// Splices a new external `<Relationship Id="..." Type="..." Target="..." TargetMode="External"/>`
/// right before `</Relationships>` (expanding a self-closing `<Relationships .../>` if needed).
pub fn add_external_relationship(
    rels_xml: &[u8],
    id: &str,
    rel_type: &str,
    target_url: &str,
) -> Result<Vec<u8>, OpcError> {
    let snippet = format!(
        r#"<Relationship Id="{}" Type="{}" Target="{}" TargetMode="External"/>"#,
        xml_escape_attr(id),
        xml_escape_attr(rel_type),
        xml_escape_attr(target_url)
    );
    splice_into_root_element("relationships part", rels_xml, "Relationships", &snippet)
}

/// Ensures `[Content_Types].xml` has a `<Default Extension="..." ContentType="..."/>`.
pub fn ensure_content_type_default(
    ct_xml: &[u8],
    extension: &str,
    content_type: &str,
) -> Result<ContentTypeUpdate, OpcError> {
    let (slice, _) = strip_utf8_bom(ct_xml);
    let mut reader = Reader::from_reader(slice);
    loop {
        match reader
            .read_event()
            .map_err(|err| xml_error("[Content_Types].xml", err))?
        {
            Event::DocType(_) => return Err(OpcError::DtdForbidden("[Content_Types].xml".into())),
            Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == "Default" => {
                let mut ext = None;
                let mut ct = None;
                for attr in e.attributes() {
                    let attr = attr.map_err(|err| xml_error("[Content_Types].xml", err))?;
                    match attr.key.local_name().as_ref() {
                        "Extension" => ext = Some(attr_text("[Content_Types].xml", &attr)?),
                        "ContentType" => ct = Some(attr_text("[Content_Types].xml", &attr)?),
                        _ => {}
                    }
                }
                if ext
                    .as_deref()
                    .is_some_and(|e| e.eq_ignore_ascii_case(extension))
                {
                    let existing = ct.unwrap_or_default();
                    return Ok(if existing.eq_ignore_ascii_case(content_type) {
                        ContentTypeUpdate::Unchanged
                    } else {
                        ContentTypeUpdate::Conflict { existing }
                    });
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    let snippet = format!(
        r#"<Default Extension="{}" ContentType="{}"/>"#,
        xml_escape_attr(extension),
        xml_escape_attr(content_type)
    );
    Ok(ContentTypeUpdate::Updated(splice_into_root_element(
        "[Content_Types].xml",
        ct_xml,
        "Types",
        &snippet,
    )?))
}

/// Ensures `[Content_Types].xml` contains an `<Override PartName="/..." ContentType="..."/>`.
/// Returns `Ok(None)` if an identical override is already present.
pub fn ensure_content_type_override(
    ct_xml: &[u8],
    part_name: &str,
    content_type: &str,
) -> Result<Option<Vec<u8>>, OpcError> {
    let part_name = format!("/{}", part_name.trim_start_matches('/'));
    let (slice, _) = strip_utf8_bom(ct_xml);
    let mut reader = Reader::from_reader(slice);
    let mut has_match = false;
    let mut same_ct = false;
    loop {
        match reader
            .read_event()
            .map_err(|err| xml_error("[Content_Types].xml", err))?
        {
            Event::DocType(_) => return Err(OpcError::DtdForbidden("[Content_Types].xml".into())),
            Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == "Override" => {
                let mut pn = None;
                let mut ct = None;
                for attr in e.attributes() {
                    let attr = attr.map_err(|err| xml_error("[Content_Types].xml", err))?;
                    match attr.key.local_name().as_ref() {
                        "PartName" => pn = Some(attr_text("[Content_Types].xml", &attr)?),
                        "ContentType" => ct = Some(attr_text("[Content_Types].xml", &attr)?),
                        _ => {}
                    }
                }
                if pn
                    .as_deref()
                    .is_some_and(|p| p.eq_ignore_ascii_case(&part_name))
                {
                    has_match = true;
                    same_ct = ct
                        .as_deref()
                        .is_some_and(|c| c.eq_ignore_ascii_case(content_type));
                    break;
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    if has_match && same_ct {
        return Ok(None);
    }
    let base = if has_match {
        remove_content_type_override(ct_xml, &part_name)?.unwrap_or_else(|| ct_xml.to_vec())
    } else {
        ct_xml.to_vec()
    };
    let snippet = format!(
        r#"<Override PartName="{}" ContentType="{}"/>"#,
        xml_escape_attr(&part_name),
        xml_escape_attr(content_type)
    );
    Ok(Some(splice_into_root_element(
        "[Content_Types].xml",
        &base,
        "Types",
        &snippet,
    )?))
}

/// Escapes `&`, `<`, `>` (and `\r`, so it survives parsing) for splicing into XML text content.
pub fn xml_escape_text(s: &str) -> Cow<'_, str> {
    quick_xml::escape::partial_escape(s)
}

/// Escapes text for use in a quoted XML attribute.
pub fn xml_escape_attr(s: &str) -> String {
    quick_xml::escape::escape(s).into_owned()
}

/// Whether a character is permitted in XML 1.0.
pub fn is_valid_xml10_char(c: char) -> bool {
    matches!(c, '\t' | '\n' | '\r' | ' '..='\u{d7ff}' | '\u{e000}'..='\u{fffd}' | '\u{10000}'..='\u{10ffff}')
}

/// Reports the first character that cannot appear in XML 1.0.
pub fn validate_xml10_str(s: &str) -> Result<(), OpcError> {
    if let Some(c) = s.chars().find(|&c| !is_valid_xml10_char(c)) {
        return Err(xml_error(
            "XML 1.0",
            format!("invalid character U+{:04X}", c as u32),
        ));
    }
    Ok(())
}

/// Standard OPC core properties. A missing field in a patch leaves its XML untouched.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct CoreProperties {
    pub title: Option<String>,
    pub subject: Option<String>,
    pub creator: Option<String>,
    pub keywords: Option<String>,
    pub description: Option<String>,
    pub last_modified_by: Option<String>,
    pub revision: Option<String>,
    pub created: Option<String>,
    pub modified: Option<String>,
    pub category: Option<String>,
    pub content_status: Option<String>,
}

const CORE_PART: &str = "docProps/core.xml";
const CORE_REL: &str =
    "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties";
const CP: &str = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
const DC: &str = "http://purl.org/dc/elements/1.1/";
const TERMS: &str = "http://purl.org/dc/terms/";
const XSI: &str = "http://www.w3.org/2001/XMLSchema-instance";

impl CoreProperties {
    fn fields(&mut self) -> [(&'static str, &'static str, &mut Option<String>); 11] {
        [
            (DC, "title", &mut self.title),
            (DC, "subject", &mut self.subject),
            (DC, "creator", &mut self.creator),
            (CP, "keywords", &mut self.keywords),
            (DC, "description", &mut self.description),
            (CP, "lastModifiedBy", &mut self.last_modified_by),
            (CP, "revision", &mut self.revision),
            (TERMS, "created", &mut self.created),
            (TERMS, "modified", &mut self.modified),
            (CP, "category", &mut self.category),
            (CP, "contentStatus", &mut self.content_status),
        ]
    }
}

#[derive(Default)]
struct CoreXml {
    prefixes: BTreeMap<String, String>,
    props: CoreProperties,
    // The inner text span, or the closing "/>" and qualified name for an empty child.
    spans: BTreeMap<&'static str, (Range<usize>, Option<String>)>,
}

fn parse_core(part: &str, xml: &str) -> Result<CoreXml, OpcError> {
    use quick_xml::name::{Namespace, PrefixDeclaration::Named, ResolveResult::Bound};
    let (body, bom) = strip_utf8_bom(xml.as_bytes());
    let mut reader = quick_xml::NsReader::from_reader(body);
    let mut core = CoreXml::default();
    let fields = core.props.fields();
    let mut root = false;
    let mut depth = 0;
    let mut active = None;
    let mut text = String::new();
    loop {
        let start = bom + reader.buffer_position() as usize;
        let (ns, event) = reader
            .read_resolved_event()
            .map_err(|e| xml_error(part, e))?;
        match &event {
            Event::DocType(_) => return Err(OpcError::DtdForbidden(part.into())),
            Event::Start(e) | Event::Empty(e) => {
                let empty = matches!(event, Event::Empty(_));
                let local = e.local_name();
                if depth == 0 {
                    if root || local.as_ref() != "coreProperties" || ns != Bound(Namespace(CP)) {
                        return Err(xml_error(part, "expected coreProperties root"));
                    }
                    root = true;
                    for (decl, Namespace(uri)) in reader.resolver().bindings() {
                        if let Named(prefix) = decl {
                            core.prefixes.insert(prefix.into(), uri.into());
                        }
                    }
                } else if depth == 1 {
                    let field = fields.iter().position(|(uri, name, _)| {
                        local.as_ref() == *name && ns == Bound(Namespace(uri))
                    });
                    if let Some(i) = field {
                        let end = bom + reader.buffer_position() as usize;
                        if empty {
                            *fields[i].2 = Some(String::new());
                            core.spans
                                .insert(fields[i].1, (end - 2..end, Some(e.name().0.into())));
                        } else {
                            active = Some((i, end));
                        }
                    }
                }
                if !empty {
                    depth += 1;
                }
            }
            Event::End(_) => {
                if depth == 2 {
                    if let Some((i, from)) = active.take() {
                        *fields[i].2 = Some(std::mem::take(&mut text));
                        core.spans.insert(fields[i].1, (from..start, None));
                    }
                }
                depth -= 1;
            }
            Event::Text(t) if active.is_some() => text.push_str(&t.xml10_content()),
            Event::CData(t) if active.is_some() => text.push_str(&t.xml10_content()),
            Event::GeneralRef(_) if active.is_some() => {
                let raw = &xml[start..bom + reader.buffer_position() as usize];
                text.push_str(&quick_xml::escape::unescape(raw).map_err(|e| xml_error(part, e))?);
            }
            Event::Eof if depth == 0 && root => return Ok(core),
            Event::Eof => return Err(xml_error(part, "missing or incomplete coreProperties")),
            _ => {}
        }
    }
}

/// Reads the related core properties part, falling back to the conventional part name.
pub fn read_core_properties(pkg: &OpcPackage) -> Result<Option<CoreProperties>, OpcError> {
    let related = related_part(pkg, "", CORE_REL)?;
    let part = related
        .as_deref()
        .and_then(|p| pkg.find_part_ci(p))
        .or_else(|| pkg.find_part_ci(CORE_PART));
    part.map(|p| Ok(parse_core(p, &pkg.read_part_xml_utf8(p)?)?.props))
        .transpose()
}

/// Creates a UTF-8 core properties part with the supplied fields.
pub fn create_core_properties_xml(props: &CoreProperties) -> Result<String, OpcError> {
    let xml = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="{CP}" xmlns:dc="{DC}" xmlns:dcterms="{TERMS}" xmlns:xsi="{XSI}"/>"#
    );
    patch_core_properties_xml(&xml, props)
}

/// Updates only supplied fields, retaining existing tag names, attributes and sibling XML.
pub fn patch_core_properties_xml(xml: &str, props: &CoreProperties) -> Result<String, OpcError> {
    let mut core = parse_core(CORE_PART, xml)?;
    let mut edits = Vec::new();
    let mut added = String::new();
    for ((uri, name, value), (_, _, old)) in
        props.clone().fields().into_iter().zip(core.props.fields())
    {
        let Some(value) = value else { continue };
        validate_xml10_str(value)?;
        if uri == TERMS && !valid_w3cdtf(value) {
            return Err(xml_error(
                CORE_PART,
                format!("invalid W3CDTF date for {name}: {value:?}"),
            ));
        }
        if old.as_ref() == Some(value) {
            continue;
        }
        let text = xml_escape_text(value.as_str());
        if let Some((span, empty)) = core.spans.remove(name) {
            let replacement = match empty {
                Some(tag) => format!(">{text}</{tag}>"),
                None => text.into_owned(),
            };
            edits.push((span, replacement));
        } else {
            let mut attrs = String::new();
            let mut bind = |prefix: &str, ns: &str| {
                if core.prefixes.get(prefix).map(String::as_str) != Some(ns) {
                    attrs += &format!(r#" xmlns:{prefix}="{ns}""#);
                }
            };
            let prefix = match uri {
                DC => "dc",
                TERMS => "dcterms",
                _ => "cp",
            };
            bind(prefix, uri);
            if uri == TERMS {
                bind("xsi", XSI);
                attrs += r#" xsi:type="dcterms:W3CDTF""#;
            }
            added += &format!("<{prefix}:{name}{attrs}>{text}</{prefix}:{name}>");
        }
    }
    edits.sort_by_key(|(span, _)| span.start);
    let mut out = xml.to_owned();
    for (span, replacement) in edits.into_iter().rev() {
        out.replace_range(span, &replacement);
    }
    if added.is_empty() {
        return Ok(out);
    }
    let bytes = splice_into_root_element(CORE_PART, out.as_bytes(), "coreProperties", &added)?;
    String::from_utf8(bytes).map_err(|e| xml_error(CORE_PART, e))
}

// W3CDTF permits reduced date precision. A time always includes a zone.
fn valid_w3cdtf(s: &str) -> bool {
    let digits = |v: &str| !v.is_empty() && v.bytes().all(|b| b.is_ascii_digit());
    let pair = |v: &str, min, max| {
        v.len() == 2 && digits(v) && v.parse::<u8>().is_ok_and(|n| (min..=max).contains(&n))
    };
    let (date, time) = s.split_once('T').map_or((s, None), |(d, t)| (d, Some(t)));
    let mut parts = date.split('-');
    let year = parts.next().unwrap_or_default();
    if year.len() != 4 || !digits(year) {
        return false;
    }
    let Some(month) = parts.next() else {
        return time.is_none();
    };
    if !pair(month, 1, 12) {
        return false;
    }
    let Some(day) = parts.next() else {
        return time.is_none();
    };
    let y = year.parse::<u16>().unwrap();
    let leap = y.is_multiple_of(4) && (!y.is_multiple_of(100) || y.is_multiple_of(400));
    let days = match month {
        "02" => 28 + u8::from(leap),
        "04" | "06" | "09" | "11" => 30,
        _ => 31,
    };
    if !pair(day, 1, days) || parts.next().is_some() {
        return false;
    }
    let Some(time) = time else { return true };
    let hm = |v: &str| {
        v.split_once(':')
            .is_some_and(|(h, m)| pair(h, 0, 23) && pair(m, 0, 59))
    };
    let clock = if let Some(t) = time.strip_suffix('Z') {
        t
    } else if let Some((t, zone)) = time.split_once(['+', '-']) {
        if !hm(zone) {
            return false;
        }
        t
    } else {
        return false;
    };
    if hm(clock) {
        return true;
    }
    let Some((t, seconds)) = clock.rsplit_once(':') else {
        return false;
    };
    let (sec, fraction) = seconds.split_once('.').unwrap_or((seconds, "0"));
    hm(t) && pair(sec, 0, 59) && digits(fraction)
}

/// Whether part `name` is under `_xmlsignatures/`, compared ASCII case-insensitively.
fn is_signature_prefix(name: &str) -> bool {
    (name.as_bytes().get(..SIGNATURE_PREFIX.len()))
        .is_some_and(|p| p.eq_ignore_ascii_case(SIGNATURE_PREFIX.as_bytes()))
}

fn is_external(rel: &Relationship) -> bool {
    rel.target_mode
        .as_deref()
        .is_some_and(|m| m.eq_ignore_ascii_case("External"))
}

fn remove_elements_matching(
    part: &str,
    xml: &[u8],
    local: &str,
    attr: &str,
    pred: impl Fn(&str) -> bool,
) -> Result<Option<Vec<u8>>, OpcError> {
    let spans = find_elements_where(part, xml, local, |e| {
        element_attr_matches(part, e, attr, &pred)
    })?;
    Ok(cut_spans(xml, spans))
}

/// `xml` without `spans` (ascending, non-overlapping); `None` if there are none.
fn cut_spans(xml: &[u8], spans: Vec<Range<usize>>) -> Option<Vec<u8>> {
    if spans.is_empty() {
        return None;
    }
    let mut out = xml.to_vec();
    for span in spans.into_iter().rev() {
        out.drain(span);
    }
    Some(out)
}

/// Byte spans of every empty or paired `<local ...>` whose start tag satisfies `matches`
/// (BOM-aware).
fn find_elements_where(
    part: &str,
    xml: &[u8],
    local: &str,
    matches: impl Fn(&quick_xml::events::BytesStart<'_>) -> Result<bool, OpcError>,
) -> Result<Vec<Range<usize>>, OpcError> {
    let (slice, bom) = strip_utf8_bom(xml);
    let mut reader = Reader::from_reader(slice);
    let mut spans = Vec::new();
    let mut active: Option<(usize, usize)> = None;
    loop {
        let start = bom + reader.buffer_position() as usize;
        match reader.read_event().map_err(|err| xml_error(part, err))? {
            Event::DocType(_) => return Err(OpcError::DtdForbidden(part.into())),
            Event::Empty(e) if active.is_none() && e.local_name().as_ref() == local => {
                if matches(&e)? {
                    spans.push(start..(bom + reader.buffer_position() as usize));
                }
            }
            Event::Start(e) => {
                if let Some((_, depth)) = &mut active {
                    *depth += 1;
                } else if e.local_name().as_ref() == local && matches(&e)? {
                    active = Some((start, 1));
                }
            }
            Event::End(_) => {
                if let Some((span_start, depth)) = &mut active {
                    *depth -= 1;
                    if *depth == 0 {
                        spans.push(*span_start..(bom + reader.buffer_position() as usize));
                        active = None;
                    }
                }
            }
            Event::Eof => return Ok(spans),
            _ => {}
        }
    }
}

fn element_attr_matches(
    part: &str,
    e: &quick_xml::events::BytesStart<'_>,
    attr_local: &str,
    pred: &impl Fn(&str) -> bool,
) -> Result<bool, OpcError> {
    for attr in e.attributes() {
        let attr = attr.map_err(|err| xml_error(part, err))?;
        if attr.key.local_name().as_ref() == attr_local {
            return Ok(pred(&attr_text(part, &attr)?));
        }
    }
    Ok(false)
}

fn splice_into_root_element(
    part: &str,
    xml: &[u8],
    root_local: &str,
    snippet: &str,
) -> Result<Vec<u8>, OpcError> {
    let (slice, bom) = strip_utf8_bom(xml);
    let mut reader = Reader::from_reader(slice);
    let mut depth = 0usize;
    let mut root_end: Option<usize> = None;
    let mut empty_root: Option<(Range<usize>, String)> = None;
    loop {
        let start = bom + reader.buffer_position() as usize;
        match reader.read_event().map_err(|err| xml_error(part, err))? {
            Event::DocType(_) => return Err(OpcError::DtdForbidden(part.into())),
            Event::Empty(e) if depth == 0 && e.local_name().as_ref() == root_local => {
                let qname = e.name().as_ref().to_string();
                empty_root = Some((start..(bom + reader.buffer_position() as usize), qname));
                break;
            }
            Event::Start(e) => {
                if depth == 0 && e.local_name().as_ref() != root_local {
                    return Err(xml_error(
                        part,
                        format!("expected <{root_local}> root element"),
                    ));
                }
                depth += 1;
            }
            Event::End(_) => {
                if depth == 1 {
                    root_end = Some(start);
                    break;
                }
                depth = depth.saturating_sub(1);
            }
            Event::Eof => break,
            _ => {}
        }
    }

    if let Some((span, qname)) = empty_root {
        let raw = &xml[span.start..span.end];
        let trimmed = raw
            .strip_suffix(b"/>")
            .ok_or_else(|| xml_error(part, "malformed empty root tag"))?;
        let mut out = Vec::with_capacity(xml.len() + snippet.len() + qname.len() + 8);
        out.extend_from_slice(&xml[..span.start]);
        out.extend_from_slice(trimmed);
        out.push(b'>');
        out.extend_from_slice(snippet.as_bytes());
        out.extend_from_slice(b"</");
        out.extend_from_slice(qname.as_bytes());
        out.push(b'>');
        out.extend_from_slice(&xml[span.end..]);
        return Ok(out);
    }
    let pos = root_end.ok_or_else(|| xml_error(part, format!("missing </{root_local}>")))?;
    let mut out = Vec::with_capacity(xml.len() + snippet.len());
    out.extend_from_slice(&xml[..pos]);
    out.extend_from_slice(snippet.as_bytes());
    out.extend_from_slice(&xml[pos..]);
    Ok(out)
}

/// An attribute value with entity references resolved.
fn attr_text(part: &str, attr: &Attribute<'_>) -> Result<String, OpcError> {
    let value = attr.normalized_value(XmlVersion::Implicit1_0);
    Ok(value.map_err(|err| xml_error(part, err))?.into_owned())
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

/// Writes `bytes` to `dst` through a sibling temp file that replaces `dst` only once it is
/// complete and synced; on any failure `dst` is left untouched and the temp file is removed.
pub fn write_sibling_temp_atomic(dst: &Path, bytes: &[u8]) -> Result<(), OpcError> {
    let (tmp, file) = create_sibling_temp(dst).map_err(|e| io_error(dst, e))?;
    write_synced(file, bytes)
        .and_then(|()| fs::rename(&tmp, dst))
        .map_err(|e| {
            let _ = fs::remove_file(&tmp);
            io_error(dst, e)
        })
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

#[cfg(test)]
mod tests {
    use super::*;
    use zip::{CompressionMethod, DateTime};

    const _: fn() = || {
        fn shareable<T: Clone + Send + Sync>() {}
        shareable::<OpcPackage>();
    };

    const STORED: CompressionMethod = CompressionMethod::Stored;
    const DEFLATED: CompressionMethod = CompressionMethod::Deflated;

    fn stamp() -> DateTime {
        DateTime::from_date_and_time(2020, 5, 6, 7, 8, 10).unwrap()
    }

    fn zip_of(entries: &[(&str, &[u8], CompressionMethod)]) -> Vec<u8> {
        let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
        for &(name, bytes, method) in entries {
            let options = SimpleFileOptions::default()
                .compression_method(method)
                .last_modified_time(stamp());
            writer.start_file(name, options).unwrap();
            writer.write_all(bytes).unwrap();
        }
        writer.finish().unwrap().into_inner()
    }

    fn open(bytes: Vec<u8>) -> OpcPackage {
        OpcPackage::from_bytes(bytes, OpcConfig::default()).unwrap()
    }

    /// `A` (stored), `B` (deflated), `M` (stored), all stamped with [`stamp`].
    fn abm() -> OpcPackage {
        open(zip_of(&[
            ("A", b"a0", STORED),
            ("B", b"b0", DEFLATED),
            ("M", b"m0", STORED),
        ]))
    }

    fn patch(build: impl FnOnce(&mut PackagePatch) -> &mut PackagePatch) -> PackagePatch {
        let mut patch = PackagePatch::default();
        build(&mut patch);
        patch
    }

    type Entry = (String, CompressionMethod, Option<DateTime>, Vec<u8>);

    /// Name, compression method, timestamp and inflated bytes of every entry, in archive order.
    fn entries(zip_bytes: &[u8]) -> Vec<Entry> {
        let mut zip = ZipArchive::new(Cursor::new(zip_bytes)).unwrap();
        (0..zip.len())
            .map(|i| {
                let mut entry = zip.by_index(i).unwrap();
                let mut bytes = Vec::new();
                entry.read_to_end(&mut bytes).unwrap();
                let name = entry.name().unwrap().into_owned();
                (name, entry.compression(), entry.last_modified(), bytes)
            })
            .collect()
    }

    /// Entries without timestamps: added parts are stamped when written.
    fn untimed(zip_bytes: &[u8]) -> Vec<(String, CompressionMethod, Vec<u8>)> {
        let all = entries(zip_bytes).into_iter();
        all.map(|(name, method, _, bytes)| (name, method, bytes))
            .collect()
    }

    fn apply_all(pkg: &OpcPackage, patches: &[PackagePatch]) -> OpcPackage {
        let mut view = pkg.clone();
        for patch in patches {
            view = view.apply_patch_in_memory(patch).unwrap();
        }
        view
    }

    fn save_all(pkg: &OpcPackage, patches: &[PackagePatch]) -> Vec<u8> {
        let mut bytes = pkg.source_bytes().to_vec();
        for patch in patches {
            bytes = open(bytes).save_patched_to_bytes(patch).unwrap();
        }
        bytes
    }

    #[test]
    fn modify_then_modify_keeps_slot_method_and_timestamp() {
        let base = abm();
        let patches = [
            patch(|p| p.replace("A", "a1").replace("B", "b1")),
            patch(|p| p.replace("A", "a2")),
        ];
        let view = apply_all(&base, &patches);
        assert_eq!(view.entry_names(), ["A", "B", "M"]);
        assert_eq!(view.read_part("A").unwrap(), b"a2");
        let overlay = entries(&view.to_zip_bytes().unwrap());
        assert_eq!(overlay, entries(&save_all(&base, &patches)));
        let methods: Vec<_> = overlay.iter().map(|e| (e.1, e.2)).collect();
        let when = Some(stamp());
        assert_eq!(methods, [(STORED, when), (DEFLATED, when), (STORED, when)]);
    }

    #[test]
    fn added_part_keeps_its_slot_until_removed() {
        let base = abm();
        let added = apply_all(
            &base,
            &[patch(|p| p.add("Z", "z0")), patch(|p| p.add("C", "c0"))],
        );
        assert_eq!(added.entry_names(), ["A", "B", "M", "Z", "C"]);
        let modified = added
            .apply_patch_in_memory(&patch(|p| p.replace("Z", "z1")))
            .unwrap();
        assert_eq!(modified.entry_names(), ["A", "B", "M", "Z", "C"]);
        assert_eq!(modified.read_part("Z").unwrap(), b"z1");
        let saved = untimed(&modified.to_zip_bytes().unwrap());
        assert_eq!(saved[3], ("Z".into(), DEFLATED, b"z1".to_vec()));
        let removed = modified
            .apply_patch_in_memory(&patch(|p| p.remove("Z")))
            .unwrap();
        assert_eq!(removed.entry_names(), ["A", "B", "M", "C"]);
        assert!(!removed.has_part("Z"));
        assert!(matches!(
            removed.read_part("Z"),
            Err(OpcError::PartNotFound(_))
        ));
    }

    #[test]
    fn removed_base_part_comes_back_at_the_end_with_default_options() {
        let base = open(zip_of(&[("A", b"a0", STORED), ("B", b"b0", STORED)]));
        let removed = base
            .apply_patch_in_memory(&patch(|p| p.remove("A")))
            .unwrap();
        assert_eq!(removed.entry_names(), ["B"]);
        // `B` is logical entry 0 but physical entry 1.
        assert_eq!(removed.read_part("B").unwrap(), b"b0");
        for name in ["A", "a"] {
            let readded = removed
                .apply_patch_in_memory(&patch(|p| p.add(name, "new")))
                .unwrap();
            assert_eq!(readded.entry_names(), ["B", name]);
            let saved = entries(&readded.to_zip_bytes().unwrap());
            assert_eq!((saved[0].1, saved[0].2), (STORED, Some(stamp())));
            assert_eq!((saved[1].0.as_str(), saved[1].1), (name, DEFLATED));
            assert_ne!(saved[1].2, Some(stamp()));
            assert_eq!(saved[1].3, b"new");
        }
        let live = base.apply_patch_in_memory(&patch(|p| p.add("a", "dup")));
        assert!(matches!(live, Err(OpcError::DuplicatePart(n)) if n == "a"));
    }

    #[test]
    fn one_patch_may_remove_and_re_add_a_part() {
        let base = open(zip_of(&[("A", b"a0", STORED), ("B", b"b0", STORED)]));
        let swap = patch(|p| p.remove("A").add("a", "x"));
        let view = base.apply_patch_in_memory(&swap).unwrap();
        assert_eq!(view.entry_names(), ["B", "a"]);
        assert_eq!(
            untimed(&view.to_zip_bytes().unwrap()),
            untimed(&base.save_patched_to_bytes(&swap).unwrap())
        );
        let missing = base.apply_patch_in_memory(&patch(|p| p.remove("missing")));
        assert!(matches!(missing, Err(OpcError::PartNotFound(n)) if n == "missing"));
    }

    #[test]
    fn overlay_sequence_matches_sequential_saves() {
        let base = abm();
        let patches = [
            patch(|p| p.replace("A", "a1").add("Z", "z0")),
            patch(|p| p.replace("Z", "z1").remove("B")),
            patch(|p| p.remove("A").add("C", "c0")),
            patch(|p| p.add("a", "a-new").replace("M", "m1")),
        ];
        let view = apply_all(&base, &patches);
        let sequential = save_all(&base, &patches);
        assert_eq!(view.entry_names(), open(sequential.clone()).entry_names());
        assert_eq!(untimed(&view.to_zip_bytes().unwrap()), untimed(&sequential));
        assert_eq!(view.source_bytes(), base.source_bytes());
    }

    #[test]
    fn unpacked_budget_subtracts_before_adding() {
        let bytes = zip_of(&[("A", &[0; 100], STORED), ("B", &[1; 50], STORED)]);
        let cfg = OpcConfig {
            max_unpacked_bytes: 150,
            ..OpcConfig::default()
        };
        let full = OpcPackage::from_bytes(bytes, cfg).unwrap();
        for size in [100, 99] {
            let p = patch(|p| p.replace("A", vec![2; size]));
            full.apply_patch_in_memory(&p).unwrap();
        }
        let swap = patch(|p| p.remove("B").add("C", vec![3; 50]));
        let swapped = full.apply_patch_in_memory(&swap).unwrap();
        assert_eq!(swapped.unpacked_bytes, 150);
        let over = |p: &PackagePatch| match full.apply_patch_in_memory(p) {
            Err(OpcError::UnpackedBudgetExceeded { entry, limit: 150 }) => entry,
            other => panic!(
                "expected the unpacked budget to run out, got {:?}",
                other.err()
            ),
        };
        assert_eq!(over(&patch(|p| p.replace("A", vec![2; 101]))), "A");
        assert_eq!(over(&patch(|p| p.add("C", "c"))), "C");
        let saved = full.save_patched_to_bytes(&patch(|p| p.add("C", "c")));
        assert!(matches!(
            saved,
            Err(OpcError::UnpackedBudgetExceeded { .. })
        ));

        let mut huge = full.clone();
        huge.cfg.max_unpacked_bytes = u64::MAX;
        huge.unpacked_bytes = u64::MAX - 1;
        let overflow = huge.apply_patch_in_memory(&patch(|p| p.add("C", "cc")));
        assert!(
            matches!(overflow, Err(OpcError::UnpackedBudgetExceeded { entry, .. }) if entry == "C")
        );
    }

    #[test]
    fn compressed_budget_refuses_oversized_output_and_leaves_destination() {
        let bytes = zip_of(&[("A", b"a0", STORED)]);
        let limit = bytes.len() as u64;
        let cfg = OpcConfig {
            max_compressed_bytes: limit,
            ..OpcConfig::default()
        };
        let pkg = OpcPackage::from_bytes(bytes.clone(), cfg).unwrap();
        assert_eq!(pkg.to_zip_bytes().unwrap(), bytes);
        let grow = patch(|p| p.add("big.bin", "payload"));
        let is_over = |r: Result<Vec<u8>, OpcError>| matches!(r, Err(OpcError::CompressedBudgetExceeded { path: None, limit: l }) if l == limit);
        assert!(is_over(pkg.save_patched_to_bytes(&grow)));
        assert!(is_over(
            pkg.apply_patch_in_memory(&grow).unwrap().to_zip_bytes()
        ));

        let dir = std::env::temp_dir().join(format!("bitefoundry-opc-unit-{}", std::process::id()));
        fs::create_dir_all(&dir).unwrap();
        let dst = dir.join("budget.zip");
        fs::write(&dst, &bytes).unwrap();
        assert!(matches!(
            pkg.save_patched(&dst, &grow),
            Err(OpcError::CompressedBudgetExceeded { .. })
        ));
        assert_eq!(fs::read(&dst).unwrap(), bytes);
        assert_eq!(
            fs::read_dir(&dir).unwrap().count(),
            1,
            "no temp file is left"
        );
        fs::remove_dir_all(&dir).unwrap();
    }

    const ORIGIN_REL: &str =
        "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin";
    const SIGNATURE_REL: &str =
        "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/signature";

    /// A package whose signature origin, its relationships and one signature live under `dir`.
    fn signed_package(dir: &str) -> (OpcPackage, [String; 3]) {
        let sig_parts = [
            format!("{dir}/origin.sigs"),
            format!("{dir}/_rels/origin.sigs.rels"),
            format!("{dir}/sig1.xml"),
        ];
        let ct = format!(
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/{dir}/sig1.xml" ContentType="application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml"/></Types>"#
        );
        let rels = format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="doc.xml"/><Relationship Id="rId2" Type="{ORIGIN_REL}" Target="{dir}/origin.sigs"/></Relationships>"#
        );
        let origin_rels = format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{SIGNATURE_REL}" Target="sig1.xml"/></Relationships>"#
        );
        let parts: [(&str, &[u8]); 6] = [
            ("[Content_Types].xml", ct.as_bytes()),
            ("_rels/.rels", rels.as_bytes()),
            ("doc.xml", b"<doc/>"),
            (&sig_parts[0], b""),
            (&sig_parts[1], origin_rels.as_bytes()),
            (&sig_parts[2], b"<Signature/>"),
        ];
        (OpcPackage::create(&parts).unwrap(), sig_parts)
    }

    #[test]
    fn signatures_block_edits_until_stripped_and_return_on_undo() {
        for dir in ["_xmlsignatures", "custom"] {
            let (signed, sig_parts) = signed_package(dir);
            assert!(signed.is_digitally_signed().unwrap().is_some(), "{dir}");
            assert_eq!(signed.to_zip_bytes().unwrap(), signed.source_bytes());
            let signed_err =
                |r: Result<(), OpcError>| matches!(r, Err(OpcError::DigitallySigned(_)));
            let edit = patch(|p| p.replace("doc.xml", "<doc>1</doc>"));
            assert!(signed_err(signed.apply_patch_in_memory(&edit).map(drop)));
            assert!(signed_err(signed.save_patched_to_bytes(&edit).map(drop)));

            let mut strip = edit.clone();
            strip.strip_signatures();
            let effective = signed.resolve_effective_patch(&strip).unwrap();
            assert!(
                sig_parts.iter().all(|p| effective.removed.contains(p)),
                "{dir}"
            );
            assert!(effective.modified.contains_key("_rels/.rels"));
            assert!(effective.modified.contains_key("[Content_Types].xml"));
            let unsigned = signed.apply_patch_in_memory(&strip).unwrap();
            assert_eq!(unsigned.is_digitally_signed().unwrap(), None);
            let saved = open(unsigned.to_zip_bytes().unwrap());
            assert_eq!(saved.is_digitally_signed().unwrap(), None);

            let mut undo = PackagePatch::default();
            for name in ["doc.xml", "_rels/.rels", "[Content_Types].xml"] {
                undo.replace(name, signed.read_part(name).unwrap());
            }
            for name in &sig_parts {
                undo.add(name.clone(), signed.read_part(name).unwrap());
            }
            let restored = unsigned.apply_patch_in_memory(&undo).unwrap();
            assert!(restored.is_digitally_signed().unwrap().is_some(), "{dir}");
            assert!(signed_err(restored.to_zip_bytes().map(drop)));
            let empty = PackagePatch::default();
            assert!(signed_err(restored.save_patched_to_bytes(&empty).map(drop)));
            assert!(signed_err(restored.apply_patch_in_memory(&edit).map(drop)));
        }
    }

    #[test]
    fn case_variant_signature_parts_are_detected_refused_and_stripped() {
        // OPC part names are case-insensitive: this origin outside `_xmlsignatures/` is only
        // reachable through `_RELS/.RELS`, and its targets differ in case from the stored names.
        let ct = r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/custom/sig1.xml" ContentType="application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml"/><Override PartName="/_XMLSIGNATURES/sig2.xml" ContentType="application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml"/></Types>"#;
        let rels = format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="doc.xml"/><Relationship Id="rIdSig" Type="{ORIGIN_REL}" Target="custom/origin.sigs"/></Relationships>"#
        );
        let origin_rels = format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{SIGNATURE_REL}" Target="sig1.xml"/></Relationships>"#
        );
        let origin_only: [(&str, &[u8]); 6] = [
            ("[content_types].xml", ct.as_bytes()),
            ("_RELS/.RELS", rels.as_bytes()),
            ("doc.xml", b"<doc/>"),
            ("Custom/Origin.sigs", b""),
            ("Custom/_RELS/Origin.sigs.rels", origin_rels.as_bytes()),
            ("Custom/Sig1.xml", b"<Signature/>"),
        ];
        let xmlsig = [("_XMLSIGNATURES/sig2.xml", b"<Signature/>".as_slice())];
        let cases = [
            (
                origin_only.to_vec(),
                "_RELS/.RELS relationship rIdSig -> custom/origin.sigs",
            ),
            (
                [&origin_only[..], &xmlsig].concat(),
                "entry _XMLSIGNATURES/sig2.xml",
            ),
        ];
        for (parts, why) in cases {
            let signed = OpcPackage::create(&parts).unwrap();
            assert_eq!(signed.is_digitally_signed().unwrap().as_deref(), Some(why));
            let edit = patch(|p| p.replace("doc.xml", "<doc>1</doc>"));
            assert!(
                matches!(
                    signed.save_patched_to_bytes(&edit),
                    Err(OpcError::DigitallySigned(_))
                ),
                "{why}"
            );

            let mut strip = edit.clone();
            strip.strip_signatures();
            let saved = open(signed.save_patched_to_bytes(&strip).unwrap());
            assert_eq!(saved.is_digitally_signed().unwrap(), None, "{why}");
            assert_eq!(
                saved.entry_names(),
                ["[content_types].xml", "_RELS/.RELS", "doc.xml"],
                "{why}"
            );
            assert_eq!(saved.read_part("doc.xml").unwrap(), b"<doc>1</doc>");
            let rels = saved.read_part_xml_utf8("_RELS/.RELS").unwrap();
            assert!(
                rels.contains(r#"Id="rId1""#) && !rels.contains("digital-signature"),
                "{why}"
            );
            let ct = saved.read_part_xml_utf8("[content_types].xml").unwrap();
            assert!(!ct.contains("<Override"), "{why}");
        }
    }

    #[test]
    fn revision_tracks_distinct_views() {
        let bytes = zip_of(&[("A", b"a0", STORED)]);
        let first = open(bytes.clone());
        let second = open(bytes.clone());
        assert_ne!(first.revision(), second.revision());
        assert_eq!(first.clone().revision(), first.revision());
        let unchanged = first
            .apply_patch_in_memory(&PackagePatch::default())
            .unwrap();
        assert_eq!(unchanged.revision(), first.revision());
        assert!(!unchanged.has_overlay());

        let edited = first
            .apply_patch_in_memory(&patch(|p| p.replace("A", "a1")))
            .unwrap();
        let again = edited
            .apply_patch_in_memory(&patch(|p| p.replace("A", "a2")))
            .unwrap();
        assert!(edited.has_overlay() && again.has_overlay());
        let revisions = [first.revision(), edited.revision(), again.revision()];
        assert!(revisions[0] != revisions[1] && revisions[1] != revisions[2]);
        assert_ne!(revisions[0], revisions[2]);
        assert_eq!(again.source_bytes(), bytes);
        assert_eq!(first.to_zip_bytes().unwrap(), bytes);
        assert_eq!(again.config(), OpcConfig::default());
    }

    #[test]
    fn part_revision_changes_only_for_written_parts() {
        let base = abm();
        let id = base.base.id;
        assert!(["A", "B", "M"]
            .iter()
            .all(|n| base.part_revision(n) == Some(id)));
        assert_eq!(base.part_revision("missing"), None);
        assert_ne!(
            abm().part_revision("A"),
            Some(id),
            "each archive has its own id"
        );

        let first = base
            .apply_patch_in_memory(&patch(|p| p.replace("A", "a1").add("Z", "z0")))
            .unwrap();
        let (a1, z0) = (first.part_revision("A"), first.part_revision("Z"));
        assert!(a1.is_some_and(|r| r != id) && z0.is_some_and(|r| r != id));
        assert_eq!(first.part_revision("B"), Some(id));
        let second = first
            .apply_patch_in_memory(&patch(|p| p.replace("B", "b1").remove("M")))
            .unwrap();
        assert_eq!(
            (second.part_revision("A"), second.part_revision("Z")),
            (a1, z0)
        );
        assert!(![Some(id), a1, z0].contains(&second.part_revision("B")));
        assert_eq!(second.part_revision("M"), None);
        let third = second
            .apply_patch_in_memory(&patch(|p| p.replace("Z", "z1")))
            .unwrap();
        assert_ne!(third.part_revision("Z"), z0);
        assert_eq!(third.part_revision("A"), a1);
    }

    #[test]
    fn to_saved_package_shares_untouched_bytes_and_rebases_overlays() {
        let (signed, _) = signed_package("_xmlsignatures");
        for pkg in [abm(), signed] {
            let (same, bytes) = pkg.to_saved_package().unwrap();
            assert!(Arc::ptr_eq(&bytes, &pkg.base.bytes));
            assert_eq!(same.revision(), pkg.revision());
        }

        let cfg = OpcConfig {
            max_compressed_bytes: 1 << 20,
            ..OpcConfig::default()
        };
        let base = OpcPackage::from_bytes(abm().source_bytes().to_vec(), cfg).unwrap();
        let edit = patch(|p| p.replace("A", "a1").remove("B").add("Z", "z0"));
        let view = base.apply_patch_in_memory(&edit).unwrap();
        let (saved, bytes) = view.to_saved_package().unwrap();
        assert!(!saved.has_overlay() && saved.source_bytes() == &*bytes);
        assert_eq!(saved.config(), cfg);
        assert_ne!(saved.revision(), view.revision());
        let reopened = open(bytes.to_vec());
        assert_eq!(saved.entry_names(), reopened.entry_names());
        assert_eq!(saved.entry_names(), view.entry_names());
        assert_eq!(saved.base.inflated_sizes, reopened.base.inflated_sizes);
        assert_eq!(saved.unpacked_bytes, reopened.unpacked_bytes);
        for (i, (name, source)) in saved.names.iter().zip(&saved.sources).enumerate() {
            assert!(matches!(source, PartSource::Base(j) if *j == i));
            assert_eq!(
                saved.read_part(name).unwrap(),
                view.read_part(name).unwrap()
            );
            assert_eq!(saved.part_revision(name), Some(saved.base.id));
        }

        let sign = patch(|p| p.add("_xmlsignatures/sig1.xml", "<Signature/>"));
        let signed_view = abm().apply_patch_in_memory(&sign).unwrap();
        let refused = signed_view.to_saved_package();
        assert!(matches!(refused, Err(OpcError::DigitallySigned(_))));
    }

    #[test]
    fn to_saved_package_enforces_the_compressed_budget() {
        let bytes = zip_of(&[("A", b"a0", STORED)]);
        let limit = bytes.len() as u64;
        let mut pkg = OpcPackage::from_bytes(bytes, OpcConfig::default()).unwrap();
        pkg.cfg.max_compressed_bytes = limit;
        let grown = pkg
            .apply_patch_in_memory(&patch(|p| p.add("big.bin", "payload")))
            .unwrap();
        pkg.cfg.max_compressed_bytes = limit - 1;
        for view in [&grown, &pkg] {
            let over = view.to_saved_package().map(drop);
            assert!(
                matches!(over, Err(OpcError::CompressedBudgetExceeded { path: None, limit: l }) if l == view.cfg.max_compressed_bytes)
            );
        }
    }

    #[test]
    fn write_sibling_temp_atomic_replaces_or_leaves_destination() {
        let dir =
            std::env::temp_dir().join(format!("bitefoundry-opc-atomic-{}", std::process::id()));
        fs::create_dir_all(&dir).unwrap();
        let dst = dir.join("out.bin");
        write_sibling_temp_atomic(&dst, b"one").unwrap();
        write_sibling_temp_atomic(&dst, b"two").unwrap();
        assert_eq!(fs::read(&dst).unwrap(), b"two");

        let missing = dir.join("missing").join("out.bin");
        let err = write_sibling_temp_atomic(&missing, b"x");
        assert!(matches!(err, Err(OpcError::Io { path: Some(p), .. }) if p == missing));
        // Renaming a file over a non-empty directory fails after the temp file was written.
        let blocked = dir.join("blocked");
        fs::create_dir_all(&blocked).unwrap();
        fs::write(blocked.join("keep"), b"k").unwrap();
        assert!(write_sibling_temp_atomic(&blocked, b"x").is_err());
        assert_eq!(fs::read(blocked.join("keep")).unwrap(), b"k");
        let mut left: Vec<_> = fs::read_dir(&dir)
            .unwrap()
            .map(|e| e.unwrap().file_name().into_string().unwrap())
            .collect();
        left.sort();
        assert_eq!(left, ["blocked", "out.bin"], "no temp file is left");
        fs::remove_dir_all(&dir).unwrap();
    }
}
