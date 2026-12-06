# BiteFoundry OOXML Catalog

> Check this catalog before writing any ZIP, `.rels`, `[Content_Types].xml`, or XML-safety helper in a BiteFoundry format crate or app.

## Crates at a Glance

| Crate | Version | Status | Purpose | Use When |
|---|---|---|---|---|
| `bitefoundry-opc` | `0.4.0` | Shipped | Lossless OPC ZIP packaging: validated open & `OpcPackage::create`, part reads, multi-part patch save via `raw_copy_file`, BOM/paired-tag `.rels` & `[Content_Types].xml` helpers (`add_relationship`, `ensure_content_type_default`/`override`), opt-in full signature-graph stripping (`PackagePatch::strip_signatures`), streaming unpack budget, traversal/duplicate/XXE/signature guards, ordinary-path atomic replace | Any crate or app that reads, creates, or edits `.xlsx` / `.xlsm` / `.docx` / `.pptx` packages |
| `bitefoundry-xlsx` | `0.4.0` | Shipped | Lossless `.xlsx`/`.xlsm` reader, number/date formatting (`1900` serial-60 + `date1904`), surgical cell editor (SST-safe `inlineStr`, `calcChain` cleanup), optional `ironcalc =0.9.1` recalculation (`calc`), optional `serde`, optional `ratatui 0.30` virtualized `SpreadsheetGrid` (`tui`) | Any crate or app that reads, previews, or edits `.xlsx` / `.xlsm` workbooks |
| `bitefoundry-docx` | `0.4.0` | Shipped | Lossless `.docx`/`.docm` reader with `styles.xml` inheritance (`docDefaults` + `basedOn`), run highlight/vertAlign, paragraph spacing/indent, table grid/merge metadata, inline images, `DocStats` counting, blank doc creation (`create_blank`), surgical paragraph/table/image batch edits (`apply_edits_*`), paragraph-scoped & global Track Changes (`track_all_changes`, Word-compliant sibling `<w:ins>`), boundary-safe split-run `fill`, optional `serde`, optional `ratatui 0.30` `DocViewer` (`tui`) | Any crate or app that reads, creates, edits, inspects redlines/comments, or fills `.docx` / `.docm` documents |
| `bitefoundry-pptx` | — | Planned (Phase 3) | Slide/shape outline, lossless `set --text`, narrow PNG `render` | Not shipped — do not depend on it yet |

## `bitefoundry-opc` Public API

- **Open, create & config** — `OpcPackage::{open, open_with_config, from_bytes, create}`, `OpcConfig { max_unpacked_bytes }`, `DEFAULT_MAX_UNPACKED_BYTES` (512 MiB).
- **Read parts** — `entry_names`, `has_part`, `read_part`, `read_part_xml_utf8` (UTF-8 checked, DTD rejected), `strip_utf8_bom`.
- **Patch & save** — `PackagePatch::{replace, remove, add, strip_signatures}`, `OpcPackage::{save_patched, save_patched_to_bytes}`.
- **Signatures** — `OpcPackage::is_digitally_signed` (`_xmlsignatures/` entries or a `_rels/.rels` `digital-signature/origin` relationship); default save refuses signed packages with `DigitallySigned`, while `PackagePatch::strip_signatures()` removes the full signature relationship graph cleanly.
- **Relationships** — `Relationship`, `rels_path_for`, `parse_relationships`, `resolve_rel_target`, `add_relationship`, `remove_relationship_by_target`.
- **Content types & XML** — `ContentTypeUpdate`, `ensure_content_type_default`, `ensure_content_type_override`, `remove_content_type_override`, `reject_doctype`, `xml_escape_text`.
- **Errors** — `OpcError` (`Io`, `Zip`, `UnsafeEntryPath`, `DuplicatePart`, `UnpackedBudgetExceeded`, `DigitallySigned`, `DtdForbidden`, `PartNotFound`, `InvalidUtf8`, `Xml`).

## Guarantees

- **Untouched entries are byte-identical** — copied with `ZipWriter::raw_copy_file` (compressed payload, CRC32, method, and metadata unchanged); entry order is kept and added parts are appended.
- **Edited XML is spliced, not re-serialized** — `.rels` and `[Content_Types].xml` removals cut only the matching element's byte span.
- **Hostile packages are rejected on open** — unsafe entry paths (`..`, absolute, backslash, drive prefix, NUL, empty), duplicate entries, and archives whose streamed uncompressed size exceeds the budget.
- **No DTDs** — any `<!DOCTYPE>` in a read or written XML part fails with `DtdForbidden`.
- **Signed packages are never written** — saves fail with `DigitallySigned` and the original file is left unchanged.
- **Atomic replace on ordinary paths** — `save_patched` writes a sibling temp file and renames it over the target (also on OneDrive / reparse-point folders); on failure the original stays intact and the temp file is removed.

## Workspace Boundaries

| Crate | Cargo Features | Allowed Dependencies |
|---|---|---|
| `bitefoundry-opc` | — (none) | `zip` (`deflate-flate2-zlib-rs` only) + `quick-xml`. No TUI, HTTP, font, image, CLI, or formula-calc crates — enforced by the `opc-dep-hygiene` CI job (`ratatui`, `reqwest`, `axum`, `fontdb`, `ironcalc`, `cosmic-text`, `image`). |
| `bitefoundry-xlsx` | `calc`, `serde`, `tui` (default: none) | `bitefoundry-opc` + `quick-xml` by default. `ironcalc` / `ironcalc_base` `=0.9.1` only behind `calc` (IronCalc's `.xlsx` exporter is never used); `ratatui`/`unicode-width`/`bitefoundry-theme` only behind `tui`. |
| `bitefoundry-docx` | `serde`, `tui` (default: none) | `bitefoundry-opc` + `quick-xml` by default. `serde` only behind `serde`; `ratatui`/`unicode-width`/`bitefoundry-theme` only behind `tui`. |
| `bitefoundry-pptx` (planned) | `render`, `tui` | Free-only (`OFL` / `Apache-2.0` / `MIT`) fonts behind `render`; no bundled commercial fonts. |

Each format crate must build with `default-features = false` without pulling `bitefoundry-runtime` updater/daemon, `bitefoundry-html` js/serve/graphics, or `bitefoundry-media` svg-graphics.

## Real Office Verification

`scripts/verify-office-reopen.ps1 -XlsxPath <out.xlsx> -DocxPath <out.docx> -PptxPath <out.pptx>` runs `officecli validate` (+ `officecli close`) and reopens each file read-only in Excel / Word / PowerPoint (`Office16` COM). It fails when Office cannot open a file cleanly.
