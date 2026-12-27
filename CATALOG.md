# BiteFoundry OOXML Catalog

> Check this catalog before writing any ZIP, `.rels`, `[Content_Types].xml`, or XML-safety helper in a BiteFoundry format crate or app.

## Crates at a Glance

| Crate | Version | Status | Purpose | Use When |
|---|---|---|---|---|
| `bitefoundry-opc` | `0.16.0` | Shipped | Lossless OPC ZIP packaging: validated open & `OpcPackage::create`, part reads, multi-part patch save via `raw_copy_file`, BOM/paired-tag `.rels` & `[Content_Types].xml` helpers (`add_relationship`, `ensure_content_type_default`/`override`), opt-in full signature-graph stripping (`PackagePatch::strip_signatures`), streaming unpack budget, traversal/duplicate/XXE/signature guards, ordinary-path atomic replace | Any crate or app that reads, creates, or edits `.xlsx` / `.xlsm` / `.docx` / `.pptx` packages |
| `bitefoundry-xlsx` | `0.16.0` | Shipped | Lossless `.xlsx`/`.xlsm` reader, number/date formatting (`1900` serial-60 + `date1904`), surgical cell editor (SST-safe `inlineStr`, `calcChain` cleanup), optional `ironcalc =0.9.1` recalculation (`calc`), optional `serde`, optional `ratatui 0.30` virtualized `SpreadsheetGrid` (`tui`) | Any crate or app that reads, previews, or edits `.xlsx` / `.xlsm` workbooks |
| `bitefoundry-docx` | `0.16.0` | Shipped | Lossless `.docx`/`.docm` reading, blank document creation, rich run/style/numbering authoring, isolated header/footer/note story editing (`EditHeaderFooter`, `EditNoteStory`), multi-section breaks & page decorations, bookmarks & field refresh, inline/replace images (incl. GIF), DrawingML textboxes, OMML equations, chart data & cascade orphan GC, merged-table column & styling ops, tracked formatting & row/table insert/delete, Word 365 threaded/durable comments, core properties & passwordless protection settings, template fill and mail merge. Optional `serde` and `ratatui` `DocViewer` (`tui`). | Read, create, edit, review, fill or sanitize Word documents |
| `bitefoundry-pptx` | `0.16.0` | Shipped | `PptxDeck` opens or creates widescreen presentations, resolves slide, layout and master inheritance, and batches `PptxEdit` operations into a `PackagePatch` and `EditReplay`. | Read, create, edit, fill or sanitize PowerPoint decks |

## PowerPoint operations

- Inspect slide order, sections, custom shows, layouts, themes, shapes, tables and styles, chart series, speaker notes and comments.
- Use stable slide IDs in `apply_edits` to add, duplicate, reorder or delete slides, change backgrounds and transitions, and edit text, pictures, groups, connectors, hyperlinks and tables. Supply embedded XLSX bytes when editing chart series.
- Edit speaker notes, add comments, reply to or resolve modern threads, fill templates, replace text and selectively remove metadata, notes, comments or hidden slides. Save with `save_patched` or `save_patched_to_bytes`.

## Word document operations

- **Tracked changes.** Edits to paragraph text retain tracking in revised paragraphs. Use `track_all_changes` to track paragraph text/formatting (`w:ins`, `w:del`, `w:pPrChange`, `w:rPrChange`) and row insertion / row or whole-table deletion (`w:trPr/w:ins`, `w:trPr/w:del`) throughout the body. Read and toggle `<w:trackRevisions/>` via `track_revisions()` and `DocEdit::SetTrackRevisions`.
  List body revisions and accept or reject them by ID or in bulk, reclaiming newly orphaned sole-use media, promoting `vMerge` continuations, and inserting a `<w:p/>` filler when an entire sole body table is removed. Review covers insertions and deletions, named `w:moveFrom` / `w:moveTo` pairs, property revisions (`w:rPrChange`, `w:pPrChange`, `w:tblPrChange`, `w:tblGridChange`, `w:tblPrExChange`, `w:trPrChange`, `w:tcPrChange`, `w:sectPrChange`), and row insertions and deletions under `w:trPr`.
  Bulk review counts unsupported revisions that remain, including `w:cellIns`, `w:cellDel`, `w:cellMerge` and `w:numberingChange`.
- **Comments.** Anchor a comment to a whole paragraph or to a character range within or across runs and paragraphs, edit existing comment bodies (`DocEdit::EditComment`) while preserving `w:id`, `w14:paraId` and `durable_id`, and read back scalar endpoints (`start_char`, `end_path`, `end_char`), `para_id`, `durable_id`, and quoted text. New comments write `commentsExtended.xml`, `commentsIds.xml` (`w16cid:durableId`), and `commentsExtensible.xml` (`w16cex:dateUtc`). Deleting a comment removes its replies, anchors, and matching durable entries across all comment parts.
- **Document structure & stories.** Read and author rich run typography (`char_style`, `underline_style`, `double_strike`, `letter_spacing_twips`, `east_asia_font`, `highlight="none"` with canonical `RPR_ORDER` lossless splicing), custom paragraph/character styles (`UpsertStyle`), `docDefaults` (`SetDocDefaults`), expanded `ListKind` formats and list restarts (`start_override`). Edit merged tables (column add/delete, `vMerge`-preserving row insert, `SetTableProps`, `RowHeight`, cell margins/text direction/no-wrap, `table_format()` readback), inline/replaced images (`InsertInlineImage`, `ReplaceImage`, PNG/JPEG/BMP/WebP/GIF), text watermarks, and rich header/footer/footnote/endnote stories (`EditHeaderFooter` with slot-level CoW and `First`/`Even` activation preservation, `EditNoteStory` preserving note reference marks and BOMs). Insert or delete section breaks (`InsertSectionBreak`, `DeleteSectionBreak` preserving inherited headers/footers) and author/read page decorations (`SetPageDecorations`: `pgBorders`, `<w:background>` + `displayBackgroundShape`, `vAlign`, `lnNumType`, `page_background()`). Deleting a table row/column, section break, image, textbox, or chart reclaims parts it leaves unreferenced.
- **Content, bookmarks, fields & objects.** Work with inline and block-level SDT content controls, insert/replace/delete OMML equations (`InsertEquation`, `SetEquation`, `DeleteEquation`), insert/edit/delete DrawingML text boxes (`InsertTextbox`, `SetTextboxText`, `DeleteTextbox`), and read/update/delete DrawingML charts (`UpdateChart` with shared chart/workbook CoW and OPC-validated `embedded_xlsx_bytes`, `DeleteChart` with relationship-typed cascade `orphan_gc`). Inspect and edit bookmarks (`bookmarks()`, `AddBookmark`, `DeleteBookmark`), insert fields (`InsertField` in body and stories) and refresh cached `DATE`/`REF` values (`update_fields_bytes`/`save`), insert or update TOC entries, fill placeholders across split runs, and merge records into the body, headers and footers.
- **Protection, properties and cleanup.** Edits respect document protection; read and write `docProps/core.xml` (`SetCoreProperties`) and passwordless `<w:documentProtection>` (`SetDocumentProtection`). By default, `sanitize` removes comments and document properties and accepts revisions in the body, headers, footers, footnotes and endnotes. If unsupported revisions remain during acceptance, sanitization fails before saving.
- **TUI `DocViewer` (`tui` feature).** Renders merged tables via `resolve_table_footprints` and `grid_cols_dxa`, `RevisionViewMode` (`AllMarkup`/`Final`/`Original`), active comment badges (`[✓#id]`, reply counts), notes appendix, wrap-safe match-by-match search cursor, and `DocHit::{BlockPath, Comment, Revision, Note, Hyperlink}`.

## `bitefoundry-opc` Public API

- **Open, create & config** — `OpcPackage::{open, open_with_config, from_bytes, create}`, `OpcConfig { max_unpacked_bytes, max_compressed_bytes }` (both default to 512 MiB).
- **Read parts** — `source_bytes`, `entry_names`, `find_part_ci`, `has_part`, `read_part`, `read_part_xml_utf8` (UTF-8 checked, DTD rejected), `strip_utf8_bom`.
- **Patch & save** — `PackagePatch::{replace, remove, add, strip_signatures}`, `OpcPackage::{save_patched, save_patched_to_bytes}`.
- **Signatures** — `OpcPackage::is_digitally_signed` (`_xmlsignatures/` entries or a `_rels/.rels` `digital-signature/origin` relationship); default save refuses signed packages with `DigitallySigned`, while `PackagePatch::strip_signatures()` removes the full signature relationship graph cleanly.
- **Relationships** — `Relationship::is_external`, `rels_path_for`, `rels_source`, `parse_relationships`, `related_part`, `resolve_rel_target`, `next_rel_id`, `add_relationship`, `add_external_relationship`, `remove_relationship_by_id`, `remove_relationship_by_target`, `remove_relationships_by_resolved_target`.
- **Core properties** — `CoreProperties`, `read_core_properties`, `create_core_properties_xml`, `patch_core_properties_xml`.
- **Content types & XML** — `ContentTypeUpdate`, `ensure_content_type_default`, `ensure_content_type_override`, `remove_content_type_override`, `remove_content_type_default`, `reject_doctype`, `xml_escape_text`, `xml_escape_attr`, `is_valid_xml10_char`, `validate_xml10_str`.
- **Raw XML** — `raw_xml` (XPath subset, namespaces by URI, `offset`/`limit`), `AddedParts::raw_set` with `RawSet`/`RawAction`, `add_part` with `AddPart`, all over a `PartView`; `check_xml`. Each format crate has them as `RawSet`/`AddPart` edits and a `raw_xml` method.
- **Validation** — `validate_package(bytes) -> ValidationReport` (ZIP, well-formed XML, content types, relationships); `bitefoundry_docx::validate`, `bitefoundry_pptx::validate` and `bitefoundry_xlsx::validate` add their format's checks.
- **Errors** — `OpcError` (`Io`, `Zip`, `UnsafeEntryPath`, `DuplicatePart`, `UnpackedBudgetExceeded`, `DigitallySigned`, `DtdForbidden`, `PartNotFound`, `InvalidUtf8`, `Xml`, `Raw`).

## Guarantees

- **Untouched entries are byte-identical** — copied with `ZipWriter::raw_copy_file` (compressed payload, CRC32, method, and metadata unchanged); entry order is kept and added parts are appended.
- **Edited XML is spliced, not re-serialized** — `.rels` and `[Content_Types].xml` removals cut only the matching element's byte span.
- **Hostile packages are rejected on open** — unsafe entry paths (`..`, absolute, backslash, drive prefix, NUL, empty), duplicate entries, and archives whose streamed uncompressed size exceeds the budget.
- **No DTDs** — any `<!DOCTYPE>` in a read or written XML part fails with `DtdForbidden`.
- **Signed packages** — saves fail with `DigitallySigned` unless the caller explicitly requests signature stripping.
- **Atomic replace on ordinary paths** — `save_patched` writes a sibling temp file and renames it over the target (also on OneDrive / reparse-point folders); on failure the original stays intact and the temp file is removed.

## Workspace Boundaries

| Crate | Cargo Features | Allowed Dependencies |
|---|---|---|
| `bitefoundry-opc` | `serde` (default: none) | `zip` (`deflate-flate2-zlib-rs` only) + `quick-xml` by default; `serde` only behind `serde`. No TUI, HTTP, font, image, CLI, or formula-calc crates — enforced by the `opc-dep-hygiene` CI job (`ratatui`, `reqwest`, `axum`, `fontdb`, `ironcalc`, `cosmic-text`, `image`). |
| `bitefoundry-xlsx` | `calc`, `serde`, `tui` (default: none) | `bitefoundry-opc` + `quick-xml` by default. `ironcalc` / `ironcalc_base` `=0.9.1` only behind `calc` (IronCalc's `.xlsx` exporter is never used); `ratatui`/`unicode-width`/`bitefoundry-theme` only behind `tui`. |
| `bitefoundry-docx` | `serde`, `tui` (default: none) | `bitefoundry-opc` + `quick-xml` by default. `serde` only behind `serde`; `ratatui`/`unicode-width`/`bitefoundry-theme` only behind `tui`. |
| `bitefoundry-pptx` | `default = []`, `serde`, `tui` | Only `bitefoundry-opc` and `quick-xml` by default. `serde` enables model serialization. `tui` adds `SlideDeckOutline` with `ratatui`, `unicode-width` and `bitefoundry-theme`. |

Each format crate must build with `default-features = false` without pulling `bitefoundry-runtime` updater/daemon, `bitefoundry-html` js/serve/graphics, or `bitefoundry-media` svg-graphics.

## Real Office Verification

`scripts/verify-office-reopen.ps1` takes one or more of `-XlsxPath`, `-DocxPath` and `-PptxPath`. It reopens each file read-only in Excel, Word or PowerPoint via COM and fails on open errors or mismatched Word expectations (counts, bookmarks, table dimensions or cell text). When `officecli` is on PATH, it also runs `officecli validate` and `officecli close` and checks the validation report. Use `-RequireOfficeCli` to require that check.

For PowerPoint, use `-PptxExpectSlides 2 -PptxExpectText @{1='Quarterly review'; 2='Outlook'} -PptxExpectNotes @{1='Review the figures'}` to check the count and literal substrings in slide text and speaker notes. Keys are 1-based slide positions. A mismatch fails the run. Hidden-window COM (`WithWindow=0`) checks opening and content. Check repair dialogs and the Microsoft 365 Modern Comments panel separately in the desktop UI.
