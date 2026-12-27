# bitefoundry-ooxml

Shared pure-Rust ISO/IEC 29500 (OOXML) crates powering BiteFoundry's standalone terminal apps (`xlsx`, `docx`, `pptx`) and BiteFoundry fleet attachment/cloud integrations.

## Crates

| Crate | Purpose | Default Footprint |
|---|---|---|
| `bitefoundry-opc` | Lossless OPC ZIP packaging (`raw_copy_file`, `OpcPackage::create`), BOM/paired-tag `.rels` & `[Content_Types].xml` helpers, streaming decompression budget, traversal/XXE/signature guards (with opt-in signature-graph stripping), ordinary-path atomic replace. | Pure Rust (`zip` + `quick-xml`, zero TUI/HTTP/font/image/calc deps) |
| `bitefoundry-xlsx` | Lossless `.xlsx`/`.xlsm` reader, Excel date/number formatting, surgical cell editing (SST-safe), optional `ironcalc` recalculation (`calc`), optional `ratatui` virtualized `SpreadsheetGrid` (`tui`). | Pure Rust by default (`bitefoundry-opc` + `quick-xml`; `calc`/`serde`/`tui` opt-in) |
| `bitefoundry-docx` | Read and edit `.docx`/`.docm` files or create a blank document. Review body revisions, manage threaded comments, edit tables, images, headers, footers, notes, watermarks, content controls, equations and text boxes. Replace or format text across runs, and address paragraphs by `w14:paraId`. Inspect fields and charts, insert or update a TOC, fill templates, run mail merge and sanitize documents. | Pure Rust by default (`bitefoundry-opc` + `quick-xml` + `regex`). Optional `serde` and `ratatui` `DocViewer` (`tui`). |

See [CATALOG.md](CATALOG.md) for API details and upcoming format crates (`bitefoundry-pptx`).

## License

MIT — see [LICENSE](LICENSE).
