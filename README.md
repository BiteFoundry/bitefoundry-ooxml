# bitefoundry-ooxml

Shared pure-Rust ISO/IEC 29500 (OOXML) crates powering BiteFoundry's standalone terminal apps (`xlsx`, `docx`, `pptx`) and BiteFoundry fleet attachment/cloud integrations.

## Crates

| Crate | Purpose | Default Footprint |
|---|---|---|
| `bitefoundry-opc` | Lossless OPC ZIP packaging (`raw_copy_file`), `.rels` & `[Content_Types].xml` helpers, streaming decompression budget, traversal/XXE/signature guards, ordinary-path atomic replace. | Pure Rust (`zip` + `quick-xml`, zero TUI/HTTP/font/calc deps) |
| `bitefoundry-xlsx` | Lossless `.xlsx`/`.xlsm` reader, Excel date/number formatting, surgical cell editing (SST-safe), optional `ironcalc` recalculation (`calc`), optional `ratatui` virtualized `SpreadsheetGrid` (`tui`). | Pure Rust by default (`bitefoundry-opc` + `quick-xml`; `calc`/`serde`/`tui` opt-in) |
| `bitefoundry-docx` | Lossless `.docx`/`.docm` reader, heading outline & semantic addressing, tracked changes & anchored comments, boundary-safe split-run placeholder `fill`, optional `ratatui` `DocViewer` (`tui`). | Pure Rust by default (`bitefoundry-opc` + `quick-xml`; `serde`/`tui` opt-in) |

See [CATALOG.md](CATALOG.md) for API details and upcoming format crates (`bitefoundry-pptx`).

## License

MIT — see [LICENSE](LICENSE).
