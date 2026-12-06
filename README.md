# bitefoundry-ooxml

Shared pure-Rust ISO/IEC 29500 (OOXML) crates powering BiteFoundry's standalone terminal apps (`xlsx`, `docx`, `pptx`) and BiteFoundry fleet attachment/cloud integrations.

## Crates

| Crate | Purpose | Default Footprint |
|---|---|---|
| `bitefoundry-opc` | Lossless OPC ZIP packaging (`raw_copy_file`), `.rels` & `[Content_Types].xml` helpers, streaming decompression budget, traversal/XXE/signature guards, ordinary-path atomic replace. | Pure Rust (`zip` + `quick-xml`, zero TUI/HTTP/font/calc deps) |

See [CATALOG.md](CATALOG.md) for API details and upcoming format crates (`bitefoundry-xlsx`, `bitefoundry-docx`, `bitefoundry-pptx`).

## License

MIT — see [LICENSE](LICENSE).
