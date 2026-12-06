# Agent & Contributor Guidelines

Guidelines for humans and coding agents working in `BiteFoundry/bitefoundry-ooxml`.

## Local verification (run before committing)

```sh
cargo fmt --all -- --check
cargo check --workspace --locked --all-targets
cargo clippy --workspace --all-targets -- -D warnings
cargo nextest run --workspace --all-targets
cargo test --workspace --doc
```

## Repo hygiene rules

- **Toolchain**: pinned via `rust-toolchain.toml` (`1.99.1`). Do not bypass `cargo fmt` or add crate-wide `#![allow(...)]`.
- **Pure layering**: `bitefoundry-opc` MUST stay pure OPC packaging (zero TUI, HTTP, font, or formula-calc dependencies). Format crates (`bitefoundry-xlsx`, `bitefoundry-docx`, `bitefoundry-pptx`) keep optional engines (`calc`, `render`, `tui`) strictly feature-gated.
- **Lossless preservation**: untouched ZIP entries are copied via `raw_copy_file`; modified XML parts preserve unknown attributes, namespaces, `mc:AlternateContent`, `<extLst>`, and sibling nodes outside the edited span. Digitally signed packages (`_xmlsignatures/` or `digital-signature/origin`) refuse writes and leave originals unchanged.
- **Dependencies**: keep `Cargo.toml` lean; unused crates fail `cargo machete`, and advisories/licenses are checked by `cargo deny` (`deny.toml`).
- **Font licensing**: never bundle or commit commercial/proprietary font binaries. Default font catalogs use `OFL`/`Apache-2.0`/`MIT` free faces only with notices in `THIRD_PARTY_NOTICES.md`.
- **Workflows**: pin all GitHub Actions to full 40-character commit SHAs with version comments and minimal `permissions`.
- **Commits**: use Conventional Commits (`feat:`, `fix:`, `perf:`, `refactor:`, `docs:`, `ci:`, `chore:`).
