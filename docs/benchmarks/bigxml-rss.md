# `bigxml.docx` RSS Benchmark (`bitefoundry-ooxml` `v0.20.1` vs `v0.20.2`)

Reproduces the `DocViewer` memory and search scaling fix (`4e93ab4`, released in `v0.20.2`): windowed viewport rows + run-compressed `MatchRun` spans + `partition_point` lookup instead of retaining all document lines/styled cells and cloning paragraph paths per match.

## Environment

- **Date**: `2026-12-21`
- **CPU / RAM**: `AMD Ryzen 9 9950X`, `61.4 GiB RAM`
- **OS**: `Windows-11-10.0.26300-SP0`
- **Toolchain**: `rustc 1.99.1 (58cf8f9c3 2026-10-13)`, `cargo build --release --locked --bin preview` (`RUSTC_WRAPPER=""`)
- **Terminal**: Windows ConPTY `130×38`
- **Fixture**: Synthetic `bigxml.docx` (`118.8 KiB` DEFLATE zip, `49.26 MiB` `word/document.xml`, 50,000 paragraphs × 1,000 `'A'` characters = 50,000,000 matches for `'A'`)
- **Script**: [`scripts/bench-bigxml-rss.py`](../../scripts/bench-bigxml-rss.py)

## Comparison Pairs

- **Before (`v0.20.1`)**: `BiteFoundry/preview@614c4ed` pinning `bitefoundry-ooxml v0.20.1` (`9b0f459c`) and `bitefoundry-kit v0.15.4`
- **After (`v0.20.2`)**: `BiteFoundry/preview@f0cebc6` (`v0.3.0`) pinning `bitefoundry-ooxml v0.20.2` (`a81d2a56`) and `bitefoundry-kit v0.15.5`

Note: `preview@614c4ed` predates Office text extraction (`preview text` fails with `office files have no extractable text`), so `parse_only_peak_mib` is recorded only on `preview@f0cebc6`.

## Results (MiB)

| Metric | `v0.20.1` (`preview@614c4ed`) | `v0.20.2` (`preview@f0cebc6`) | Delta |
| :--- | :---: | :---: | :---: |
| Parse-only CLI peak RSS | n/a (unsupported) | `237.3 MiB` (`0.59 s`) | — |
| Initial TUI render time | `4.11 s` | `1.50 s` | `-63.5%` |
| Initial TUI Working Set | `1,194.5 MiB` | `192.5 MiB` | `-83.9%` |
| Initial TUI Peak RSS | `4,248.3 MiB` (`~4.45 GB`) | `238.1 MiB` (`~250 MB`) | `-94.4%` |
| Search `'A'` (50M matches) | timed out at `120.02 s` (`found=false`) | `2.61 s` (`found=true`) | completed within timeout |
| Post-search Working Set | `5,092.3 MiB` | `229.2 MiB` | `-95.5%` |
| Post-search Peak RSS | `7,354.7 MiB` (`~7.71 GB`) | `238.1 MiB` (`~250 MB`) | `-96.8%` |
| Post-search Private Bytes | `6,249.3 MiB` | `247.1 MiB` | `-96.0%` |

On `v0.20.2`, opening and searching 50,000,000 matches in the TUI peaked at **`238.1 MiB`**, only **`0.8 MiB`** above the `237.3 MiB` parse-only CLI peak.

## Raw JSON Outputs

### `preview@614c4ed` (`bitefoundry-ooxml v0.20.1`)

```json
{
  "label": "preview@614c4ed_ooxml-v0.20.1",
  "platform": "Windows-11-10.0.26300-SP0",
  "binary_bytes": 13509120,
  "cols": 130,
  "rows": 38,
  "fixture_zip_kib": 118.8,
  "fixture_xml_mib": 49.26,
  "parse_only_peak_mib": null,
  "parse_only_elapsed_s": null,
  "parse_only_note": "Error: office files have no extractable text",
  "tui_rendered": true,
  "tui_render_elapsed_s": 4.11,
  "tui_init_ws_mib": 1194.5,
  "tui_init_peak_mib": 4248.3,
  "tui_init_private_mib": 1617.6,
  "search_found_50m": false,
  "search_elapsed_s": 120.02,
  "tui_after_search_ws_mib": 5092.3,
  "tui_after_search_peak_mib": 7354.7,
  "tui_after_search_private_mib": 6249.3
}
```

### `preview@f0cebc6` (`bitefoundry-ooxml v0.20.2`)

```json
{
  "label": "preview-v0.3.0_ooxml-v0.20.2",
  "platform": "Windows-11-10.0.26300-SP0",
  "binary_bytes": 13603328,
  "cols": 130,
  "rows": 38,
  "fixture_zip_kib": 118.8,
  "fixture_xml_mib": 49.26,
  "parse_only_peak_mib": 237.3,
  "parse_only_elapsed_s": 0.59,
  "tui_rendered": true,
  "tui_render_elapsed_s": 1.5,
  "tui_init_ws_mib": 192.5,
  "tui_init_peak_mib": 238.1,
  "tui_init_private_mib": 196.8,
  "search_found_50m": true,
  "search_elapsed_s": 2.61,
  "tui_after_search_ws_mib": 229.2,
  "tui_after_search_peak_mib": 238.1,
  "tui_after_search_private_mib": 247.1
}
```

## Reproduce

```sh
# 1. Unit regression test (250x6 viewport, 50k paragraphs, 50M matches, 200k MatchRun spans)
cargo test --release --locked -p bitefoundry-docx --features tui --lib fifty_million_matches_share_lines_and_paths_in_a_window

# 2. End-to-end ConPTY RSS measurement (Windows)
# Use --search-timeout 120 to reproduce the v0.20.1 timeout window.
python scripts/bench-bigxml-rss.py --bin /path/to/preview.exe --label preview-v0.3.0_ooxml-v0.20.2 --render-timeout 30 --search-timeout 120
```
