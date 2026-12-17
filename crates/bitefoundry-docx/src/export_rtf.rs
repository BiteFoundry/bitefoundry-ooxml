//! Export-only RTF 1.9.1 writer: body, tables, the first section's page setup and default
//! header and footer, footnotes and endnotes, with tracked changes as accepted. Pictures are left
//! out and a nested table is flattened into the cell that holds it.

use crate::markdown_io::{capped_row, paragraphs};
use crate::types::{
    BodyBlock, BorderSpec, CellBorders, DocxError, HeaderFooterSlot, InlineSegment, NoteKind,
    PageFieldKind, ParagraphAlign, ParagraphData, TableData, VMerge, VertAlign,
};
use crate::DocxDocument;
use std::path::Path;

/// RGB of the `ST_HighlightColor` names.
const HIGHLIGHTS: [(&str, &str); 16] = [
    ("yellow", "FFFF00"),
    ("green", "00FF00"),
    ("cyan", "00FFFF"),
    ("magenta", "FF00FF"),
    ("blue", "0000FF"),
    ("red", "FF0000"),
    ("darkBlue", "000080"),
    ("darkCyan", "008080"),
    ("darkGreen", "008000"),
    ("darkMagenta", "800080"),
    ("darkRed", "800000"),
    ("darkYellow", "808000"),
    ("darkGray", "808080"),
    ("lightGray", "C0C0C0"),
    ("black", "000000"),
    ("white", "FFFFFF"),
];

/// Appends `text` as RTF text: backslash and braces escaped, tab and line feed as control words,
/// and every non-ASCII character as signed UTF-16 units `\uN?` (the `?` is the one fallback
/// character `\uc1` announces).
fn escape(text: &str, out: &mut String) {
    let mut units = [0u16; 2];
    for ch in text.chars() {
        match ch {
            '\\' | '{' | '}' => out.extend(['\\', ch]),
            '\t' => out.push_str("\\tab "),
            '\n' => out.push_str("\\line "),
            c if c.is_ascii_control() => {}
            c if c.is_ascii() => out.push(c),
            c => {
                for unit in c.encode_utf16(&mut units) {
                    out.push_str(&format!("\\u{}?", *unit as i16));
                }
            }
        }
    }
}

struct Rtf<'a> {
    doc: &'a DocxDocument,
    /// font table; `\fN` is the index
    fonts: Vec<String>,
    /// colour table as `RRGGBB`; `\cfN` is the index plus one, 0 being the automatic colour
    colors: Vec<String>,
}

impl Rtf<'_> {
    fn font(&mut self, name: &str) -> usize {
        let known = self.fonts.iter().position(|f| f == name);
        known.unwrap_or_else(|| {
            self.fonts.push(name.to_string());
            self.fonts.len() - 1
        })
    }

    /// Colour table index of a 6-hex colour; `None` for `auto` and anything else.
    fn color(&mut self, hex: &str) -> Option<usize> {
        let hex = crate::reader::hex_color(hex)?;
        let known = self.colors.iter().position(|c| *c == hex);
        let at = known.unwrap_or_else(|| {
            self.colors.push(hex);
            self.colors.len() - 1
        });
        Some(at + 1)
    }

    /// `side` (`\brdrt`, `\clbrdrt`, ...) followed by the line of `spec`.
    fn border(&mut self, side: &str, spec: Option<&BorderSpec>, out: &mut String) {
        let Some(spec) = spec.filter(|s| !matches!(s.style.as_str(), "none" | "nil")) else {
            return;
        };
        let line = match spec.style.as_str() {
            "double" => "\\brdrdb",
            "dashed" => "\\brdrdash",
            "dotted" => "\\brdrdot",
            _ => "\\brdrs",
        };
        // eighths of a point to twips
        let width = spec.size_eighths_pt.unwrap_or(4).saturating_mul(5) / 2;
        out.push_str(&format!("{side}{line}\\brdrw{width}"));
        if let Some(c) = spec.color.as_deref().and_then(|c| self.color(c)) {
            out.push_str(&format!("\\brdrcf{c}"));
        }
    }

    fn blocks(&mut self, blocks: &[BodyBlock], out: &mut String) {
        for block in blocks {
            match block {
                BodyBlock::Paragraph(p) => {
                    self.paragraph(p, false, out);
                    out.push_str("\\par\n");
                }
                BodyBlock::Table(t) => self.table(t, out),
            }
        }
    }

    /// One paragraph without its closing `\par` / `\cell`.
    fn paragraph(&mut self, p: &ParagraphData, in_table: bool, out: &mut String) {
        out.push_str("\\pard\\plain");
        if in_table {
            out.push_str("\\intbl");
        }
        out.push_str(match p.align {
            ParagraphAlign::Left => "\\ql",
            ParagraphAlign::Center => "\\qc",
            ParagraphAlign::Right => "\\qr",
            ParagraphAlign::Justify => "\\qj",
        });
        let mut word = |name: &str, value: Option<i64>| {
            if let Some(v) = value {
                out.push_str(&format!("\\{name}{v}"));
            }
        };
        let spacing = p.spacing.as_ref();
        word("sb", spacing.and_then(|s| s.before_twips).map(i64::from));
        word("sa", spacing.and_then(|s| s.after_twips).map(i64::from));
        // a list paragraph without indentation of its own gets the usual hanging indent
        let level = p.list.as_ref().map(|m| i64::from(m.ilvl) + 1);
        let indent = p.indent.as_ref();
        let left = indent.and_then(|i| i.left_twips).map(i64::from);
        let hanging = indent.and_then(|i| i.hanging_twips).map(|h| -i64::from(h));
        let first = indent.and_then(|i| i.first_line_twips).map(i64::from);
        word("li", left.or(level.map(|l| 720 * l)));
        word("ri", indent.and_then(|i| i.right_twips).map(i64::from));
        word("fi", hanging.or(first).or(level.map(|_| -360)));
        if p.page_break_before {
            out.push_str("\\pagebb");
        }
        let flow = [
            (p.keep_next, "\\keepn"),
            (p.keep_lines, "\\keep"),
            (!p.widow_control, "\\nowidctlpar"),
        ];
        for (_, word) in flow.iter().filter(|f| f.0) {
            out.push_str(word);
        }
        if let Some(c) = p.shading.as_deref().and_then(|c| self.color(c)) {
            out.push_str(&format!("\\cbpat{c}"));
        }
        if let Some(b) = &p.borders {
            self.border("\\brdrt", b.top.as_ref(), out);
            self.border("\\brdrl", b.left.as_ref(), out);
            self.border("\\brdrb", b.bottom.as_ref(), out);
            self.border("\\brdrr", b.right.as_ref(), out);
        }
        out.push(' ');
        if let Some(m) = &p.list {
            escape(&m.marker, out);
            out.push_str("\\tab ");
        }
        self.inline(&p.segments, out);
    }

    fn inline(&mut self, segments: &[InlineSegment], out: &mut String) {
        let link = |seg: &InlineSegment| match seg {
            InlineSegment::Text { hyperlink, .. } => hyperlink.clone(),
            _ => None,
        };
        for group in segments.chunk_by(|a, b| link(a).is_some() && link(a) == link(b)) {
            let Some(url) = link(&group[0]) else {
                self.segment(&group[0], out);
                continue;
            };
            // a field instruction reads two backslashes as one and ends the target at a quote
            let quoted = |s: &str| s.replace('\\', "\\\\").replace('"', "%22");
            let target = match url.strip_prefix('#') {
                Some(anchor) => format!("\\l \"{}\"", quoted(anchor)),
                None => format!("\"{}\"", quoted(&url)),
            };
            out.push_str("{\\field{\\*\\fldinst HYPERLINK ");
            escape(&target, out);
            out.push_str("}{\\fldrslt ");
            for seg in group {
                self.segment(seg, out);
            }
            out.push_str("}}");
        }
    }

    fn segment(&mut self, seg: &InlineSegment, out: &mut String) {
        match seg {
            InlineSegment::Text {
                text,
                bold,
                italic,
                underline,
                strike,
                font,
                font_size_half_pt,
                color,
                highlight,
                vert_align,
                shading,
                caps,
                small_caps,
                double_strike,
                ..
            } => {
                out.push('{');
                if let Some(font) = font {
                    out.push_str(&format!("\\f{}", self.font(font)));
                }
                if let Some(size) = font_size_half_pt {
                    out.push_str(&format!("\\fs{size}"));
                }
                let flags = [
                    (*bold, "\\b"),
                    (*italic, "\\i"),
                    (*underline, "\\ul"),
                    (*strike, "\\strike"),
                    (*double_strike == Some(true), "\\striked1"),
                    (*vert_align == Some(VertAlign::Superscript), "\\super"),
                    (*vert_align == Some(VertAlign::Subscript), "\\sub"),
                    (*caps, "\\caps"),
                    (*small_caps, "\\scaps"),
                ];
                out.extend(flags.iter().filter(|f| f.0).map(|f| f.1));
                if let Some(c) = color.as_deref().and_then(|c| self.color(c)) {
                    out.push_str(&format!("\\cf{c}"));
                }
                let named = |name: &String| HIGHLIGHTS.iter().find(|h| h.0 == name).map(|h| h.1);
                let fill = shading.as_deref().or(highlight.as_ref().and_then(named));
                if let Some(c) = fill.and_then(|c| self.color(c)) {
                    out.push_str(&format!("\\chshdng0\\chcbpat{c}"));
                }
                out.push(' ');
                escape(text, out);
                out.push('}');
            }
            InlineSegment::Inserted { text, .. } => escape(text, out),
            InlineSegment::Deleted { .. } | InlineSegment::Image { .. } => {}
            InlineSegment::Tab => out.push_str("\\tab "),
            InlineSegment::LineBreak => out.push_str("\\line "),
            InlineSegment::PageBreak => out.push_str("\\page "),
            InlineSegment::PageField { field } => out.push_str(match field {
                PageFieldKind::Page => "\\chpgn ",
                PageFieldKind::NumPages => "{\\field{\\*\\fldinst NUMPAGES}{\\fldrslt 1}}",
                PageFieldKind::SectionPages => "{\\field{\\*\\fldinst SECTIONPAGES}{\\fldrslt 1}}",
            }),
            InlineSegment::NoteRef { note_kind, id, .. } => {
                let mut notes = self.doc.notes().iter();
                let note = notes.find(|n| n.kind == *note_kind && n.id == *id);
                let kind = match note_kind {
                    NoteKind::Footnote => "",
                    NoteKind::Endnote => "\\ftnalt",
                };
                out.push_str(&format!(
                    "{{\\super\\chftn}}{{\\footnote{kind}\\pard\\plain\\fs20 {{\\super\\chftn}} "
                ));
                let paras = note.map(|n| paragraphs(&n.blocks)).unwrap_or_default();
                for (i, p) in paras.into_iter().enumerate() {
                    if i > 0 {
                        out.push_str("\\par ");
                    }
                    self.inline(&p.segments, out);
                }
                out.push('}');
            }
        }
    }

    fn table(&mut self, t: &TableData, out: &mut String) {
        // deleted rows are gone once the revisions are accepted; each row is cut at
        // `MAX_TABLE_COLS` columns, the same cells in its \cellx and its \cell lists
        let live = t.rows.iter().filter(|r| !r.deleted);
        let rows: Vec<_> = live.map(|r| (r, capped_row(r))).collect();
        let width = |(_, (before, cells)): &(_, (usize, Vec<(_, usize)>))| {
            before + cells.iter().map(|c| c.1).sum::<usize>()
        };
        let Some(cols) = rows.iter().map(width).max() else {
            return;
        };
        let cols = cols.max(1);
        let page = &self.doc.sections()[0];
        let margins = page
            .margins
            .left_twips
            .saturating_add(page.margins.right_twips);
        let text_width = page.width_twips.saturating_sub(margins);
        let grid = match t.grid_cols_dxa.len() >= cols && t.grid_cols_dxa.iter().all(|w| *w > 0) {
            true => t.grid_cols_dxa[..cols].to_vec(),
            false => vec![(text_width / cols as u32).max(1); cols],
        };
        let across = |from: usize, n: usize| {
            let widths = grid.iter().skip(from).take(n);
            widths.fold(0u32, |sum, w| sum.saturating_add(*w))
        };
        for (row, (before, cells)) in &rows {
            out.push_str("\\trowd\\trgaph108");
            if row.tbl_header {
                out.push_str("\\trhdr");
            }
            if row.cant_split {
                out.push_str("\\trkeep");
            }
            let mut col = *before;
            let mut right = across(0, col);
            for &(cell, span) in cells {
                right = right.saturating_add(across(col, span));
                col += span;
                match cell.v_merge {
                    Some(VMerge::Restart) => out.push_str("\\clvmgf"),
                    Some(VMerge::Continue) => out.push_str("\\clvmrg"),
                    None => {}
                }
                let style = cell.resolved_style.as_deref();
                // each side on its own: the cell's border, else its style's, else the table's,
                // whose inside lines run between the cells
                let layers = [
                    cell.borders.as_ref(),
                    style.and_then(|s| s.borders.as_ref()),
                ];
                type Side = fn(&CellBorders) -> Option<&BorderSpec>;
                let sides: [(&str, Side, Side); 4] = [
                    ("\\clbrdrt", |b| b.top.as_ref(), |b| b.inside_h.as_ref()),
                    ("\\clbrdrl", |b| b.left.as_ref(), |b| b.inside_v.as_ref()),
                    ("\\clbrdrb", |b| b.bottom.as_ref(), |b| b.inside_h.as_ref()),
                    ("\\clbrdrr", |b| b.right.as_ref(), |b| b.inside_v.as_ref()),
                ];
                for (tag, side, inside) in sides {
                    let own = layers.iter().flatten().find_map(|b| side(b));
                    let table = t.borders.as_ref().and_then(|b| side(b).or(inside(b)));
                    self.border(tag, own.or(table), out);
                }
                let fill = cell.shading.as_deref();
                let fill = fill.or(style.and_then(|s| s.shading.as_deref()));
                if let Some(c) = fill.and_then(|c| self.color(c)) {
                    out.push_str(&format!("\\clcbpat{c}"));
                }
                out.push_str(&format!("\\cellx{right}"));
            }
            out.push('\n');
            for (cell, _) in cells {
                let paras = paragraphs(&cell.blocks);
                if paras.is_empty() {
                    out.push_str("\\pard\\plain\\intbl ");
                }
                for (i, p) in paras.into_iter().enumerate() {
                    if i > 0 {
                        out.push_str("\\par ");
                    }
                    self.paragraph(p, true, out);
                }
                out.push_str("\\cell\n");
            }
            out.push_str("\\row\n");
        }
    }
}

pub(crate) fn to_rtf(doc: &DocxDocument) -> String {
    let mut rtf = Rtf {
        doc,
        fonts: vec!["Malgun Gothic".to_string()],
        colors: Vec::new(),
    };
    let page = &doc.sections()[0];
    let mut body = String::new();
    for (refs, word) in [(&page.header_refs, "header"), (&page.footer_refs, "footer")] {
        if let Some(part) = refs.iter().find(|r| r.slot == HeaderFooterSlot::Default) {
            body.push_str(&format!("{{\\{word}"));
            rtf.blocks(&part.blocks, &mut body);
            body.push_str("}\n");
        }
    }
    rtf.blocks(doc.blocks(), &mut body);

    let mut out = String::from("{\\rtf1\\ansi\\ansicpg949\\deff0\\nouicompat\\uc1\n{\\fonttbl");
    for (i, font) in rtf.fonts.iter().enumerate() {
        // the default font and fonts with a Korean name carry the Hangul character set
        let charset = if i == 0 || !font.is_ascii() { 129 } else { 0 };
        out.push_str(&format!("{{\\f{i}\\fnil\\fcharset{charset} "));
        escape(&font.replace(';', " "), &mut out);
        out.push_str(";}");
    }
    out.push_str("}\n{\\colortbl ;");
    for color in &rtf.colors {
        let n = u32::from_str_radix(color, 16).unwrap_or(0);
        let (r, g, b) = (n >> 16, (n >> 8) & 0xFF, n & 0xFF);
        out.push_str(&format!("\\red{r}\\green{g}\\blue{b};"));
    }
    let m = &page.margins;
    out.push_str(&format!(
        "}}\n\\paperw{}\\paperh{}\\margl{}\\margr{}\\margt{}\\margb{}\\headery{}\\footery{}",
        page.width_twips,
        page.height_twips,
        m.left_twips,
        m.right_twips,
        m.top_twips,
        m.bottom_twips,
        m.header_twips,
        m.footer_twips
    ));
    if page.landscape {
        out.push_str("\\landscape");
    }
    out.push('\n');
    out.push_str(&body);
    out.push_str("}\n");
    out
}

/// Writes [`to_rtf`] to `dst` through a sibling temp file, so `dst` is replaced only by a complete
/// file. Refuses the file the document was opened from.
pub(crate) fn export_rtf_save(doc: &DocxDocument, dst: &Path) -> Result<(), DocxError> {
    let source = doc.source_path.as_deref();
    if source.is_some_and(|src| crate::fill::same_file(src, dst)) {
        return Err(DocxError::SameSourceAndOutput(dst.to_path_buf()));
    }
    Ok(bitefoundry_opc::write_sibling_temp_atomic(
        dst,
        to_rtf(doc).as_bytes(),
    )?)
}
