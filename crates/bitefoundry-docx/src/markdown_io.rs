//! Clean GFM export of a document body, and a builder from a structured Markdown tree
//! ([`MarkdownDoc`]) to a new `.docx`. Parsing Markdown text into that tree is the caller's job,
//! so this crate needs no Markdown parser.

use crate::reader::{load_document, W14_NS};
use crate::types::{
    BodyBlock, ChartSummary, DocxError, HeaderFooterKind, InlineSegment, NoteKind, ParagraphAlign,
    ParagraphData, SdtKind, TableCellData, TableData, TableRowData, VertAlign,
};
use crate::{DocxDocument, MAX_TABLE_COLS};
use bitefoundry_opc::{OpcPackage, PackagePatch};
use quick_xml::escape::escape as xml;
use std::path::Path;

/// Which side of each tracked change [`DocxDocument::to_clean_markdown`] shows.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Hash)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum MarkdownRevisionView {
    /// Insertions as plain text, deletions left out.
    #[default]
    Accepted,
    /// Deletions as plain text, insertions left out.
    Original,
    /// Insertions as `{++text++}`, deletions as `~~text~~`.
    Marked,
}

/// Options of [`DocxDocument::to_clean_markdown`].
#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(default))]
pub struct CleanMarkdownOptions {
    pub revisions: MarkdownRevisionView,
    /// The text of each text box, after the paragraph that holds it.
    pub textboxes: bool,
    /// Each chart as a table of the data it caches, after the paragraph that holds it.
    pub charts: bool,
    /// The text of each distinct header part before the body and of each distinct footer part
    /// after it.
    pub headers_footers: bool,
}

/// How [`DocxDocument::from_markdown_doc_bytes_with_options`] builds the document.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct MarkdownBuildOptions {
    /// Leaves out the empty paragraph written after a table that ends the body. An empty body,
    /// tables that follow each other and footnotes keep theirs.
    pub omit_trailing_empty_para_after_table: bool,
}

/// A Markdown document as a tree, the input of [`DocxDocument::from_markdown_doc`].
#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct MarkdownDoc {
    pub blocks: Vec<MdBlock>,
    /// Footnote definitions; one becomes a Word footnote where an [`MdInline::FootnoteRef`]
    /// of the body first names its label.
    #[cfg_attr(feature = "serde", serde(default))]
    pub footnotes: Vec<MdFootnote>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct MdFootnote {
    pub label: String,
    pub blocks: Vec<MdBlock>,
}

#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct MdListItem {
    /// A task list item: `Some(true)` is checked (`[x]`), `Some(false)` is not (`[ ]`).
    #[cfg_attr(feature = "serde", serde(default))]
    pub checked: Option<bool>,
    pub blocks: Vec<MdBlock>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum MdBlock {
    /// `level` 1..=6 (clamped).
    Heading {
        level: u8,
        inlines: Vec<MdInline>,
    },
    Paragraph(Vec<MdInline>),
    BlockQuote(Vec<MdBlock>),
    CodeBlock {
        lang: Option<String>,
        text: String,
    },
    /// `start` is the number of the first item of an ordered list.
    List {
        ordered: bool,
        start: u64,
        items: Vec<MdListItem>,
    },
    /// `aligns` is per column; a missing entry is left-aligned.
    Table {
        headers: Vec<Vec<MdInline>>,
        aligns: Vec<ParagraphAlign>,
        rows: Vec<Vec<Vec<MdInline>>>,
    },
    ThematicBreak,
}

#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum MdInline {
    Text(String),
    Code(String),
    Bold(Vec<MdInline>),
    Italic(Vec<MdInline>),
    Strike(Vec<MdInline>),
    Superscript(Vec<MdInline>),
    Subscript(Vec<MdInline>),
    /// LaTeX written as a Word equation; `display` sets it on a line of its own.
    Math {
        latex: String,
        #[cfg_attr(feature = "serde", serde(default))]
        display: bool,
    },
    /// A picture whose format `ext` names (`png`, `jpg`, `jpeg`, `gif`, `bmp`, `webp`), shown
    /// at its natural size, at most the text width.
    Image {
        alt: String,
        data: Vec<u8>,
        ext: String,
    },
    /// `url` starting with `#` links to a bookmark of the document. A URL with a scheme other
    /// than `http`, `https` or `mailto` (or with a control character) leaves the text unlinked.
    Link {
        url: String,
        children: Vec<MdInline>,
    },
    SoftBreak,
    HardBreak,
    /// The label of an [`MdFootnote`]; one that names no footnote stays as `[^label]` text.
    FootnoteRef(String),
}

// ---- .docx -> GFM ----

/// Hard line break and page break inside the text of a body paragraph, until its lines are laid
/// out; neither character can occur in XML 1.0 text.
const BREAK: char = '\u{b}';
const PAGE: char = '\u{c}';

#[derive(Clone, Copy, PartialEq)]
enum Place {
    Body,
    /// a pipe-table cell: `|` escaped, breaks as `<br>`
    Cell,
    /// a heading or a footnote definition: one line
    Flat,
}

#[derive(PartialEq)]
enum Kind {
    /// the first item of a list that follows a list of the other kind
    NewList,
    List,
    Quote,
    Code,
    Other,
}

struct Export<'a> {
    doc: &'a DocxDocument,
    view: MarkdownRevisionView,
    opts: &'a CleanMarkdownOptions,
    /// notes in the order the text first refers to them
    notes: Vec<(NoteKind, i32)>,
    /// writing the body, whose paragraph paths equations, text boxes and charts name
    body: bool,
}

/// Whether `url` may become a link: no control characters, and a scheme (a `:` before the first
/// `/`, `?` or `#`) only when it is `http`, `https` or `mailto`.
pub(crate) fn is_safe_url(url: &str) -> bool {
    if url.chars().any(char::is_control) {
        return false;
    }
    let head = url.split(['/', '?', '#']).next().unwrap_or_default();
    match head.split_once(':') {
        None => true,
        Some((scheme, _)) => ["http", "https", "mailto"]
            .iter()
            .any(|s| scheme.eq_ignore_ascii_case(s)),
    }
}

pub(crate) fn to_clean_markdown(doc: &DocxDocument, opts: &CleanMarkdownOptions) -> String {
    let (view, notes) = (opts.revisions, Vec::new());
    let mut export = Export {
        doc,
        view,
        opts,
        notes,
        body: true,
    };
    let body = export.blocks(doc.blocks());
    let (mut headers, mut footers) = (Vec::new(), Vec::new());
    if opts.headers_footers {
        export.body = false;
        let mut seen = Vec::new();
        let refs = doc.sections().iter();
        for hf in refs.flat_map(|s| s.header_refs.iter().chain(&s.footer_refs)) {
            if seen.contains(&&hf.part_path) {
                continue;
            }
            seen.push(&hf.part_path);
            let text = export.blocks(&hf.blocks);
            match hf.kind {
                HeaderFooterKind::Header => headers.push(text),
                HeaderFooterKind::Footer => footers.push(text),
            }
        }
    }
    let all = headers.into_iter().chain([body]).chain(footers);
    let mut out = all
        .filter(|t| !t.is_empty())
        .collect::<Vec<_>>()
        .join("\n\n");
    let mut defs = Vec::new();
    for (kind, id) in export.notes.clone() {
        let found = doc.notes().iter().find(|n| n.kind == kind && n.id == id);
        let Some(note) = found else { continue };
        let mut paras = Vec::new();
        for p in paragraphs(&note.blocks) {
            let text = export.inline(&p.segments, Place::Flat, false);
            if !text.trim().is_empty() {
                paras.push(text.trim().to_string());
            }
        }
        let label = note_label(kind, &note.display_mark);
        defs.push(format!("[^{label}]: {}", paras.join("\n\n    ")));
    }
    if !defs.is_empty() {
        if !out.is_empty() {
            out.push_str("\n\n");
        }
        out.push_str(&defs.join("\n"));
    }
    if !out.is_empty() {
        out.push('\n');
    }
    out
}

/// Every paragraph of `blocks` in document order, those of (nested) table cells included.
pub(crate) fn paragraphs(blocks: &[BodyBlock]) -> Vec<&ParagraphData> {
    paragraphs_where(blocks, &|r| !r.deleted)
}

/// [`paragraphs`], from the table rows `keep` picks.
fn paragraphs_where<'b>(
    blocks: &'b [BodyBlock],
    keep: &dyn Fn(&TableRowData) -> bool,
) -> Vec<&'b ParagraphData> {
    let mut out = Vec::new();
    for block in blocks {
        match block {
            BodyBlock::Paragraph(p) => out.push(p),
            BodyBlock::Table(t) => {
                for cell in t.rows.iter().filter(|r| keep(r)).flat_map(|r| &r.cells) {
                    out.extend(paragraphs_where(&cell.blocks, keep));
                }
            }
        }
    }
    out
}

/// A chart as a pipe table: its title (else its type) over the categories, a column per
/// series.
fn chart_table(chart: &ChartSummary) -> String {
    let title = chart.title.as_deref().unwrap_or(&chart.chart_type);
    let mut head = vec![escape(title, Place::Cell)];
    for (i, s) in chart.series.iter().enumerate() {
        let name = s
            .name
            .clone()
            .unwrap_or_else(|| format!("Series {}", i + 1));
        head.push(escape(&name, Place::Cell));
    }
    let values = chart.series.iter().map(|s| s.values.len());
    let points = values.chain([chart.categories.len()]).max().unwrap_or(0);
    let line = |cells: &[String]| format!("| {} |", cells.join(" | "));
    let mut out = vec![line(&head), line(&vec!["---".to_string(); head.len()])];
    for i in 0..points {
        let category = chart.categories.get(i).map_or("", String::as_str);
        let mut row = vec![escape(category, Place::Cell)];
        for s in &chart.series {
            row.push(escape(
                s.values.get(i).map_or("", String::as_str),
                Place::Cell,
            ));
        }
        out.push(line(&row));
    }
    out.join("\n")
}

/// The `w:gridBefore` columns of `row` and its cells, each with the grid columns it spans, cut
/// off where the row reaches [`MAX_TABLE_COLS`] columns.
pub(crate) fn capped_row(row: &TableRowData) -> (usize, Vec<(&TableCellData, usize)>) {
    let mut rem = MAX_TABLE_COLS;
    let before = usize::from(row.grid_before).min(rem);
    rem -= before;
    let mut cells = Vec::new();
    for c in &row.cells {
        if rem == 0 {
            break;
        }
        let span = usize::from(c.grid_span.max(1)).min(rem);
        rem -= span;
        cells.push((c, span));
    }
    (before, cells)
}

fn note_label(kind: NoteKind, mark: &str) -> String {
    match kind {
        NoteKind::Footnote => mark.to_string(),
        NoteKind::Endnote => format!("en{mark}"),
    }
}

impl Export<'_> {
    fn blocks(&mut self, blocks: &[BodyBlock]) -> String {
        let (mut items, mut widths) = (Vec::new(), Vec::new());
        for block in blocks {
            match block {
                BodyBlock::Paragraph(p) => self.paragraph(p, &mut items, &mut widths),
                BodyBlock::Table(t) => {
                    widths.clear();
                    items.extend(self.table(t).map(|t| (Kind::Other, t)));
                }
            }
        }
        let (mut out, mut prev) = (String::new(), None);
        for (kind, text) in items {
            match prev {
                None => {}
                Some(Kind::List | Kind::NewList) if kind == Kind::List => out.push('\n'),
                Some(Kind::Quote) if kind == Kind::Quote => out.push_str("\n>\n"),
                Some(_) => out.push_str("\n\n"),
            }
            if kind == Kind::Code {
                let fence = "`".repeat((longest_run(&text, '`') + 1).max(3));
                out.push_str(&format!("{fence}\n{text}\n{fence}"));
            } else {
                out.push_str(&text);
            }
            prev = Some(kind);
        }
        out
    }

    /// Whether the paragraph style of `p` has one of `names` as its id or its name (compared in
    /// lowercase without spaces).
    fn styled(&self, p: &ParagraphData, names: &[&str]) -> bool {
        let Some(id) = p.style.as_deref() else {
            return false;
        };
        let style = self.doc.styles().iter().find(|s| s.id == id);
        let name = style.map(|s| s.name.as_str());
        let mut both = [Some(id), name].into_iter().flatten();
        both.any(|s| names.contains(&s.to_ascii_lowercase().replace(' ', "").as_str()))
    }

    fn task(&mut self, p: &ParagraphData) -> Option<String> {
        let i = *self.doc.leading_checkboxes.get(&p.path)?;
        let control = &self.doc.sdts()[i];
        let SdtKind::Checkbox { checked, .. } = control.kind else {
            return None;
        };
        // Drop the displayed glyph before adjacent runs of the same style are merged.
        let rest = match p.segments.as_slice() {
            [InlineSegment::Text { text, .. }, rest @ ..]
                if *text == control.text && text.chars().count() == 1 =>
            {
                rest
            }
            all => all,
        };
        let marker = if checked { "[x]" } else { "[ ]" };
        let text = self.inline(rest, Place::Body, false);
        Some(format!(
            "{marker} {}",
            text.strip_prefix(' ').unwrap_or(&text)
        ))
    }

    /// Appends the Markdown blocks of one paragraph. `widths` holds the marker width of each
    /// open list level, which is how far the levels below it are indented.
    fn paragraph(
        &mut self,
        p: &ParagraphData,
        items: &mut Vec<(Kind, String)>,
        widths: &mut Vec<usize>,
    ) {
        if p.page_break_before {
            items.push((Kind::Other, "---".to_string()));
        }
        if p.list.is_none() {
            widths.clear();
        }
        if self.styled(p, &["codeblock", "sourcecode"]) {
            let mut text = String::new();
            let view = self.view;
            for seg in &p.segments {
                match (seg, view) {
                    (InlineSegment::Text { text: t, .. }, _) => text.push_str(t),
                    // a code block shows marks as CriticMarkup: GFM syntax does not apply there
                    (InlineSegment::Inserted { text: t, .. }, MarkdownRevisionView::Marked) => {
                        text.push_str(&format!("{{++{t}++}}"))
                    }
                    (InlineSegment::Deleted { text: t, .. }, MarkdownRevisionView::Marked) => {
                        text.push_str(&format!("{{--{t}--}}"))
                    }
                    (InlineSegment::Inserted { text: t, .. }, MarkdownRevisionView::Accepted)
                    | (InlineSegment::Deleted { text: t, .. }, MarkdownRevisionView::Original) => {
                        text.push_str(t)
                    }
                    (InlineSegment::LineBreak, _) => text.push('\n'),
                    (InlineSegment::Tab, _) => text.push('\t'),
                    _ => {}
                }
            }
            match items.last_mut() {
                // a code block written as one paragraph per line
                Some((Kind::Code, prev)) => *prev = format!("{prev}\n{text}"),
                _ => items.push((Kind::Code, text)),
            }
            return;
        }
        let heading = p.heading_level;
        let place = if heading.is_some() {
            Place::Flat
        } else {
            Place::Body
        };
        let task = if self.body && p.list.is_some() && heading.is_none() {
            self.task(p)
        } else {
            None
        };
        let body = task.unwrap_or_else(|| self.inline(&p.segments, place, heading.is_some()));
        let quote = self.styled(p, &["quote", "intensequote"]);
        let mut any = false;
        for (i, part) in body.split(PAGE).enumerate() {
            if i > 0 {
                items.push((Kind::Other, "---".to_string()));
                any = true;
            }
            let part = part.trim();
            if part.is_empty() {
                continue;
            }
            any = true;
            let part = escape_start(part);
            let item = if let Some(level) = heading {
                let marks = "#".repeat(usize::from(level.clamp(1, 6)));
                (Kind::Other, format!("{marks} {part}"))
            } else if let Some(m) = &p.list {
                widths.resize(usize::from(m.ilvl), 2);
                let indent = " ".repeat(widths.iter().sum());
                let marker = match m.ordered {
                    true => format!("{}.", ordinal(&m.marker)),
                    false => "-".to_string(),
                };
                widths.push(marker.len() + 1);
                let next = format!("\\\n{indent}{}", " ".repeat(marker.len() + 1));
                let text = part.replace(BREAK, &next);
                // a bullet list right after a numbered one (or the reverse) is a list of its own
                let open = items.iter().rev().take_while(|i| i.0 == Kind::List);
                let top = open.map(|i| &i.1).find(|text| !text.starts_with(' '));
                let other = top.is_some_and(|text| text.starts_with('-') == m.ordered);
                let kind = match other && m.ilvl == 0 {
                    true => Kind::NewList,
                    false => Kind::List,
                };
                (kind, format!("{indent}{marker} {text}"))
            } else if quote {
                (Kind::Quote, format!("> {}", part.replace(BREAK, "\\\n> ")))
            } else {
                (Kind::Other, part.replace(BREAK, "\\\n"))
            };
            items.push(item);
        }
        // an empty paragraph with a line under it is how a thematic break is drawn
        let ruled = p.borders.as_ref().is_some_and(|b| b.bottom.is_some());
        if !any && ruled && p.list.is_none() {
            items.push((Kind::Other, "---".to_string()));
        }
        if !self.body {
            return;
        }
        let doc = self.doc;
        for eq in doc.equations().iter().filter(|e| e.para_path == p.path) {
            let math = match eq.display {
                true => format!("$$\n{}\n$$", eq.latex),
                false => format!("${}$", eq.latex),
            };
            items.push((Kind::Other, math));
        }
        if self.opts.textboxes {
            for tb in doc.textboxes().iter().filter(|t| t.anchor_path == p.path) {
                for text in tb.paragraphs.iter().map(|t| t.trim()) {
                    if !text.is_empty() {
                        items.push((Kind::Other, escape_start(&escape(text, Place::Body))));
                    }
                }
            }
        }
        if self.opts.charts {
            for chart in doc.charts().iter().filter(|c| c.para_path == p.path) {
                items.push((Kind::Other, chart_table(chart)));
            }
        }
    }

    /// A GFM pipe table: the first row is the header, merged cells leave empty cells, and a
    /// nested table is flattened to the paragraphs of its cells.
    fn table(&mut self, t: &TableData) -> Option<String> {
        // a deleted row shows only where deletions do
        let view = self.view;
        let shows = |r: &TableRowData| !r.deleted || view != MarkdownRevisionView::Accepted;
        let (doc, body) = (self.doc, self.body);
        let mut rows = Vec::new();
        for row in t.rows.iter().filter(|r| shows(r)) {
            let (before, capped) = capped_row(row);
            let mut cells = vec![String::new(); before];
            for (cell, span) in capped {
                let mut parts = Vec::new();
                for p in paragraphs_where(&cell.blocks, &shows) {
                    let mut text = self.inline(&p.segments, Place::Cell, row.tbl_header);
                    let equations = doc.equations().iter();
                    for eq in equations.filter(|e| body && e.para_path == p.path) {
                        text.push_str(&format!(" ${}$", eq.latex.replace('|', "\\|")));
                    }
                    let marker = match &p.list {
                        Some(m) if m.ordered => format!("{}. ", ordinal(&m.marker)),
                        Some(_) => "- ".to_string(),
                        None => String::new(),
                    };
                    if !text.trim().is_empty() {
                        parts.push(format!("{marker}{}", text.trim()));
                    }
                }
                cells.push(parts.join("<br>"));
                cells.extend((1..span).map(|_| String::new()));
            }
            rows.push(cells);
        }
        let width = rows.iter().map(Vec::len).max().filter(|w| *w > 0)?;
        let mut aligns = vec!["---"; width];
        let first = t.rows.iter().find(|r| shows(r))?;
        let (mut col, capped) = capped_row(first);
        for (cell, span) in capped {
            let align = paragraphs(&cell.blocks).first().map(|p| p.align);
            if let Some(slot) = aligns.get_mut(col) {
                *slot = match align {
                    Some(ParagraphAlign::Center) => ":---:",
                    Some(ParagraphAlign::Right) => "---:",
                    _ => "---",
                };
            }
            col += span;
        }
        let line = |cells: &[String]| {
            let pad = (cells.len()..width).map(|_| "");
            let cells: Vec<&str> = cells.iter().map(String::as_str).chain(pad).collect();
            format!("| {} |", cells.join(" | "))
        };
        let mut out = vec![line(&rows[0]), format!("| {} |", aligns.join(" | "))];
        out.extend(rows[1..].iter().map(|r| line(r)));
        Some(out.join("\n"))
    }

    /// The inline Markdown of `segments`. `plain_bold` leaves bold unmarked, for headings and
    /// table header rows, whose style is what makes them bold.
    fn inline(&mut self, segments: &[InlineSegment], place: Place, plain_bold: bool) -> String {
        let mut out = String::new();
        let same_link = |a: &InlineSegment, b: &InlineSegment| {
            look(a).is_some() && look(b).is_some() && link(a) == link(b)
        };
        for group in segments.chunk_by(same_link) {
            if look(&group[0]).is_some() {
                // Word splits one visual span into many runs; `**a****b**` would be unreadable.
                let spans = group.chunk_by(|a, b| look(a) == look(b));
                let text: String = spans.map(|s| span(s, place, plain_bold)).collect();
                match link(&group[0]).filter(|url| is_safe_url(url)) {
                    Some(url) => {
                        let url = url.replace(' ', "%20").replace('(', "%28");
                        let url = url.replace(')', "%29").replace('|', "%7C");
                        out.push_str(&wrap(&text, "[", &format!("]({url})")));
                    }
                    None => out.push_str(&text),
                }
                continue;
            }
            let (view, body) = (self.view, place == Place::Body);
            match &group[0] {
                InlineSegment::Inserted { text, .. } => match view {
                    MarkdownRevisionView::Accepted => out.push_str(&escape(text, place)),
                    MarkdownRevisionView::Original => {}
                    MarkdownRevisionView::Marked => {
                        out.push_str(&wrap(&escape(text, place), "{++", "++}"))
                    }
                },
                InlineSegment::Deleted { text, .. } => match view {
                    MarkdownRevisionView::Accepted => {}
                    MarkdownRevisionView::Original => out.push_str(&escape(text, place)),
                    MarkdownRevisionView::Marked => {
                        out.push_str(&wrap(&escape(text, place), "~~", "~~"))
                    }
                },
                InlineSegment::Image {
                    name,
                    part_path,
                    rel_id,
                    ..
                } => {
                    let alt = escape(name.as_deref().unwrap_or(""), place);
                    let src = part_path.as_ref().unwrap_or(rel_id).replace(' ', "%20");
                    out.push_str(&format!("![{alt}]({src})"));
                }
                InlineSegment::Tab => out.push_str(if body { "    " } else { " " }),
                InlineSegment::LineBreak | InlineSegment::PageBreak if place == Place::Cell => {
                    out.push_str("<br>")
                }
                InlineSegment::LineBreak => out.push(if body { BREAK } else { ' ' }),
                InlineSegment::PageBreak => out.push(if body { PAGE } else { ' ' }),
                InlineSegment::NoteRef {
                    note_kind,
                    id,
                    display_mark,
                } => {
                    if !self.notes.contains(&(*note_kind, *id)) {
                        self.notes.push((*note_kind, *id));
                    }
                    out.push_str(&format!("[^{}]", note_label(*note_kind, display_mark)));
                }
                InlineSegment::PageField { .. } | InlineSegment::Text { .. } => {}
            }
        }
        out
    }
}

fn link(seg: &InlineSegment) -> Option<&str> {
    match seg {
        InlineSegment::Text { hyperlink, .. } => hyperlink.as_deref(),
        _ => None,
    }
}

/// What decides whether two adjacent text runs render as one span: bold, italic, strike,
/// vertical alignment, monospace. `None` for anything but a text run.
fn look(seg: &InlineSegment) -> Option<(bool, bool, bool, VertAlign, bool)> {
    let InlineSegment::Text {
        bold,
        italic,
        strike,
        vert_align,
        font,
        double_strike,
        ..
    } = seg
    else {
        return None;
    };
    const MONO: [&str; 7] = [
        "consolas",
        "courier",
        "mono",
        "d2coding",
        "menlo",
        "lucida console",
        "source code",
    ];
    let font = font.as_deref().unwrap_or("").to_ascii_lowercase();
    let code = MONO.iter().any(|m| font.contains(m));
    Some((
        *bold,
        *italic,
        *strike || *double_strike == Some(true),
        vert_align.unwrap_or_default(),
        code,
    ))
}

/// Text runs of one look as a single marked span.
fn span(runs: &[InlineSegment], place: Place, plain_bold: bool) -> String {
    let Some((bold, italic, strike, vert, code)) = look(&runs[0]) else {
        return String::new();
    };
    let mut text = String::new();
    for run in runs {
        if let InlineSegment::Text { text: t, .. } = run {
            text.push_str(t);
        }
    }
    let body = if code {
        let ticks = "`".repeat(longest_run(&text, '`') + 1);
        let pad = if text.starts_with('`') || text.ends_with('`') {
            " "
        } else {
            ""
        };
        let text = match place {
            Place::Cell => text.replace('|', "\\|"),
            _ => text,
        };
        format!("{ticks}{pad}{text}{pad}{ticks}")
    } else {
        escape(&text, place)
    };
    let marks = [
        (vert == VertAlign::Superscript, "<sup>", "</sup>"),
        (vert == VertAlign::Subscript, "<sub>", "</sub>"),
        (bold && !plain_bold, "**", "**"),
        (italic, "*", "*"),
        (strike, "~~", "~~"),
    ];
    let on = || marks.iter().filter(|m| m.0);
    let open: String = on().map(|m| m.1).collect();
    let close: String = on().rev().map(|m| m.2).collect();
    wrap(&body, &open, &close)
}

/// `text` between `open` and `close`, with its outer whitespace left outside: `** a**` is not
/// emphasis in GFM.
fn wrap(text: &str, open: &str, close: &str) -> String {
    let core = text.trim();
    if core.is_empty() || (open.is_empty() && close.is_empty()) {
        return text.to_string();
    }
    let lead = &text[..text.len() - text.trim_start().len()];
    let trail = &text[text.trim_end().len()..];
    format!("{lead}{open}{core}{close}{trail}")
}

fn longest_run(text: &str, ch: char) -> usize {
    let runs = text.split(|c| c != ch);
    runs.map(str::len).max().unwrap_or(0)
}

/// The number of an ordered list marker (`3.`, `1.2.`, `(4)`): its last run of digits. A marker
/// without one (`가.`) gives `1`, which GFM still reads as an ordered item.
fn ordinal(marker: &str) -> String {
    let end = marker.trim_end_matches(|c: char| !c.is_ascii_digit());
    let digits = end.len() - end.trim_end_matches(|c: char| c.is_ascii_digit()).len();
    match &end[end.len() - digits..] {
        "" => "1".to_string(),
        n => n.to_string(),
    }
}

/// Backslash-escapes what GFM would read as inline syntax. `_` inside a word, a lone `<` and a
/// lone `&` stay as written, since GFM takes them literally.
fn escape(text: &str, place: Place) -> String {
    let chars: Vec<char> = text.chars().collect();
    let word = |c: Option<&char>| c.is_some_and(|c| c.is_alphanumeric());
    let mut out = String::with_capacity(text.len());
    for (i, &ch) in chars.iter().enumerate() {
        let (prev, next) = (i.checked_sub(1).map(|j| &chars[j]), chars.get(i + 1));
        let special = match ch {
            '\\' | '`' | '*' | '[' | ']' | '~' => true,
            '_' => !(word(prev) && word(next)),
            '<' => next.is_some_and(|c| c.is_ascii_alphabetic() || "/!?".contains(*c)),
            '&' => {
                let rest = &chars[i + 1..];
                let name = |c: &&char| c.is_ascii_alphanumeric() || **c == '#';
                let n = rest.iter().take_while(name).count();
                n > 0 && rest.get(n) == Some(&';')
            }
            '|' => place == Place::Cell,
            _ => false,
        };
        if special {
            out.push('\\');
        }
        out.push(if matches!(ch, '\n' | '\r') { ' ' } else { ch });
    }
    out
}

/// Escapes a paragraph start that GFM would read as a heading, a quote, a list item or a
/// thematic break.
fn escape_start(s: &str) -> String {
    let gap = |rest: &str| rest.is_empty() || rest.starts_with([' ', BREAK]);
    let hashes = s.len() - s.trim_start_matches('#').len();
    let heading = (1..=6).contains(&hashes) && gap(&s[hashes..]);
    let bullet = s.starts_with(['+', '-']) && gap(&s[1..]);
    let rule = s.len() >= 3 && s.chars().all(|c| c == '-' || c == '=');
    if heading || bullet || rule || s.starts_with('>') {
        return format!("\\{s}");
    }
    let digits = s.bytes().take_while(u8::is_ascii_digit).count();
    let rest = &s[digits..];
    if (1..=9).contains(&digits) && rest.starts_with(['.', ')']) && gap(&rest[1..]) {
        return format!("{}\\{rest}", &s[..digits]);
    }
    s.to_string()
}

// ---- MarkdownDoc -> .docx ----

const W: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
const R: &str = r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RELS_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml";
/// Fill of code and of table header cells.
const SHADE: &str = "F3F4F6";
/// Text width of an A4 page with 1 inch margins, in twips.
const TEXT_WIDTH: usize = 9026;
/// `rId1`..`rId4` are the styles, numbering, footnotes and settings parts; the links and
/// pictures of a story follow.
const FIRST_LINK: usize = 5;
const MATH: &str = r#"xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math""#;
const BULLETS: [&str; 3] = ["•", "◦", "▪"];
const MONO_FONTS: &str =
    r#"<w:rFonts w:ascii="Consolas" w:hAnsi="Consolas" w:eastAsia="D2Coding" w:cs="Consolas"/>"#;

/// Inline formatting inherited from the enclosing `MdInline` nodes.
#[derive(Clone, Copy, Default)]
struct Fmt {
    bold: bool,
    italic: bool,
    strike: bool,
    code: bool,
    link: bool,
    /// `superscript` or `subscript`
    vert: Option<&'static str>,
}

impl Fmt {
    fn rpr(self) -> String {
        let mut out = String::new();
        let parts = [
            (self.link, r#"<w:rStyle w:val="Hyperlink"/>"#),
            (self.code, MONO_FONTS),
            (self.bold, "<w:b/><w:bCs/>"),
            (self.italic, "<w:i/><w:iCs/>"),
            (self.strike, "<w:strike/>"),
        ];
        for (_, xml) in parts.iter().filter(|p| p.0) {
            out.push_str(xml);
        }
        if self.code {
            out.push_str(&format!(
                r#"<w:shd w:val="clear" w:color="auto" w:fill="{SHADE}"/>"#
            ));
        }
        if let Some(vert) = self.vert {
            out.push_str(&format!(r#"<w:vertAlign w:val="{vert}"/>"#));
        }
        out
    }
}

/// Where a block sits: inside a block quote, and how many lists deep.
#[derive(Clone, Copy, Default)]
struct Ctx {
    quote: bool,
    depth: u8,
}

struct Build<'a> {
    md: &'a MarkdownDoc,
    /// the story being written: the body, then each footnote
    xml: String,
    /// `(type, target)` of each relationship of the story being written past the fixed ones:
    /// `rId{FIRST_LINK + index}`
    rels: Vec<(&'static str, String)>,
    /// whether the story being written has an equation
    math: bool,
    /// Last content control id, shared by the body and footnotes.
    checkboxes: usize,
    /// `(extension, MIME type, bytes)` of each picture: `word/media/image{index + 1}.{ext}`
    media: Vec<(String, &'static str, Vec<u8>)>,
    /// `(ordered, start)` of each list; `numId` is the index plus one
    lists: Vec<(bool, u64)>,
    /// indices into `md.footnotes` in reference order; the footnote id is the index here plus one
    notes: Vec<usize>,
    in_note: bool,
    /// a footnote's own number, waiting for the first paragraph of the footnote
    mark: Option<String>,
    after_table: bool,
    opts: MarkdownBuildOptions,
}

/// One run; no run at all for empty `content`.
fn run(rpr: &str, content: &str) -> String {
    match (content.is_empty(), rpr.is_empty()) {
        (true, _) => String::new(),
        (false, true) => format!("<w:r>{content}</w:r>"),
        (false, false) => format!("<w:r><w:rPr>{rpr}</w:rPr>{content}</w:r>"),
    }
}

/// Run content for `text`: line feeds as `<w:br/>`, tabs as `<w:tab/>`, and the control
/// characters XML 1.0 cannot hold dropped.
fn text_xml(text: &str) -> String {
    let mut out = String::new();
    let lines = text.split('\n').map(|l| l.trim_end_matches('\r'));
    for (i, line) in lines.enumerate() {
        if i > 0 {
            out.push_str("<w:br/>");
        }
        for (j, piece) in line.split('\t').enumerate() {
            if j > 0 {
                out.push_str("<w:tab/>");
            }
            let piece: String = piece.chars().filter(|c| !c.is_control()).collect();
            if !piece.is_empty() {
                out.push_str(&format!(
                    r#"<w:t xml:space="preserve">{}</w:t>"#,
                    xml(piece.as_str())
                ));
            }
        }
    }
    out
}

fn jc(align: Option<&ParagraphAlign>) -> &'static str {
    match align {
        Some(ParagraphAlign::Center) => r#"<w:jc w:val="center"/>"#,
        Some(ParagraphAlign::Right) => r#"<w:jc w:val="right"/>"#,
        Some(ParagraphAlign::Justify) => r#"<w:jc w:val="both"/>"#,
        _ => "",
    }
}

impl Build<'_> {
    /// Paragraph properties: `style` (else the quote or footnote style of the surroundings), then
    /// list membership `(numId, ilvl)`, else the indentation of the enclosing list item.
    fn ppr(&self, cx: Ctx, style: Option<&str>, num: Option<(usize, u8)>) -> String {
        let around = match (cx.quote, self.in_note) {
            (true, _) => Some("Quote"),
            (false, true) => Some("FootnoteText"),
            (false, false) => None,
        };
        let mut out = String::new();
        if let Some(style) = style.or(around) {
            out.push_str(&format!(r#"<w:pStyle w:val="{style}"/>"#));
        }
        match num {
            // the direct indentation keeps the level visible under a style with its own
            Some((id, ilvl)) => out.push_str(&format!(
                r#"<w:numPr><w:ilvl w:val="{ilvl}"/><w:numId w:val="{id}"/></w:numPr><w:ind w:left="{}" w:hanging="360"/>"#,
                720 * (u32::from(ilvl) + 1)
            )),
            None if cx.depth > 0 => out.push_str(&format!(
                r#"<w:ind w:left="{}"/>"#,
                720 * u32::from(cx.depth)
            )),
            None => {}
        }
        out
    }

    fn para(&mut self, ppr: &str, runs: &str) {
        let mark = self.mark.take().unwrap_or_default();
        let ppr = match ppr {
            "" => String::new(),
            ppr => format!("<w:pPr>{ppr}</w:pPr>"),
        };
        self.xml.push_str(&format!("<w:p>{ppr}{mark}{runs}</w:p>"));
        self.after_table = false;
    }

    /// The block-level XML of one story (the body or one footnote), which always ends with a
    /// paragraph unless `opts` lets the body end with a table. `mark` goes into its first
    /// paragraph.
    fn story(&mut self, blocks: &[MdBlock], mark: Option<String>) -> Result<String, DocxError> {
        let may_end_with_table = mark.is_none() && self.opts.omit_trailing_empty_para_after_table;
        (self.mark, self.after_table) = (mark, false);
        self.blocks(blocks, Ctx::default())?;
        if let Some(mark) = self.mark.take() {
            // no paragraph came before a table, or the footnote is empty
            let ppr = self.ppr(Ctx::default(), None, None);
            let first = format!("<w:p><w:pPr>{ppr}</w:pPr>{mark}</w:p>");
            self.xml.insert_str(0, &first);
        }
        if self.xml.is_empty() || (self.after_table && !may_end_with_table) {
            self.xml.push_str("<w:p/>");
        }
        Ok(std::mem::take(&mut self.xml))
    }

    /// `rId` of the relationship `(kind, target)` of the story being written, added if new.
    fn rel(&mut self, kind: &'static str, target: String) -> String {
        let known = self.rels.iter().position(|r| r.0 == kind && r.1 == target);
        let at = known.unwrap_or_else(|| {
            self.rels.push((kind, target));
            self.rels.len() - 1
        });
        format!("rId{}", FIRST_LINK + at)
    }

    fn blocks(&mut self, blocks: &[MdBlock], cx: Ctx) -> Result<(), DocxError> {
        for block in blocks {
            match block {
                MdBlock::Heading { level, inlines } => {
                    let style = format!("Heading{}", (*level).clamp(1, 6));
                    let runs = self.inlines(inlines, Fmt::default())?;
                    self.para(&self.ppr(cx, Some(&style), None), &runs);
                }
                MdBlock::Paragraph(inlines) => {
                    let runs = self.inlines(inlines, Fmt::default())?;
                    self.para(&self.ppr(cx, None, None), &runs);
                }
                MdBlock::BlockQuote(inner) => self.blocks(inner, Ctx { quote: true, ..cx })?,
                MdBlock::CodeBlock { text, .. } => {
                    let text = text.strip_suffix('\n').unwrap_or(text);
                    let ppr = self.ppr(cx, Some("CodeBlock"), None);
                    self.para(&ppr, &run("", &text_xml(text)));
                }
                MdBlock::List {
                    ordered,
                    start,
                    items,
                } => {
                    self.lists.push((*ordered, *start));
                    let num = Some((self.lists.len(), cx.depth.min(8)));
                    let depth = cx.depth.saturating_add(1);
                    for item in items {
                        // the item's first paragraph carries the marker, and a task's box
                        let mut first = match item.checked {
                            Some(checked) => {
                                self.checkboxes += 1;
                                let glyph = if checked { "☒" } else { "☐" };
                                let id = self.checkboxes;
                                let props = crate::sdt::checkbox_xml("", checked, '☒', "MS Gothic");
                                let space = run("", &text_xml(" "));
                                format!(
                                    r#"<w:sdt><w:sdtPr><w:id w:val="{id}"/>{props}</w:sdtPr><w:sdtContent><w:r><w:t>{glyph}</w:t></w:r></w:sdtContent></w:sdt>{space}"#
                                )
                            }
                            None => String::new(),
                        };
                        let rest = match item.blocks.split_first() {
                            Some((MdBlock::Paragraph(inlines), rest)) => {
                                first.push_str(&self.inlines(inlines, Fmt::default())?);
                                rest
                            }
                            _ => &item.blocks[..],
                        };
                        self.para(&self.ppr(cx, None, num), &first);
                        self.blocks(rest, Ctx { depth, ..cx })?;
                    }
                }
                MdBlock::Table {
                    headers,
                    aligns,
                    rows,
                } => self.table(headers, aligns, rows)?,
                MdBlock::ThematicBreak => self.para(
                    r#"<w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="CCCCCC"/></w:pBdr>"#,
                    "",
                ),
            }
        }
        Ok(())
    }

    fn table(
        &mut self,
        headers: &[Vec<MdInline>],
        aligns: &[ParagraphAlign],
        rows: &[Vec<Vec<MdInline>>],
    ) -> Result<(), DocxError> {
        let lens = rows.iter().map(Vec::len).chain([headers.len()]);
        let cols = lens.max().unwrap_or(0);
        if cols == 0 {
            return Ok(());
        }
        if self.after_table {
            // Word joins two tables that touch
            self.xml.push_str("<w:p/>");
        }
        let width =
            |c: usize| TEXT_WIDTH / cols + if c + 1 == cols { TEXT_WIDTH % cols } else { 0 };
        let border = |side: &str| {
            format!(r#"<w:{side} w:val="single" w:sz="4" w:space="0" w:color="auto"/>"#)
        };
        let sides = ["top", "left", "bottom", "right", "insideH", "insideV"];
        let borders: String = sides.into_iter().map(border).collect();
        let grid: String = (0..cols)
            .map(|c| format!(r#"<w:gridCol w:w="{}"/>"#, width(c)))
            .collect();
        let mut out = format!(
            r#"<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="{TEXT_WIDTH}" w:type="dxa"/><w:tblBorders>{borders}</w:tblBorders></w:tblPr><w:tblGrid>{grid}</w:tblGrid>"#
        );
        let header = (!headers.is_empty()).then_some((headers, true));
        for (cells, head) in header
            .into_iter()
            .chain(rows.iter().map(|r| (&r[..], false)))
        {
            out.push_str("<w:tr>");
            if head {
                out.push_str("<w:trPr><w:tblHeader/></w:trPr>");
            }
            for c in 0..cols {
                let fmt = Fmt {
                    bold: head,
                    ..Fmt::default()
                };
                let cell = cells.get(c).map(Vec::as_slice).unwrap_or_default();
                let runs = self.inlines(cell, fmt)?;
                let shade = match head {
                    true => format!(r#"<w:shd w:val="clear" w:color="auto" w:fill="{SHADE}"/>"#),
                    false => String::new(),
                };
                let ppr = match jc(aligns.get(c)) {
                    "" => String::new(),
                    jc => format!("<w:pPr>{jc}</w:pPr>"),
                };
                out.push_str(&format!(
                    r#"<w:tc><w:tcPr><w:tcW w:w="{}" w:type="dxa"/>{shade}</w:tcPr><w:p>{ppr}{runs}</w:p></w:tc>"#,
                    width(c)
                ));
            }
            out.push_str("</w:tr>");
        }
        out.push_str("</w:tbl>");
        self.xml.push_str(&out);
        self.after_table = true;
        Ok(())
    }

    fn inlines(&mut self, inlines: &[MdInline], fmt: Fmt) -> Result<String, DocxError> {
        let mut out = String::new();
        for inline in inlines {
            let rpr = fmt.rpr();
            match inline {
                MdInline::Text(text) => out.push_str(&run(&rpr, &text_xml(text))),
                MdInline::Code(text) => {
                    let code = Fmt { code: true, ..fmt };
                    out.push_str(&run(&code.rpr(), &text_xml(text)));
                }
                MdInline::Bold(inner) => {
                    out.push_str(&self.inlines(inner, Fmt { bold: true, ..fmt })?)
                }
                MdInline::Italic(inner) => out.push_str(&self.inlines(
                    inner,
                    Fmt {
                        italic: true,
                        ..fmt
                    },
                )?),
                MdInline::Strike(inner) => out.push_str(&self.inlines(
                    inner,
                    Fmt {
                        strike: true,
                        ..fmt
                    },
                )?),
                MdInline::Superscript(inner) | MdInline::Subscript(inner) => {
                    let vert = match inline {
                        MdInline::Superscript(_) => "superscript",
                        _ => "subscript",
                    };
                    let fmt = Fmt {
                        vert: Some(vert),
                        ..fmt
                    };
                    out.push_str(&self.inlines(inner, fmt)?);
                }
                MdInline::Math { latex, display } => {
                    out.push_str(&crate::math::latex_to_omml(latex, *display)?);
                    self.math = true;
                }
                MdInline::Image { alt, data, ext } => {
                    let ext = ext.trim_start_matches('.').to_ascii_lowercase();
                    let (w, h, mime) = crate::edit::image_size(data, &ext)?;
                    let (cx, cy) = crate::edit::image_extent(w, h, None, None)?;
                    self.media.push((ext.clone(), mime, data.clone()));
                    let n = self.media.len();
                    let rel_id = self.rel("image", format!("media/image{n}.{ext}"));
                    let name = match alt.is_empty() {
                        true => format!("image{n}"),
                        false => alt.clone(),
                    };
                    let drawing = crate::edit::inline_drawing_xml(n as u64, &rel_id, cx, cy, &name);
                    out.push_str(&run(&rpr, &drawing));
                }
                MdInline::Link { url, children } => {
                    let linked = Fmt { link: true, ..fmt };
                    let plain = fmt.link || url.is_empty() || !is_safe_url(url);
                    let inner = self.inlines(children, if plain { fmt } else { linked })?;
                    let target = match url.strip_prefix('#') {
                        _ if plain => None,
                        Some(anchor) => Some(format!(r#"w:anchor="{}""#, xml(anchor))),
                        None => {
                            let rel_id = self.rel("hyperlink", url.replace(' ', "%20"));
                            Some(format!(r#"r:id="{rel_id}""#))
                        }
                    };
                    match target {
                        Some(target) => out.push_str(&format!(
                            r#"<w:hyperlink {target} w:history="1">{inner}</w:hyperlink>"#
                        )),
                        None => out.push_str(&inner),
                    }
                }
                MdInline::SoftBreak => out.push_str(&run(&rpr, &text_xml(" "))),
                MdInline::HardBreak => out.push_str(&run(&rpr, "<w:br/>")),
                MdInline::FootnoteRef(label) => {
                    let defined = self.md.footnotes.iter().position(|f| f.label == *label);
                    // a footnote cannot hold a footnote reference
                    let Some(at) = defined.filter(|_| !self.in_note) else {
                        out.push_str(&run(&rpr, &text_xml(&format!("[^{label}]"))));
                        continue;
                    };
                    let known = self.notes.iter().position(|n| *n == at);
                    let id = known.unwrap_or_else(|| {
                        self.notes.push(at);
                        self.notes.len() - 1
                    }) + 1;
                    out.push_str(&format!(
                        r#"<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="{id}"/></w:r>"#
                    ));
                }
            }
        }
        Ok(out)
    }
}

/// One `<w:abstractNum>` and one `<w:num>` per list, so that no list continues the numbering of
/// another one.
fn numbering_xml(lists: &[(bool, u64)]) -> String {
    let mut out = format!("{HEAD}<w:numbering {W}>");
    for (i, (ordered, start)) in lists.iter().enumerate() {
        out.push_str(&format!(
            r#"<w:abstractNum w:abstractNumId="{i}"><w:multiLevelType w:val="hybridMultilevel"/>"#
        ));
        for lvl in 0..9 {
            let (fmt, text, start) = match ordered {
                true => (
                    "decimal",
                    format!("%{}.", lvl + 1),
                    (*start).min(i32::MAX as u64),
                ),
                false => ("bullet", BULLETS[lvl % BULLETS.len()].to_string(), 1),
            };
            out.push_str(&format!(
                r#"<w:lvl w:ilvl="{lvl}"><w:start w:val="{start}"/><w:numFmt w:val="{fmt}"/><w:lvlText w:val="{text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="{}" w:hanging="360"/></w:pPr></w:lvl>"#,
                720 * (lvl + 1)
            ));
        }
        out.push_str("</w:abstractNum>");
    }
    for i in 0..lists.len() {
        out.push_str(&format!(
            r#"<w:num w:numId="{}"><w:abstractNumId w:val="{i}"/></w:num>"#,
            i + 1
        ));
    }
    out + "</w:numbering>"
}

fn styles_xml() -> String {
    let mut out = format!(
        r#"{HEAD}<w:styles {W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Malgun Gothic" w:cs="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>"#
    );
    for (level, size) in [(1, 32), (2, 28), (3, 26), (4, 24), (5, 22), (6, 22)] {
        out.push_str(&format!(
            r#"<w:style w:type="paragraph" w:styleId="Heading{level}"><w:name w:val="heading {level}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="120"/><w:outlineLvl w:val="{}"/></w:pPr><w:rPr><w:b/><w:bCs/><w:sz w:val="{size}"/><w:szCs w:val="{size}"/></w:rPr></w:style>"#,
            level - 1
        ));
    }
    out.push_str(&format!(
        r#"<w:style w:type="paragraph" w:styleId="Quote"><w:name w:val="Quote"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:pBdr><w:left w:val="single" w:sz="18" w:space="8" w:color="CCCCCC"/></w:pBdr><w:ind w:left="720"/></w:pPr><w:rPr><w:color w:val="555555"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="CodeBlock"><w:name w:val="Code Block"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:shd w:val="clear" w:color="auto" w:fill="{SHADE}"/><w:spacing w:line="240" w:lineRule="auto"/></w:pPr><w:rPr>{MONO_FONTS}<w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="FootnoteText"><w:name w:val="footnote text"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style><w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/></w:style><w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:basedOn w:val="DefaultParagraphFont"/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style><w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/><w:basedOn w:val="DefaultParagraphFont"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style><w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:semiHidden/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style><w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:basedOn w:val="TableNormal"/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:style></w:styles>"#
    ));
    out
}

/// A relationships part: the internal parts `(rId number, kind)`, then the links (external)
/// and pictures of a story.
fn rels_xml(parts: &[(usize, &str)], rels: &[(&str, String)]) -> String {
    let mut out = format!(r#"{HEAD}<Relationships xmlns="{RELS_NS}">"#);
    for (id, kind) in parts {
        out.push_str(&format!(
            r#"<Relationship Id="rId{id}" Type="{REL}/{kind}" Target="{kind}.xml"/>"#
        ));
    }
    for (i, (kind, target)) in rels.iter().enumerate() {
        let mode = match *kind {
            "hyperlink" => r#" TargetMode="External""#,
            _ => "",
        };
        out.push_str(&format!(
            r#"<Relationship Id="rId{}" Type="{REL}/{kind}" Target="{}"{mode}/>"#,
            FIRST_LINK + i,
            xml(target.as_str())
        ));
    }
    out + "</Relationships>"
}

fn build(md: &MarkdownDoc, opts: MarkdownBuildOptions) -> Result<OpcPackage, DocxError> {
    let mut b = Build {
        md,
        xml: String::new(),
        rels: Vec::new(),
        math: false,
        checkboxes: 0,
        media: Vec::new(),
        lists: Vec::new(),
        notes: Vec::new(),
        in_note: false,
        mark: None,
        after_table: false,
        opts,
    };
    let body = b.story(&md.blocks, None)?;
    let body_boxes = b.checkboxes;
    let w14 = |needed| {
        if needed {
            format!(r#" xmlns:w14="{W14_NS}""#)
        } else {
            String::new()
        }
    };
    let body_rels = std::mem::take(&mut b.rels);
    let body_math = match std::mem::take(&mut b.math) {
        true => format!(" {MATH}"),
        false => String::new(),
    };
    b.in_note = true;
    let separator = |kind: &str, id: i32| {
        format!(
            r#"<w:footnote w:type="{kind}" w:id="{id}"><w:p><w:r><w:{kind}/></w:r></w:p></w:footnote>"#
        )
    };
    let mut notes = separator("separator", -1) + &separator("continuationSeparator", 0);
    for (i, at) in b.notes.clone().into_iter().enumerate() {
        let mark = r#"<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> </w:t></w:r>"#;
        let inner = b.story(&md.footnotes[at].blocks, Some(mark.to_string()))?;
        notes.push_str(&format!(
            r#"<w:footnote w:id="{}">{inner}</w:footnote>"#,
            i + 1
        ));
    }

    // the parts next to the main one: (rId number, kind, XML)
    let mut parts = vec![(1, "styles", styles_xml())];
    if !b.lists.is_empty() {
        parts.push((2, "numbering", numbering_xml(&b.lists)));
    }
    if !b.notes.is_empty() {
        let math = if b.math {
            format!(" {MATH}")
        } else {
            String::new()
        };
        let boxes = w14(b.checkboxes > body_boxes);
        let notes = format!("{HEAD}<w:footnotes {W} {R}{math}{boxes}>{notes}</w:footnotes>");
        // Word lists the two separators in the settings part
        let settings = format!(
            r#"{HEAD}<w:settings {W}><w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr></w:settings>"#
        );
        parts.extend([(3, "footnotes", notes), (4, "settings", settings)]);
    }
    let overrides: String = [(0, "document.main", String::new())]
        .iter()
        .chain(&parts)
        .map(|(_, kind, _)| {
            let file = kind.trim_end_matches(".main");
            format!(r#"<Override PartName="/word/{file}.xml" ContentType="{CT}.{kind}+xml"/>"#)
        })
        .collect();
    let mut defaults = String::new();
    for (i, (ext, mime, _)) in b.media.iter().enumerate() {
        if !b.media[..i].iter().any(|m| m.0 == *ext) {
            defaults.push_str(&format!(
                r#"<Default Extension="{ext}" ContentType="{mime}"/>"#
            ));
        }
    }
    let content_types = format!(
        r#"{HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>{defaults}{overrides}</Types>"#
    );
    let root_rels = format!(
        r#"{HEAD}<Relationships xmlns="{RELS_NS}"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>"#
    );
    let ids: Vec<(usize, &str)> = parts.iter().map(|(id, kind, _)| (*id, *kind)).collect();
    let boxes = w14(body_boxes > 0);
    let document = format!(
        r#"{HEAD}<w:document {W} {R}{body_math}{boxes}><w:body>{body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>"#
    );
    let mut entries = vec![
        ("[Content_Types].xml".to_string(), content_types),
        ("_rels/.rels".to_string(), root_rels),
        (
            "word/_rels/document.xml.rels".to_string(),
            rels_xml(&ids, &body_rels),
        ),
    ];
    if !b.rels.is_empty() {
        // links and pictures inside footnotes resolve against the footnotes part
        let rels = rels_xml(&[], &b.rels);
        entries.push(("word/_rels/footnotes.xml.rels".to_string(), rels));
    }
    for (_, kind, xml) in parts {
        entries.push((format!("word/{kind}.xml"), xml));
    }
    entries.push(("word/document.xml".to_string(), document));
    let mut entries: Vec<(String, &[u8])> = entries
        .iter()
        .map(|(name, xml)| (name.clone(), xml.as_bytes()))
        .collect();
    for (i, (ext, _, data)) in b.media.iter().enumerate() {
        entries.push((format!("word/media/image{}.{ext}", i + 1), data));
    }
    let entries: Vec<(&str, &[u8])> = entries.iter().map(|(n, d)| (n.as_str(), *d)).collect();
    Ok(OpcPackage::create(&entries)?)
}

pub(crate) fn from_markdown_doc_bytes(
    md: &MarkdownDoc,
    opts: MarkdownBuildOptions,
) -> Result<Vec<u8>, DocxError> {
    Ok(build(md, opts)?.source_bytes().to_vec())
}

pub(crate) fn from_markdown_doc(md: &MarkdownDoc) -> Result<DocxDocument, DocxError> {
    load_document(build(md, MarkdownBuildOptions::default())?, None)
}

pub(crate) fn from_markdown_doc_save(md: &MarkdownDoc, dst: &Path) -> Result<(), DocxError> {
    let package = build(md, MarkdownBuildOptions::default())?;
    Ok(package.save_patched(dst, &PackagePatch::default())?)
}
