//! Compact, agent-friendly annotated Markdown rendering for any [`DocTarget`].

use crate::types::{
    BodyBlock, CommentItem, DocTarget, DocxError, GetContent, InlineSegment, NoteKind,
    PageFieldKind, ParagraphData, TableData, VertAlign,
};
use crate::DocxDocument;

/// Renders the resolved `target` (`/body`, `/body/p[N]`, `/body/tbl[T]`, or cell) as compact
/// Markdown annotated with semantic target anchors, revision markers, list prefixes, and links.
///
/// Paragraphs inside a pipe table carry no anchor of their own: row `R`, cell `C`, paragraph `P`
/// (split on `<br>`) of the table anchored `<!-- T -->` is `T/tr[R]/tc[C]/p[P]`.
pub fn to_annotated_markdown(doc: &DocxDocument, target: &DocTarget) -> Result<String, DocxError> {
    let mut ids = Vec::new();
    let mut note_refs = Vec::new();
    let mut out = match doc.get(target)? {
        GetContent::Body { blocks } => render_blocks(&blocks, &mut ids, &mut note_refs),
        GetContent::Paragraph(p) => paragraph(&p, false, &mut ids, &mut note_refs),
        GetContent::Table(t) => table(&t, &mut ids, &mut note_refs),
        GetContent::Cell(c) => {
            let body = render_blocks(&c.blocks, &mut ids, &mut note_refs);
            format!("<!-- {} -->\n\n{body}", c.path)
                .trim_end()
                .to_string()
        }
    };
    let mut footnotes_out = String::new();
    let mut endnotes_out = String::new();
    for note in doc.notes() {
        if note_refs.contains(&(note.kind, note.id)) {
            let label = note_label(note.kind, &note.display_mark);
            let body = note.text.replace('\n', " ");
            let dst = match note.kind {
                NoteKind::Footnote => &mut footnotes_out,
                NoteKind::Endnote => &mut endnotes_out,
            };
            dst.push_str(&format!("\n[^{label}]: {body}"));
        }
    }
    if !footnotes_out.is_empty() {
        out.push_str("\n\n## Footnotes");
        out.push_str(&footnotes_out);
    }
    if !endnotes_out.is_empty() {
        out.push_str("\n\n## Endnotes");
        out.push_str(&endnotes_out);
    }
    let comments = doc.comments();
    let cited = |id: &String| ids.contains(id);
    let mut notes = String::new();
    for c in comments {
        if cited(&c.id) && !c.parent_id.as_ref().is_some_and(cited) {
            footnote(comments, c, 0, &mut notes);
        }
    }
    if !notes.is_empty() {
        out.push_str("\n\n## Comments");
        out.push_str(&notes);
    }
    Ok(out)
}

fn note_label(kind: NoteKind, display_mark: &str) -> String {
    let prefix = match kind {
        NoteKind::Footnote => "fn",
        NoteKind::Endnote => "en",
    };
    format!("{prefix}{display_mark}")
}

/// One `[^c{id}]: {author}: {text}` line, then its replies indented beneath it.
fn footnote(all: &[CommentItem], c: &CommentItem, depth: usize, out: &mut String) {
    let author = c
        .author
        .as_ref()
        .map_or(String::new(), |a| format!("{a}: "));
    let text = c.text.replace('\n', " ");
    let resolved = if c.resolved { " (resolved)" } else { "" };
    let indent = "  ".repeat(depth);
    out.push_str(&format!("\n{indent}[^c{}]: {author}{text}{resolved}", c.id));
    for reply in all {
        if reply.parent_id.as_ref() == Some(&c.id) {
            footnote(all, reply, depth + 1, out);
        }
    }
}

fn render_blocks(
    blocks: &[BodyBlock],
    ids: &mut Vec<String>,
    note_refs: &mut Vec<(NoteKind, i32)>,
) -> String {
    let mut out = Vec::new();
    for block in blocks {
        out.push(match block {
            BodyBlock::Paragraph(p) => paragraph(p, false, ids, note_refs),
            // a table whose rows are all pending deletions is gone from the accepted text
            BodyBlock::Table(t) if t.rows.iter().all(|r| r.deleted) && !t.rows.is_empty() => {
                continue
            }
            BodyBlock::Table(t) => table(t, ids, note_refs),
        });
    }
    out.join("\n\n")
}

fn table(t: &TableData, ids: &mut Vec<String>, note_refs: &mut Vec<(NoteKind, i32)>) -> String {
    let mut out = format!("<!-- {} -->", t.path);
    for (i, row) in t.rows.iter().filter(|r| !r.deleted).enumerate() {
        out.push_str("\n|");
        for cell in &row.cells {
            let mut parts = Vec::new();
            cell_parts(&cell.blocks, ids, note_refs, &mut parts);
            out.push_str(&format!(" {} |", parts.join("<br>")));
        }
        if i == 0 {
            out.push_str("\n|");
            out.push_str(&" --- |".repeat(row.cells.len()));
        }
    }
    out
}

/// A pipe-table cell's content, one entry per paragraph; a nested table is flattened to its
/// anchor followed by its cells' paragraphs.
fn cell_parts(
    blocks: &[BodyBlock],
    ids: &mut Vec<String>,
    note_refs: &mut Vec<(NoteKind, i32)>,
    parts: &mut Vec<String>,
) {
    for block in blocks {
        match block {
            BodyBlock::Paragraph(p) => parts.push(paragraph(p, true, ids, note_refs)),
            BodyBlock::Table(t) => {
                parts.push(format!("<!-- {} -->", t.path));
                let rows = t.rows.iter().filter(|r| !r.deleted);
                for cell in rows.flat_map(|r| &r.cells) {
                    cell_parts(&cell.blocks, ids, note_refs, parts);
                }
            }
        }
    }
}

fn paragraph(
    p: &ParagraphData,
    in_table: bool,
    ids: &mut Vec<String>,
    note_refs: &mut Vec<(NoteKind, i32)>,
) -> String {
    let mut prefix = String::new();
    if !in_table && p.page_break_before {
        prefix.push_str("---\n");
    }
    match (p.heading_level, &p.list) {
        (Some(level), _) if !in_table => {
            prefix.push_str(&"#".repeat(usize::from(level.clamp(1, 6))));
            prefix.push(' ');
        }
        (_, Some(m)) => prefix.push_str(&"  ".repeat(usize::from(m.ilvl))),
        _ => {}
    }
    match &p.list {
        Some(m) if m.ordered => prefix.push_str(&format!("{} ", m.marker)),
        Some(_) => prefix.push_str("- "),
        None => {}
    }
    let mut body = inline(&p.segments, in_table, note_refs);
    for id in &p.comment_ids {
        body.push_str(&format!(" [^c{id}]"));
        ids.push(id.clone());
    }
    if !in_table {
        body.push_str(&format!(" <!-- {} -->", p.path));
    }
    prefix + body.trim_start()
}

/// Formatting that decides whether two adjacent text runs render as one span.
type Style<'a> = (bool, bool, bool, VertAlign, Option<&'a str>);

fn style(seg: &InlineSegment) -> Option<Style<'_>> {
    match seg {
        InlineSegment::Text {
            bold,
            italic,
            strike,
            vert_align,
            hyperlink,
            double_strike,
            ..
        } => Some((
            *bold,
            *italic,
            *strike || *double_strike == Some(true),
            vert_align.unwrap_or_default(),
            hyperlink.as_deref(),
        )),
        _ => None,
    }
}

fn inline(
    segments: &[InlineSegment],
    in_table: bool,
    note_refs: &mut Vec<(NoteKind, i32)>,
) -> String {
    let esc = |text: &str| escape(text, in_table);
    let change = |sign: char, author: &Option<String>, text: &str| match author {
        Some(a) => format!("[{sign}{}: {}]", esc(a), esc(text)),
        None => format!("[{sign}{}]", esc(text)),
    };
    let mut out = String::new();
    // Word splits one visual span into many runs; `**a****b**` would be unreadable.
    for group in segments.chunk_by(|a, b| style(a).is_some() && style(a) == style(b)) {
        if let Some((bold, italic, strike, vert, link)) = style(&group[0]) {
            let mut s = String::new();
            for seg in group {
                if let InlineSegment::Text { text, .. } = seg {
                    s.push_str(&esc(text));
                }
            }
            if strike {
                s = format!("~~{s}~~");
            }
            if italic {
                s = format!("*{s}*");
            }
            if bold {
                s = format!("**{s}**");
            }
            match vert {
                VertAlign::Superscript => s = format!("<sup>{s}</sup>"),
                VertAlign::Subscript => s = format!("<sub>{s}</sub>"),
                VertAlign::Baseline => {}
            }
            if let Some(url) = link {
                let url = url.replace(' ', "%20").replace('(', "%28");
                let url = url.replace(')', "%29").replace('|', "%7C");
                s = format!("[{s}]({url})");
            }
            out.push_str(&s);
            continue;
        }
        match &group[0] {
            InlineSegment::Inserted { author, text, .. } => {
                out.push_str(&change('+', author, text))
            }
            InlineSegment::Deleted { author, text, .. } => out.push_str(&change('-', author, text)),
            InlineSegment::Image {
                name,
                part_path,
                rel_id,
                ..
            } => {
                let alt = esc(name.as_deref().unwrap_or(""));
                let src = part_path.as_ref().unwrap_or(rel_id);
                out.push_str(&format!("![{alt}]({src})"));
            }
            InlineSegment::Tab => out.push_str(if in_table { " " } else { "    " }),
            InlineSegment::LineBreak => out.push_str(if in_table { "<br>" } else { "  \n" }),
            InlineSegment::PageBreak => out.push_str(if in_table { "<br>" } else { "\n---\n" }),
            InlineSegment::PageField { field } => {
                let tag = match field {
                    PageFieldKind::Page => "{PAGE}",
                    PageFieldKind::NumPages => "{NUMPAGES}",
                    PageFieldKind::SectionPages => "{SECTIONPAGES}",
                };
                out.push_str(tag);
            }
            InlineSegment::NoteRef {
                note_kind,
                id,
                display_mark,
            } => {
                if !note_refs.contains(&(*note_kind, *id)) {
                    note_refs.push((*note_kind, *id));
                }
                out.push_str(&format!("[^{}]", note_label(*note_kind, display_mark)));
            }
            InlineSegment::Text { .. } => {}
        }
    }
    out
}

fn escape(text: &str, in_table: bool) -> String {
    let mut out = String::with_capacity(text.len());
    for ch in text.chars() {
        if matches!(ch, '\\' | '*' | '_' | '`' | '[' | ']') || (in_table && ch == '|') {
            out.push('\\');
        }
        out.push(ch);
    }
    out
}
