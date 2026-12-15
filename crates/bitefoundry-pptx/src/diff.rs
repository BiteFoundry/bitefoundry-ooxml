//! Structural comparison of two decks.
//!
//! [compare_decks] pairs every slide of both decks and lists exact changes;
//! [diff_decks] condenses that into the [DeckDiff] summary. Slides pair by
//! slide id, then by equal title, then by position when the titles are
//! similar. Shapes pair by shape id, comments by comment id. Byte offsets and
//! relationship ids are not compared, so identical decks give no changes.
use crate::{
    ChartSummary, CommentEntry, CoreProperties, DeckDiff, DiffKind, GraphicFrameKind, PptxDeck,
    Result, ShapeKind, ShapeNode, SlideDiff, SlideInfo, SlideSize, TextBody, Theme, Transform2D,
};
use std::collections::{BTreeMap, BTreeSet};

#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct ValueChange<T> {
    pub old: T,
    pub new: T,
}
fn change<T: PartialEq>(old: T, new: T) -> Option<ValueChange<T>> {
    (old != new).then_some(ValueChange { old, new })
}

#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct DeckChanges {
    pub slide_size: Option<ValueChange<SlideSize>>,
    /// Changed `docProps/core.xml` fields.
    pub core_properties: Vec<PropertyChange>,
    /// Section names in order.
    pub sections: Option<ValueChange<Vec<String>>>,
    /// Theme names, one per slide master.
    pub themes: Option<ValueChange<Vec<String>>>,
    /// Every slide of both decks, in target order; a removed slide comes
    /// before the slide that took its position.
    pub slides: Vec<SlideChanges>,
}
impl DeckChanges {
    pub fn is_empty(&self) -> bool {
        self.slide_size.is_none()
            && self.core_properties.is_empty()
            && self.sections.is_none()
            && self.themes.is_none()
            && self
                .slides
                .iter()
                .all(|s| s.status == SlideStatus::Unchanged && !s.reordered)
    }
}
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct PropertyChange {
    pub name: String,
    pub old: Option<String>,
    pub new: Option<String>,
}
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum SlideStatus {
    Added,
    Removed,
    Modified,
    Unchanged,
}
/// Added and removed slides carry no further detail.
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct SlideChanges {
    pub base_slide_id: Option<u32>,
    pub target_slide_id: Option<u32>,
    pub base_index: Option<usize>,
    pub target_index: Option<usize>,
    pub status: SlideStatus,
    /// The slide moved relative to the other paired slides. Slides that only
    /// shift because others were added or removed are not reordered.
    pub reordered: bool,
    pub hidden: Option<ValueChange<bool>>,
    /// Layout names, or layout parts for unnamed layouts.
    pub layout: Option<ValueChange<Option<String>>>,
    pub background_changed: bool,
    /// By shape id; group members are compared as shapes of their own.
    pub shapes: Vec<ShapeChange>,
    pub notes: Option<NotesChange>,
    pub comments: Vec<CommentChange>,
}
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct ShapeChange {
    pub shape_id: u32,
    pub name: String,
    pub change: ShapeDiff,
}
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum ShapeDiff {
    Added,
    Removed,
    MovedResized {
        old: Option<Transform2D>,
        new: Option<Transform2D>,
    },
    /// Paragraphs joined by newlines; SmartArt node texts likewise.
    TextChanged {
        old_text: String,
        new_text: String,
    },
    /// Changed table cells as (row, column), within the shared grid.
    TableChanged {
        rows: ValueChange<usize>,
        cols: ValueChange<usize>,
        cells: Vec<(usize, usize)>,
    },
    ChartChanged {
        old: Box<ChartSummary>,
        new: Box<ChartSummary>,
    },
    /// Names of what changed: name, alt_text, placeholder, style, locks,
    /// geometry, fill, line, effects, text_format, image, crop, media,
    /// connection, child_frame, smartart or content.
    StyleChanged {
        properties: Vec<String>,
    },
}
/// Plain text; a formatting-only change has equal texts.
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct NotesChange {
    pub old_notes: String,
    pub new_notes: String,
}
/// Replies are compared as comments of their own.
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct CommentChange {
    pub id: String,
    pub author: String,
    pub change: CommentDiff,
    pub old_text: Option<String>,
    pub new_text: Option<String>,
}
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum CommentDiff {
    Added,
    Removed,
    Edited,
    Resolved,
    Reopened,
}

/// [compare_decks] condensed; section and theme changes have no field here.
pub fn diff_decks(base: &PptxDeck, target: &PptxDeck) -> Result<DeckDiff> {
    let c = compare_decks(base, target)?;
    let slides = c
        .slides
        .into_iter()
        .filter(|s| s.status != SlideStatus::Unchanged || s.reordered)
        .map(|s| {
            let ids = |f: fn(&ShapeDiff) -> bool| {
                let set: BTreeSet<_> = s
                    .shapes
                    .iter()
                    .filter(|c| f(&c.change))
                    .map(|c| c.shape_id)
                    .collect();
                set.into_iter().collect()
            };
            SlideDiff {
                base_slide_id: s.base_slide_id,
                target_slide_id: s.target_slide_id,
                kind: match s.status {
                    SlideStatus::Added => DiffKind::Added,
                    SlideStatus::Removed => DiffKind::Removed,
                    _ => DiffKind::Changed,
                },
                moved: s.reordered,
                shapes_added: ids(|d| *d == ShapeDiff::Added),
                shapes_removed: ids(|d| *d == ShapeDiff::Removed),
                shapes_changed: ids(|d| !matches!(d, ShapeDiff::Added | ShapeDiff::Removed)),
                notes_changed: s.notes.is_some(),
                comments_changed: !s.comments.is_empty(),
            }
        })
        .collect();
    Ok(DeckDiff {
        slides,
        core_properties_changed: !c.core_properties.is_empty(),
        slide_size_changed: c.slide_size.is_some(),
    })
}

pub fn compare_decks(base: &PptxDeck, target: &PptxDeck) -> Result<DeckChanges> {
    let names = |d: &PptxDeck| d.sections().iter().map(|s| s.name.clone()).collect();
    let mut out = DeckChanges {
        slide_size: change(
            base.summary().slide_size.clone(),
            target.summary().slide_size.clone(),
        ),
        core_properties: core_changes(base.core_properties()?, target.core_properties()?),
        sections: change(names(base), names(target)),
        themes: change(themes(base)?, themes(target)?),
        slides: vec![],
    };
    let (a, b) = (base.slides(), target.slides());
    let pairs = pair_slides(a, b);
    let matched: Vec<_> = pairs.iter().filter_map(|p| Some((p.0?, p.1?))).collect();
    let moved = reordered(&matched.iter().map(|m| m.1).collect::<Vec<_>>());
    for (i, j) in pairs {
        let (x, y) = (i.map(|i| &a[i]), j.map(|j| &b[j]));
        let mut s = SlideChanges {
            base_slide_id: x.map(|s| s.slide_id),
            target_slide_id: y.map(|s| s.slide_id),
            base_index: x.map(|s| s.index),
            target_index: y.map(|s| s.index),
            status: SlideStatus::Added,
            reordered: false,
            hidden: None,
            layout: None,
            background_changed: false,
            shapes: vec![],
            notes: None,
            comments: vec![],
        };
        match (x, y) {
            (Some(x), Some(y)) => {
                s.reordered = matched
                    .iter()
                    .zip(&moved)
                    .any(|(m, moved)| *moved && m.0 == i.unwrap_or_default());
                compare_slide(base, target, x, y, &mut s)?;
            }
            (Some(_), None) => s.status = SlideStatus::Removed,
            _ => {}
        }
        out.slides.push(s);
    }
    out.slides.sort_by_key(|s| {
        (
            s.target_index.or(s.base_index),
            s.target_index.is_some(),
            s.base_index,
        )
    });
    Ok(out)
}

fn core_changes(a: Option<CoreProperties>, b: Option<CoreProperties>) -> Vec<PropertyChange> {
    let fields = |c: Option<CoreProperties>| {
        let c = c.unwrap_or_default();
        [
            ("title", c.title),
            ("subject", c.subject),
            ("creator", c.creator),
            ("keywords", c.keywords),
            ("description", c.description),
            ("last_modified_by", c.last_modified_by),
            ("revision", c.revision),
            ("created", c.created),
            ("modified", c.modified),
            ("category", c.category),
            ("content_status", c.content_status),
        ]
    };
    fields(a)
        .into_iter()
        .zip(fields(b))
        .filter(|(x, y)| x.1 != y.1)
        .map(|((name, old), (_, new))| PropertyChange {
            name: name.into(),
            old,
            new,
        })
        .collect()
}

fn themes(d: &PptxDeck) -> Result<Vec<String>> {
    d.masters()
        .iter()
        .filter_map(|m| m.theme_part.as_deref())
        .map(|p| Ok(Theme::parse(&d.package().read_part_xml_utf8(p)?)?.name))
        .collect()
}

fn words(title: Option<&str>) -> Vec<String> {
    title
        .unwrap_or_default()
        .split_whitespace()
        .map(str::to_lowercase)
        .collect()
}
/// Both untitled, or at least half of the longer title's words shared.
fn similar(a: Option<&str>, b: Option<&str>) -> bool {
    let (a, b) = (words(a), words(b));
    let b: BTreeSet<_> = b.iter().collect();
    let shared = a.iter().collect::<BTreeSet<_>>().intersection(&b).count();
    (a.is_empty() && b.is_empty()) || shared * 2 >= a.len().max(b.len()) && shared > 0
}

/// Index pairs into `a` and `b`; None for an added or removed slide.
fn pair_slides(a: &[SlideInfo], b: &[SlideInfo]) -> Vec<(Option<usize>, Option<usize>)> {
    let mut to: Vec<Option<usize>> = a
        .iter()
        .map(|x| b.iter().position(|y| y.slide_id == x.slide_id))
        .collect();
    let taken = |to: &[Option<usize>], j: usize| to.contains(&Some(j));
    for i in 0..a.len() {
        let title = words(a[i].title.as_deref());
        if to[i].is_some() || title.is_empty() {
            continue;
        }
        to[i] = (0..b.len())
            .filter(|&j| !taken(&to, j) && words(b[j].title.as_deref()) == title)
            .min_by_key(|&j| j.abs_diff(i));
    }
    for i in 0..a.len() {
        if to[i].is_none()
            && i < b.len()
            && !taken(&to, i)
            && similar(a[i].title.as_deref(), b[i].title.as_deref())
        {
            to[i] = Some(i);
        }
    }
    let mut pairs: Vec<_> = to.iter().enumerate().map(|(i, j)| (Some(i), *j)).collect();
    pairs.extend(
        (0..b.len())
            .filter(|&j| !taken(&to, j))
            .map(|j| (None, Some(j))),
    );
    pairs
}

/// For target positions listed in base order: whether each lies outside one
/// longest increasing run, i.e. moved relative to the others.
fn reordered(targets: &[usize]) -> Vec<bool> {
    let mut len = vec![1; targets.len()];
    let mut prev = vec![None; targets.len()];
    for i in 0..targets.len() {
        for j in 0..i {
            if targets[j] < targets[i] && len[j] + 1 > len[i] {
                len[i] = len[j] + 1;
                prev[i] = Some(j);
            }
        }
    }
    let mut moved = vec![true; targets.len()];
    let mut at = (0..targets.len()).max_by_key(|&i| len[i]);
    while let Some(i) = at {
        moved[i] = false;
        at = prev[i];
    }
    moved
}

fn compare_slide(
    base: &PptxDeck,
    target: &PptxDeck,
    x: &SlideInfo,
    y: &SlideInfo,
    s: &mut SlideChanges,
) -> Result<()> {
    s.hidden = change(x.hidden, y.hidden);
    let layout = |s: &SlideInfo| s.layout_name.clone().or(s.layout_part.clone());
    s.layout = change(layout(x), layout(y));
    let background = |d: &PptxDeck, id| -> Result<_> {
        Ok(d.slide_resolved(id)?
            .slide
            .background
            .map(|b| (b.xml, b.effective_color)))
    };
    s.background_changed = background(base, x.slide_id)? != background(target, y.slide_id)?;
    s.shapes = shape_changes(base, target, x.slide_id, y.slide_id)?;
    let notes = |d: &PptxDeck, id| -> Result<TextBody> {
        Ok(d.notes(id)?.map(|n| clean_body(n.body)).unwrap_or_default())
    };
    let (old, new) = (notes(base, x.slide_id)?, notes(target, y.slide_id)?);
    if old != new {
        s.notes = Some(NotesChange {
            old_notes: plain(&old),
            new_notes: plain(&new),
        });
    }
    s.comments = comment_changes(base.comments(x.slide_id)?, target.comments(y.slide_id)?);
    let changed = s.hidden.is_some()
        || s.layout.is_some()
        || s.background_changed
        || !s.shapes.is_empty()
        || s.notes.is_some()
        || !s.comments.is_empty();
    s.status = if changed {
        SlideStatus::Modified
    } else {
        SlideStatus::Unchanged
    };
    Ok(())
}

fn plain(body: &TextBody) -> String {
    body.paragraphs
        .iter()
        .map(|p| {
            p.runs
                .iter()
                .map(|r| if r.line_break { "\n" } else { r.text.as_str() })
                .collect::<String>()
        })
        .collect::<Vec<_>>()
        .join("\n")
}
fn clean_body(mut b: TextBody) -> TextBody {
    b.xml_span = None;
    for p in &mut b.paragraphs {
        p.xml_span = None;
        for r in &mut p.runs {
            r.xml_span = None;
        }
    }
    b
}
/// The shape without byte offsets, relationship ids and part names.
fn clean(mut s: ShapeNode) -> ShapeNode {
    s.xml_span = Default::default();
    match &mut s.kind {
        ShapeKind::Shape { text: Some(t), .. } => **t = clean_body(std::mem::take(&mut **t)),
        ShapeKind::Picture {
            rel_id,
            part_path,
            svg_part_path,
            ..
        } => {
            rel_id.clear();
            part_path.clear();
            *svg_part_path = None;
        }
        ShapeKind::GraphicFrame(GraphicFrameKind::Table(t)) => {
            for c in t.rows.iter_mut().flat_map(|r| &mut r.cells) {
                c.text = clean_body(std::mem::take(&mut c.text));
            }
        }
        ShapeKind::GraphicFrame(GraphicFrameKind::Chart(c)) => {
            c.rel_id.clear();
            c.part_path.clear();
            c.workbook_part = None;
        }
        ShapeKind::GraphicFrame(GraphicFrameKind::SmartArt {
            rel_ids,
            fallback_drawing,
            fallback_shapes,
            ..
        }) => {
            rel_ids.clear();
            *fallback_drawing = None;
            *fallback_shapes = std::mem::take(fallback_shapes)
                .into_iter()
                .map(clean)
                .collect();
        }
        ShapeKind::GraphicFrame(GraphicFrameKind::Ole(o)) => {
            o.preview_pic = o.preview_pic.take().map(|p| Box::new(clean(*p)));
        }
        _ => {}
    }
    s
}
fn flatten(shapes: Vec<ShapeNode>, out: &mut BTreeMap<u32, ShapeNode>) {
    for mut s in shapes {
        if let ShapeKind::Group { children, .. } = &mut s.kind {
            flatten(std::mem::take(children), out);
        }
        out.insert(s.id, s);
    }
}
fn shapes(d: &PptxDeck, id: u32) -> Result<BTreeMap<u32, ShapeNode>> {
    let mut out = BTreeMap::new();
    flatten(d.shapes(id)?, &mut out);
    Ok(out)
}
fn text(s: &ShapeNode) -> Option<String> {
    match &s.kind {
        ShapeKind::Shape { text, .. } => Some(text.as_deref().map(plain).unwrap_or_default()),
        ShapeKind::GraphicFrame(GraphicFrameKind::SmartArt { nodes, .. }) => Some(
            nodes
                .iter()
                .map(|n| n.text.as_str())
                .collect::<Vec<_>>()
                .join("\n"),
        ),
        _ => None,
    }
}

fn shape_changes(base: &PptxDeck, target: &PptxDeck, x: u32, y: u32) -> Result<Vec<ShapeChange>> {
    let (old, new) = (shapes(base, x)?, shapes(target, y)?);
    let mut out = vec![];
    let ids: BTreeSet<_> = old.keys().chain(new.keys()).copied().collect();
    for id in ids {
        let mut push = |name: &str, change| {
            out.push(ShapeChange {
                shape_id: id,
                name: name.into(),
                change,
            })
        };
        let (a, b) = match (old.get(&id), new.get(&id)) {
            (Some(a), Some(b)) => (a, b),
            (Some(a), None) => {
                push(&a.name, ShapeDiff::Removed);
                continue;
            }
            (None, Some(b)) => {
                push(&b.name, ShapeDiff::Added);
                continue;
            }
            (None, None) => continue,
        };
        let image = |d: &PptxDeck, s: &ShapeNode| -> Result<_> {
            let ShapeKind::Picture {
                part_path,
                svg_part_path,
                ..
            } = &s.kind
            else {
                return Ok(vec![]);
            };
            let read = |p: &str| d.package().read_part(p).unwrap_or_default();
            Ok(vec![
                read(part_path),
                svg_part_path.as_deref().map(read).unwrap_or_default(),
            ])
        };
        let image_changed = image(base, a)? != image(target, b)?;
        let (a, b) = (clean(a.clone()), clean(b.clone()));
        if a.effective_xfrm != b.effective_xfrm || a.raw_xfrm != b.raw_xfrm {
            push(
                &b.name,
                ShapeDiff::MovedResized {
                    old: a.effective_xfrm.or(a.raw_xfrm),
                    new: b.effective_xfrm.or(b.raw_xfrm),
                },
            );
        }
        let (old_text, new_text) = (text(&a), text(&b));
        if let (Some(old_text), Some(new_text)) = (&old_text, &new_text) {
            if old_text != new_text {
                push(
                    &b.name,
                    ShapeDiff::TextChanged {
                        old_text: old_text.clone(),
                        new_text: new_text.clone(),
                    },
                );
            }
        }
        use GraphicFrameKind::{Chart, Table};
        match (&a.kind, &b.kind) {
            (ShapeKind::GraphicFrame(Table(t)), ShapeKind::GraphicFrame(Table(u))) if t != u => {
                let size = |t: &crate::TableData| (t.rows.len(), t.cols_emu.len());
                let ((r1, c1), (r2, c2)) = (size(t), size(u));
                let cells = (0..r1.min(r2))
                    .flat_map(|r| (0..c1.min(c2)).map(move |c| (r, c)))
                    .filter(|&(r, c)| t.rows[r].cells.get(c) != u.rows[r].cells.get(c))
                    .collect();
                push(
                    &b.name,
                    ShapeDiff::TableChanged {
                        rows: ValueChange { old: r1, new: r2 },
                        cols: ValueChange { old: c1, new: c2 },
                        cells,
                    },
                );
            }
            (ShapeKind::GraphicFrame(Chart(c)), ShapeKind::GraphicFrame(Chart(d))) if c != d => {
                let (old, new) = (old.get(&id), new.get(&id));
                let summary = |s: Option<&ShapeNode>| match s.map(|s| &s.kind) {
                    Some(ShapeKind::GraphicFrame(Chart(c))) => c.clone(),
                    _ => Box::default(),
                };
                push(
                    &b.name,
                    ShapeDiff::ChartChanged {
                        old: summary(old),
                        new: summary(new),
                    },
                );
            }
            _ => {}
        }
        let properties = style_changes(&a, &b, image_changed, old_text == new_text);
        if !properties.is_empty() {
            push(&b.name, ShapeDiff::StyleChanged { properties });
        }
    }
    Ok(out)
}

fn style_changes(a: &ShapeNode, b: &ShapeNode, image: bool, same_text: bool) -> Vec<String> {
    let mut out = vec![];
    let mut check = |name: &str, changed: bool| {
        if changed {
            out.push(name.to_owned())
        }
    };
    check("name", a.name != b.name);
    check(
        "alt_text",
        (&a.alt_title, &a.alt_desc) != (&b.alt_title, &b.alt_desc),
    );
    check("placeholder", a.placeholder != b.placeholder);
    check("style", a.style != b.style);
    check("locks", a.locks != b.locks);
    use ShapeKind::*;
    match (&a.kind, &b.kind) {
        (
            Shape {
                geom,
                fill,
                line,
                effects,
                text,
            },
            Shape {
                geom: g,
                fill: f,
                line: l,
                effects: e,
                text: t,
            },
        ) => {
            check("geometry", geom != g);
            check("fill", fill != f);
            check("line", line != l);
            check("effects", effects != e);
            check("text_format", same_text && text != t);
        }
        (
            Picture {
                crop,
                geom,
                line,
                effects,
                media,
                ..
            },
            Picture {
                crop: c,
                geom: g,
                line: l,
                effects: e,
                media: m,
                ..
            },
        ) => {
            check("image", image);
            check("crop", crop != c);
            check("geometry", geom != g);
            check("line", line != l);
            check("effects", effects != e);
            check("media", media != m);
        }
        (
            Connector {
                geom,
                line,
                start_cxn,
                end_cxn,
            },
            Connector {
                geom: g,
                line: l,
                start_cxn: s,
                end_cxn: e,
            },
        ) => {
            check("geometry", geom != g);
            check("line", line != l);
            check("connection", (start_cxn, end_cxn) != (s, e));
        }
        (Group { child_frame, .. }, Group { child_frame: c, .. }) => {
            check("child_frame", child_frame != c)
        }
        (GraphicFrame(GraphicFrameKind::Table(_)), GraphicFrame(GraphicFrameKind::Table(_)))
        | (GraphicFrame(GraphicFrameKind::Chart(_)), GraphicFrame(GraphicFrameKind::Chart(_))) => {}
        (
            GraphicFrame(GraphicFrameKind::SmartArt {
                nodes,
                fallback_shapes,
                ..
            }),
            GraphicFrame(GraphicFrameKind::SmartArt {
                nodes: n,
                fallback_shapes: f,
                ..
            }),
        ) => check(
            "smartart",
            (same_text && nodes != n) || fallback_shapes != f,
        ),
        (x, y) => check("content", x != y),
    }
    out
}

fn comment_changes(old: Vec<CommentEntry>, new: Vec<CommentEntry>) -> Vec<CommentChange> {
    fn flat(list: Vec<CommentEntry>, out: &mut BTreeMap<String, CommentEntry>) {
        for mut c in list {
            flat(std::mem::take(&mut c.replies), out);
            out.insert(c.id.clone(), c);
        }
    }
    let (mut a, mut b) = (BTreeMap::new(), BTreeMap::new());
    flat(old, &mut a);
    flat(new, &mut b);
    let ids: BTreeSet<_> = a.keys().chain(b.keys()).cloned().collect();
    let mut out = vec![];
    for id in ids {
        let (x, y) = (a.get(&id), b.get(&id));
        let mut push = |change, c: &CommentEntry| {
            out.push(CommentChange {
                id: id.clone(),
                author: c.author.clone(),
                change,
                old_text: x.map(|c| c.text.clone()),
                new_text: y.map(|c| c.text.clone()),
            })
        };
        match (x, y) {
            (Some(x), Some(y)) => {
                if x.text != y.text {
                    push(CommentDiff::Edited, y);
                }
                if x.resolved.unwrap_or_default() != y.resolved.unwrap_or_default() {
                    let kind = if y.resolved == Some(true) {
                        CommentDiff::Resolved
                    } else {
                        CommentDiff::Reopened
                    };
                    push(kind, y);
                }
            }
            (Some(x), None) => push(CommentDiff::Removed, x),
            (None, Some(y)) => push(CommentDiff::Added, y),
            (None, None) => {}
        }
    }
    out
}
