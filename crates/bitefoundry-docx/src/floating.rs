//! Floating drawings (<wp:anchor>) and text box edits of the main part.
//!
//! Neither takes part in paragraph addressing: the body reader passes over <w:drawing>,
//! <w:pict> and <mc:AlternateContent> as before, so text box text never shows up as body text.
//! Each anchor and text box gets a path under the body or table-cell paragraph that holds it:
//! /body/p[2]/anchor[1], /body/p[2]/txbx[1]. One in a paragraph that has no path of its own (in
//! a block-level content control, or in another text box) is not reported.
//!
//! Word writes a text box twice, as DrawingML in <mc:Choice> and as VML in <mc:Fallback>. The
//! pair is one text box here: it is read from the choice, and an edit rewrites both.

use crate::edit::{self, canonical, invalid, splice, Batch, DRAWING_MAIN, WP};
use crate::fields::run_xml;
use crate::page_setup::children;
use crate::reader::{
    attr, decode_ref, hex_color, internal_targets, next, xml_reader, Mark, Ns, Tracker, MC_NS,
};
use crate::types::{
    DocEdit, DocxError, FloatingAnchor, FloatingWrap, TextboxBranch, TextboxItem, WrapSide,
};
use bitefoundry_opc::{strip_utf8_bom, OpcPackage};
use quick_xml::events::{BytesStart, Event};
use std::ops::Range;

/// The VML color names Word writes instead of a hex value.
const NAMED: [(&str, &str); 16] = [
    ("black", "000000"),
    ("silver", "C0C0C0"),
    ("gray", "808080"),
    ("white", "FFFFFF"),
    ("maroon", "800000"),
    ("red", "FF0000"),
    ("purple", "800080"),
    ("fuchsia", "FF00FF"),
    ("green", "008000"),
    ("lime", "00FF00"),
    ("olive", "808000"),
    ("yellow", "FFFF00"),
    ("navy", "000080"),
    ("blue", "0000FF"),
    ("teal", "008080"),
    ("aqua", "00FFFF"),
];

/// RRGGBB from a VML color: #rrggbb, #rgb or a name, with a palette note such as [3212] after it.
fn vml_color(value: &str) -> Option<String> {
    let token = value.split_whitespace().next()?;
    match token.strip_prefix('#') {
        Some(hex) if hex.len() == 3 => {
            hex_color(&hex.chars().flat_map(|c| [c, c]).collect::<String>())
        }
        Some(hex) => hex_color(hex),
        None => {
            let named = NAMED.iter().find(|n| n.0.eq_ignore_ascii_case(token));
            named.map(|n| n.1.to_string()).or_else(|| hex_color(token))
        }
    }
}

/// One <w:txbxContent>: the whole element, what is between its tags, and its paragraphs' text.
#[derive(Clone)]
struct Content {
    range: Range<usize>,
    inner: Range<usize>,
    paragraphs: Vec<String>,
}

/// A text box with the content of each branch it is written in.
struct RawBox {
    item: TextboxItem,
    choice: Option<Content>,
    fallback: Option<Content>,
    choice_shape: Option<Range<usize>>,
    fallback_shape: Option<Range<usize>>,
    /// The outermost AlternateContent, drawing or pict, if all its shapes belong to this box.
    sole_container: Option<Range<usize>>,
}

struct Container {
    depth: usize,
    start: usize,
    first_box: usize,
    shapes: usize,
}

struct Shape {
    depth: usize,
    start: usize,
    owner: Option<(usize, bool)>,
}

/// The open paragraph that has a path.
struct Para {
    path: String,
    depth: usize,
    anchors: usize,
    boxes: usize,
    /// <w:drawing> elements so far that the body reader counts too
    drawings: usize,
    /// what the open drawing counts as
    drawing: usize,
}

/// The outermost open <mc:AlternateContent>.
struct Group {
    depth: usize,
    has_choice: bool,
    /// index of the first text box of this group
    first: usize,
    /// fallback text boxes seen so far
    fallbacks: usize,
}

/// An open <wp:posOffset> or <wp:align>: depth, vertical, is an alignment, text so far.
type Grab = (usize, bool, bool, String);

#[derive(Default)]
struct Walk {
    tracker: Tracker,
    /// local names of the open elements, whatever their namespace
    names: Vec<String>,
    para: Option<Para>,
    group: Option<Group>,
    containers: Vec<Container>,
    shape: Option<Shape>,
    /// the open direct branch of the group: depth, is the fallback
    branch: Option<(usize, bool)>,
    /// depths of the open <w:txbxContent> elements
    txbx: Vec<usize>,
    /// the text box whose content is open: index, is its second (fallback / VML) branch
    cur: Option<(usize, bool)>,
    /// depth of the open <w:t> of that content
    text: Option<usize>,
    /// the open anchor: depth, index
    anchor: Option<(usize, usize)>,
    grab: Option<Grab>,
    /// fill and outline color of the shape being read
    fill: Option<String>,
    line: Option<String>,
    boxes: Vec<RawBox>,
    anchors: Vec<FloatingAnchor>,
}

impl Walk {
    fn content_mut(&mut self) -> Option<&mut Content> {
        let (i, second) = self.cur?;
        let b = self.boxes.get_mut(i)?;
        match second {
            true => b.fallback.as_mut(),
            false => b.choice.as_mut(),
        }
    }

    fn push_str(&mut self, text: &str) {
        if let Some(p) = self.content_mut().and_then(|c| c.paragraphs.last_mut()) {
            p.push_str(text);
        }
    }

    fn chars(&mut self, text: &str) {
        match self.grab.as_mut() {
            Some(grab) => grab.3.push_str(text),
            None if self.text.is_some() => self.push_str(text),
            None => {}
        }
    }

    fn start(&mut self, ns: Ns, e: &BytesStart, span: Range<usize>, empty: bool) {
        let name = e.local_name().as_ref().to_string();
        let wml = if ns == Ns::W { name.as_str() } else { "" };
        if let Mark::Para(path) = self.tracker.open(ns, wml) {
            self.para = Some(Para {
                path,
                depth: self.tracker.depth,
                anchors: 0,
                boxes: 0,
                drawings: 0,
                drawing: 0,
            });
        }
        let depth = self.tracker.depth;
        let parent = self.names.last().cloned().unwrap_or_default();
        let in_fallback = self.branch.is_some_and(|b| b.1);
        // not inside a text box
        let outside = self.txbx.is_empty();
        if outside && self.para.is_some() {
            self.start_shape(ns, &name, depth, span.start);
        }
        match (ns, name.as_str()) {
            (Ns::Mc, "AlternateContent") if self.group.is_none() && outside => {
                self.group = Some(Group {
                    depth,
                    has_choice: false,
                    first: self.boxes.len(),
                    fallbacks: 0,
                });
            }
            (Ns::Mc, "Choice" | "Fallback") if outside => {
                if let Some(g) = self.group.as_mut().filter(|g| g.depth + 1 == depth) {
                    let fallback = name == "Fallback";
                    g.has_choice |= !fallback;
                    self.branch = Some((depth, fallback));
                }
            }
            (Ns::W, "drawing") if outside && !in_fallback => {
                (self.fill, self.line) = (None, None);
                if let Some(p) = self.para.as_mut() {
                    p.drawing = p.drawings;
                    p.drawings += usize::from(self.group.is_none());
                }
            }
            (Ns::W, "pict") | (Ns::Other, "wsp") if outside => {
                (self.fill, self.line) = (None, None)
            }
            (Ns::Other, "anchor")
                if parent == "drawing" && outside && !in_fallback && self.anchor.is_none() =>
            {
                self.open_anchor(e, depth);
            }
            (Ns::W, "txbxContent") => {
                if outside {
                    self.open_box(parent == "txbx", span.clone());
                    if let Some(shape) = &mut self.shape {
                        shape.owner = self.cur;
                    }
                }
                self.txbx.push(depth);
            }
            (Ns::W, "p") if self.txbx.len() == 1 => {
                if let Some(c) = self.content_mut() {
                    c.paragraphs.push(String::new());
                }
            }
            (Ns::W, "t") if self.txbx.len() == 1 && parent == "r" => self.text = Some(depth),
            (Ns::W, "tab") if self.txbx.len() == 1 && parent == "r" => self.push_str("\t"),
            (Ns::W, "br" | "cr") if self.txbx.len() == 1 && parent == "r" => self.push_str("\n"),
            _ => {}
        }
        if outside && ns == Ns::Other {
            self.shape_colors(&name, e);
        }
        self.anchor_part(&name, &parent, e, depth);
        self.names.push(name);
        if empty {
            self.end(span.end..span.end);
        }
    }

    fn start_shape(&mut self, ns: Ns, name: &str, depth: usize, start: usize) {
        if matches!(
            (ns, name),
            (Ns::Mc, "AlternateContent") | (Ns::W, "drawing" | "pict")
        ) {
            self.containers.push(Container {
                depth,
                start,
                first_box: self.boxes.len(),
                shapes: 0,
            });
        } else if self.shape.is_none()
            && ns == Ns::Other
            && matches!(
                name,
                "wsp"
                    | "sp"
                    | "pic"
                    | "graphicFrame"
                    | "cxnSp"
                    | "chart"
                    | "blip"
                    | "shape"
                    | "rect"
                    | "roundrect"
                    | "oval"
                    | "line"
                    | "polyline"
                    | "curve"
                    | "arc"
                    | "image"
                    | "imagedata"
            )
        {
            self.shape = Some(Shape {
                depth,
                start,
                owner: None,
            });
            for container in &mut self.containers {
                container.shapes += 1;
            }
        }
    }

    fn end_shape(&mut self, depth: usize, end: usize) {
        if let Some(shape) = self.shape.take_if(|s| s.depth == depth) {
            if let Some((i, fallback)) = shape.owner {
                let b = &mut self.boxes[i];
                let slot = if fallback {
                    &mut b.fallback_shape
                } else {
                    &mut b.choice_shape
                };
                *slot = Some(shape.start..end);
            }
        }
        let Some(c) = self.containers.pop_if(|c| c.depth == depth) else {
            return;
        };
        // Even a drawing whose payload is unknown occupies a slot in a shared group.
        if c.shapes == 0 {
            for outer in &mut self.containers {
                outer.shapes += 1;
            }
        } else if self.containers.is_empty() {
            if let [b] = &mut self.boxes[c.first_box..] {
                let owned =
                    usize::from(b.choice_shape.is_some()) + usize::from(b.fallback_shape.is_some());
                if owned == c.shapes {
                    b.sole_container = Some(c.start..end);
                }
            }
        }
    }

    /// Fill and outline of a DrawingML shape (<wps:spPr>) or a VML one (fillcolor, strokecolor).
    fn shape_colors(&mut self, name: &str, e: &BytesStart) {
        let n = self.names.len();
        let up = |i: usize| n.checked_sub(i).map_or("", |at| self.names[at].as_str());
        if name == "srgbClr" && up(1) == "solidFill" {
            let outline = match (up(2), up(3)) {
                ("spPr", _) => false,
                ("ln", "spPr") => true,
                _ => return,
            };
            let color = attr(e, "val").and_then(|v| hex_color(&v));
            match outline {
                true => self.line = color,
                false => self.fill = color,
            }
        } else if self.names.iter().any(|n| n == "pict") {
            let off = |name: &str| matches!(attr(e, name).as_deref(), Some("f" | "false"));
            if let Some(color) = attr(e, "fillcolor") {
                self.fill = vml_color(&color);
            }
            if let Some(color) = attr(e, "strokecolor") {
                self.line = vml_color(&color);
            }
            if off("filled") {
                self.fill = None;
            }
            if off("stroked") {
                self.line = None;
            }
        }
    }

    fn open_anchor(&mut self, e: &BytesStart, depth: usize) {
        let Some(para) = self.para.as_mut() else {
            return;
        };
        para.anchors += 1;
        let emu = |name: &str| attr(e, name).and_then(|v| v.parse().ok()).unwrap_or(0);
        self.anchor = Some((depth, self.anchors.len()));
        self.anchors.push(FloatingAnchor {
            target: format!("{}/anchor[{}]", para.path, para.anchors),
            anchor_path: para.path.clone(),
            drawing_index: para.drawing,
            behind_doc: matches!(attr(e, "behindDoc").as_deref(), Some("1" | "true")),
            relative_h: String::new(),
            pos_h_emu: 0,
            align_h: None,
            relative_v: String::new(),
            pos_v_emu: 0,
            align_v: None,
            width_emu: 0,
            height_emu: 0,
            dist_t_emu: emu("distT"),
            dist_b_emu: emu("distB"),
            dist_l_emu: emu("distL"),
            dist_r_emu: emu("distR"),
            wrap: FloatingWrap::None,
            image_rel_id: None,
            image_part_path: None,
            textbox_target: None,
        });
    }

    /// What an element inside the open anchor says about it.
    fn anchor_part(&mut self, name: &str, parent: &str, e: &BytesStart, depth: usize) {
        let Some((at, i)) = self.anchor else {
            return;
        };
        let a = &mut self.anchors[i];
        let side = |name: &str| attr(e, name).and_then(|v| v.parse().ok()).unwrap_or(0);
        match (depth - at, parent, name) {
            (1, _, "positionH") => a.relative_h = attr(e, "relativeFrom").unwrap_or_default(),
            (1, _, "positionV") => a.relative_v = attr(e, "relativeFrom").unwrap_or_default(),
            (1, _, "extent") => (a.width_emu, a.height_emu) = (side("cx"), side("cy")),
            (1, _, "wrapNone") => a.wrap = FloatingWrap::None,
            (1, _, "wrapTopAndBottom") => a.wrap = FloatingWrap::TopAndBottom,
            (1, _, "wrapSquare" | "wrapTight" | "wrapThrough") => {
                let side = match attr(e, "wrapText").as_deref() {
                    Some("left") => WrapSide::Left,
                    Some("right") => WrapSide::Right,
                    Some("largest") => WrapSide::Largest,
                    _ => WrapSide::BothSides,
                };
                a.wrap = match name {
                    "wrapTight" => FloatingWrap::Tight { side },
                    "wrapThrough" => FloatingWrap::Through { side },
                    _ => FloatingWrap::Square { side },
                };
            }
            (1, _, other) if other.starts_with("wrap") => {
                a.wrap = FloatingWrap::Other(other.to_string());
            }
            (2, "positionH" | "positionV", "posOffset" | "align") => {
                self.grab = Some((depth, parent == "positionV", name == "align", String::new()));
            }
            (_, _, "blip") if a.image_rel_id.is_none() && self.txbx.is_empty() => {
                a.image_rel_id = attr(e, "embed");
            }
            _ => {}
        }
    }

    /// Records the <w:txbxContent> at span, which is not inside another text box. dml says it
    /// is the content of a DrawingML shape rather than a VML one.
    fn open_box(&mut self, dml: bool, span: Range<usize>) {
        let Some(para) = self.para.as_mut() else {
            return;
        };
        let content = Content {
            range: span.clone(),
            inner: span.end..span.end,
            paragraphs: Vec::new(),
        };
        let second = self.branch.map_or(!dml, |b| b.1);
        if let Some(g) = self.group.as_mut().filter(|g| second && g.has_choice) {
            // the fallback copy of a text box of the choice; one the choice does not show is
            // not on the page
            let at = g.first + g.fallbacks;
            g.fallbacks += 1;
            if let Some(b) = self.boxes.get_mut(at) {
                b.fallback = Some(content);
                b.item.has_fallback = true;
                b.item.fill_color = b.item.fill_color.take().or(self.fill.clone());
                b.item.border_color = b.item.border_color.take().or(self.line.clone());
                self.cur = Some((at, true));
            }
            return;
        }
        para.boxes += 1;
        let target = format!("{}/txbx[{}]", para.path, para.boxes);
        if let Some((_, i)) = self.anchor.filter(|_| !second) {
            self.anchors[i]
                .textbox_target
                .get_or_insert_with(|| target.clone());
        }
        self.cur = Some((self.boxes.len(), second));
        self.boxes.push(RawBox {
            item: TextboxItem {
                target,
                anchor_path: para.path.clone(),
                has_choice: !second,
                has_fallback: second,
                active_branch: match second {
                    true => TextboxBranch::Fallback,
                    false => TextboxBranch::Choice,
                },
                paragraphs: Vec::new(),
                fill_color: self.fill.clone(),
                border_color: self.line.clone(),
            },
            choice: (!second).then(|| content.clone()),
            fallback: second.then_some(content),
            choice_shape: None,
            fallback_shape: None,
            sole_container: None,
        });
    }

    /// tag is the end tag (empty for an element with none).
    fn end(&mut self, tag: Range<usize>) {
        let depth = self.tracker.depth;
        self.end_shape(depth, tag.end);
        self.text.take_if(|d| *d == depth);
        if let Some((_, vertical, align, text)) = self.grab.take_if(|g| g.0 == depth) {
            if let Some((_, i)) = self.anchor {
                let (a, text) = (&mut self.anchors[i], text.trim());
                match (vertical, align) {
                    (false, false) => a.pos_h_emu = text.parse().unwrap_or(0),
                    (true, false) => a.pos_v_emu = text.parse().unwrap_or(0),
                    (false, true) => a.align_h = Some(text.to_string()),
                    (true, true) => a.align_v = Some(text.to_string()),
                }
            }
        }
        if let Some((_, i)) = self.anchor.take_if(|a| a.0 == depth) {
            let a = &mut self.anchors[i];
            // Retain the existing image readback contract; text boxes expose the editable wraps.
            match (&a.wrap, a.textbox_target.is_some()) {
                (FloatingWrap::None, true) if a.behind_doc => a.wrap = FloatingWrap::BehindText,
                (FloatingWrap::Tight { .. }, false) => {
                    a.wrap = FloatingWrap::Other("wrapTight".into())
                }
                (FloatingWrap::Through { .. }, false) => {
                    a.wrap = FloatingWrap::Other("wrapThrough".into())
                }
                _ => {}
            }
        }
        if self.txbx.pop_if(|d| *d == depth).is_some() && self.txbx.is_empty() {
            if let Some(c) = self.content_mut() {
                c.range.end = tag.end;
                c.inner.end = tag.start;
            }
            self.cur = None;
        }
        self.branch.take_if(|b| b.0 == depth);
        self.group.take_if(|g| g.depth == depth);
        self.para.take_if(|p| p.depth == depth);
        self.names.pop();
        self.tracker.close();
    }
}

/// Every floating anchor and text box of the main part xml, in document order.
fn scan(xml: &str, part: &str) -> Result<(Vec<FloatingAnchor>, Vec<RawBox>), DocxError> {
    let mut reader = xml_reader(xml);
    let mut walk = Walk::default();
    loop {
        let start = reader.buffer_position() as usize;
        let (ns, event) = next(&mut reader, part)?;
        let end = reader.buffer_position() as usize;
        match &event {
            Event::Start(e) | Event::Empty(e) => {
                walk.start(ns, e, start..end, matches!(event, Event::Empty(_)));
            }
            Event::End(_) => walk.end(start..end),
            Event::Text(t) => walk.chars(&t.xml10_content()),
            Event::CData(t) => walk.chars(&t.xml10_content()),
            Event::GeneralRef(r) => walk.chars(decode_ref(r, part)?.encode_utf8(&mut [0; 4])),
            Event::Eof => break,
            _ => {}
        }
    }
    for b in &mut walk.boxes {
        // the choice is what a current Word shows; the fallback only stands in for it
        let shown = b.choice.as_ref().or(b.fallback.as_ref());
        b.item.paragraphs = shown.map(|c| c.paragraphs.clone()).unwrap_or_default();
    }
    Ok((walk.anchors, walk.boxes))
}

/// The floating anchors and text boxes of the main part, as [crate::DocxDocument::floating_anchors]
/// and [crate::DocxDocument::textboxes] report them.
pub(crate) fn parse_floating_and_textboxes(
    package: &OpcPackage,
    main_part: &str,
    main_xml: &str,
) -> Result<(Vec<FloatingAnchor>, Vec<TextboxItem>), DocxError> {
    // quick-xml drops a leading BOM silently, so offsets are relative to the text after it
    let xml = &main_xml[strip_utf8_bom(main_xml.as_bytes()).1..];
    let (mut anchors, boxes) = scan(xml, main_part)?;
    if anchors.iter().any(|a| a.image_rel_id.is_some()) {
        let rels = internal_targets(package, main_part)?;
        for a in &mut anchors {
            a.image_part_path = a.image_rel_id.as_ref().and_then(|id| rels.get(id).cloned());
        }
    }
    Ok((anchors, boxes.into_iter().map(|b| b.item).collect()))
}

/// The source of the first direct child of the element at range that is called name.
fn child<'x>(
    xml: &'x str,
    part: &str,
    range: &Range<usize>,
    name: &str,
) -> Result<Option<(Range<usize>, &'x str)>, DocxError> {
    let kids = children(&xml[range.clone()], part)?;
    let found = kids.into_iter().find(|k| k.name == name);
    Ok(found.map(|k| {
        let at = k.range.start + range.start..k.range.end + range.start;
        (at.clone(), &xml[at])
    }))
}

/// The splice that makes paragraphs the whole content of c. Each new paragraph takes the
/// <w:pPr> of the first paragraph there was and the <w:rPr> of that paragraph's first run.
fn rewrite(
    xml: &str,
    part: &str,
    c: &Content,
    paragraphs: &[String],
) -> Result<(Range<usize>, String), DocxError> {
    let (mut ppr, mut rpr) = ("", "");
    if let Some((first, _)) = child(xml, part, &c.range, "p")? {
        ppr = child(xml, part, &first, "pPr")?.map_or("", |k| k.1);
        if let Some((run, _)) = child(xml, part, &first, "r")? {
            rpr = child(xml, part, &run, "rPr")?.map_or("", |k| k.1);
        }
    }
    let body = paragraphs_xml(paragraphs, ppr, rpr);
    Ok(match xml[c.range.clone()].strip_suffix("/>") {
        Some(open) => {
            let name = open[1..].split_whitespace().next().unwrap_or_default();
            (
                c.range.clone(),
                format!("{}>{body}</{name}>", open.trim_end()),
            )
        }
        None => (c.inner.clone(), body),
    })
}

fn paragraphs_xml(paragraphs: &[String], ppr: &str, rpr: &str) -> String {
    let blank = [String::new()];
    let texts = if paragraphs.is_empty() {
        &blank[..]
    } else {
        paragraphs
    };
    texts
        .iter()
        .map(|text| format!("<w:p>{ppr}{}</w:p>", run_xml(rpr, text)))
        .collect()
}

/// Makes paragraphs the text of the text box at target, on the main part as xml has it: in
/// both branches of a paired text box, and nowhere outside its <w:txbxContent>.
pub(crate) fn apply_set_textbox_text(
    batch: &Batch<'_>,
    xml: &str,
    target: &str,
    paragraphs: &[String],
) -> Result<String, DocxError> {
    let (_, boxes) = scan(xml, batch.main)?;
    let wanted = target.trim();
    let Some(b) = boxes.iter().find(|b| b.item.target == wanted) else {
        return Err(DocxError::TargetNotFound(format!("text box {wanted}")));
    };
    let mut edits = Vec::new();
    for c in [&b.choice, &b.fallback].into_iter().flatten() {
        edits.push(rewrite(xml, batch.main, c, paragraphs)?);
    }
    Ok(splice(xml, edits))
}

fn wrap_xml(wrap: &FloatingWrap) -> String {
    let side = match wrap {
        FloatingWrap::None | FloatingWrap::BehindText => return "<wp:wrapNone/>".into(),
        FloatingWrap::TopAndBottom => return "<wp:wrapTopAndBottom/>".into(),
        FloatingWrap::Square { side }
        | FloatingWrap::Tight { side }
        | FloatingWrap::Through { side } => side,
        FloatingWrap::Other(_) => unreachable!("validated text box wrap"),
    };
    let side = match side {
        WrapSide::BothSides => "bothSides",
        WrapSide::Left => "left",
        WrapSide::Right => "right",
        WrapSide::Largest => "largest",
    };
    if matches!(wrap, FloatingWrap::Square { .. }) {
        return format!(r#"<wp:wrapSquare wrapText="{side}"/>"#);
    }
    let tag = if matches!(wrap, FloatingWrap::Tight { .. }) {
        "wrapTight"
    } else {
        "wrapThrough"
    };
    format!(
        r#"<wp:{tag} wrapText="{side}"><wp:wrapPolygon edited="0"><wp:start x="0" y="0"/><wp:lineTo x="0" y="21600"/><wp:lineTo x="21600" y="21600"/><wp:lineTo x="21600" y="0"/><wp:lineTo x="0" y="0"/></wp:wrapPolygon></wp:{tag}>"#
    )
}

pub(crate) fn apply_insert_textbox(
    batch: &mut Batch<'_>,
    xml: &str,
    edit: &DocEdit,
) -> Result<String, DocxError> {
    let DocEdit::InsertTextbox {
        path,
        paragraphs,
        width_emu: w,
        height_emu: h,
        x_emu: x,
        y_emu: y,
        wrap,
        fill_color,
        border_color,
    } = edit
    else {
        unreachable!()
    };
    let found = edit::scan(xml, batch.main, batch.root, None)?;
    let block = &found.blocks[found.index(&canonical(path)?)?];
    if !block.para {
        return invalid(format!("{path} is not a paragraph"));
    }
    crate::sdt::guard_block_edit(xml, batch.main, batch.root, &block.path, &block.span)?;
    let id = batch.alloc_docpr_id()?;
    let behind = u8::from(matches!(wrap, FloatingWrap::BehindText));
    let wrap = wrap_xml(wrap);
    let color = |c: &str| {
        format!(
            r#"<a:solidFill><a:srgbClr val="{}"/></a:solidFill>"#,
            c.trim_start_matches('#').to_ascii_uppercase()
        )
    };
    let fill = fill_color.as_deref().map(color).unwrap_or_default();
    let line = border_color
        .as_deref()
        .map(|c| format!("<a:ln>{}</a:ln>", color(c)))
        .unwrap_or_default();
    let paras = paragraphs_xml(paragraphs, "", "");
    const WPS: &str = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
    let run = format!(
        "<w:r><mc:AlternateContent xmlns:mc=\"{MC_NS}\" xmlns:wps=\"{WPS}\">\
         <mc:Choice Requires=\"wps\"><w:drawing>\
         <wp:anchor xmlns:wp=\"{WP}\" xmlns:a=\"{DRAWING_MAIN}\" distT=\"0\" distB=\"0\" distL=\"114300\" distR=\"114300\" \
         simplePos=\"0\" relativeHeight=\"251658240\" behindDoc=\"{behind}\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\">\
         <wp:simplePos x=\"0\" y=\"0\"/>\
         <wp:positionH relativeFrom=\"column\"><wp:posOffset>{x}</wp:posOffset></wp:positionH>\
         <wp:positionV relativeFrom=\"paragraph\"><wp:posOffset>{y}</wp:posOffset></wp:positionV>\
         <wp:extent cx=\"{w}\" cy=\"{h}\"/><wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/>{wrap}\
         <wp:docPr id=\"{id}\" name=\"Text Box {id}\"/><wp:cNvGraphicFramePr/>\
         <a:graphic><a:graphicData uri=\"{WPS}\"><wps:wsp><wps:cNvSpPr txBox=\"1\"/>\
         <wps:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{w}\" cy=\"{h}\"/></a:xfrm>\
         <a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>{fill}{line}</wps:spPr>\
         <wps:txbx><w:txbxContent>{paras}</w:txbxContent></wps:txbx>\
         <wps:bodyPr rot=\"0\" vert=\"horz\" wrap=\"square\" lIns=\"91440\" tIns=\"45720\" rIns=\"91440\" bIns=\"45720\" anchor=\"t\" anchorCtr=\"0\">\
         <a:spAutoFit/></wps:bodyPr></wps:wsp></a:graphicData></a:graphic></wp:anchor>\
         </w:drawing></mc:Choice></mc:AlternateContent></w:r>"
    );
    let out = splice(xml, vec![block.append(xml, run)]);
    let (_, boxes) = scan(&out, batch.main)?;
    let made = boxes
        .into_iter()
        .rfind(|b| b.item.anchor_path == block.path)
        .ok_or_else(|| DocxError::TargetNotFound(block.path.clone()))?;
    batch.outcome.created_paths.push(made.item.target);
    Ok(out)
}

pub(crate) fn apply_delete_textbox(
    batch: &mut Batch<'_>,
    xml: &str,
    target: &str,
) -> Result<String, DocxError> {
    let (_, boxes) = scan(xml, batch.main)?;
    let b = boxes
        .into_iter()
        .find(|b| b.item.target == target.trim())
        .ok_or_else(|| DocxError::TargetNotFound(format!("text box {target}")))?;
    let mut spans = if let Some(range) = b.sole_container {
        vec![range]
    } else {
        [b.choice_shape, b.fallback_shape]
            .into_iter()
            .flatten()
            .collect()
    };
    if spans.is_empty() {
        return invalid(format!("{target} has no enclosing shape"));
    }
    spans.sort_by_key(|s| s.start);
    spans.dedup();
    crate::sdt::guard_block_edit(xml, batch.main, batch.root, &b.item.anchor_path, &spans[0])?;
    crate::orphan_gc::record_spans(batch, xml, &spans)?;
    Ok(splice(
        xml,
        spans.into_iter().map(|s| (s, String::new())).collect(),
    ))
}
