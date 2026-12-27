//! Edits of characters inside paragraphs: `ReplaceText` and `FormatSpan`. Only the runs that hold an
//! edited character are rewritten; every other unit of the paragraph is copied as written.

use super::*;
use regex::{Captures, Regex, RegexBuilder};
use std::collections::BTreeMap;

/// What to look for, and which match counts (`None`: every one).
pub(super) struct Find<'a> {
    pub(super) text: &'a str,
    pub(super) regex: bool,
    pub(super) case_sensitive: bool,
    pub(super) match_index: Option<usize>,
}

impl Find<'_> {
    pub(super) fn compile(&self) -> Result<Regex, DocxError> {
        if self.text.is_empty() {
            return invalid("find is empty".into());
        }
        let pattern = match self.regex {
            true => self.text.to_string(),
            false => regex::escape(self.text),
        };
        let built = RegexBuilder::new(&pattern)
            .case_insensitive(!self.case_sensitive)
            .build();
        built.or_else(|e| invalid(format!("find {:?} is not a valid regex: {e}", self.text)))
    }

    /// Refuses a `match_index` past the `seen` matches of `scope`.
    fn check_index(&self, seen: usize, scope: &str) -> Result<(), DocxError> {
        match self.match_index.filter(|n| *n >= seen) {
            Some(n) => invalid(format!(
                "match_index {n} does not exist: {scope} has {seen} match(es) of {:?}",
                self.text
            )),
            None => Ok(()),
        }
    }
}

/// Which characters `FormatSpan` formats.
pub(super) enum Span<'a> {
    Found(Find<'a>),
    Chars(Range<usize>),
}

impl<'a> Span<'a> {
    pub(super) fn new(
        find: Option<Find<'a>>,
        start: Option<usize>,
        end: Option<usize>,
    ) -> Result<Self, DocxError> {
        match (find, start, end) {
            (Some(find), None, None) => Ok(Self::Found(find)),
            (None, Some(start), Some(end)) if start < end => Ok(Self::Chars(start..end)),
            (None, Some(start), Some(end)) => {
                invalid(format!("start_char {start} is not before end_char {end}"))
            }
            _ => invalid("format_span takes either find or both start_char and end_char".into()),
        }
    }
}

/// The text of a paragraph as the reader gives it, with the byte and the index into `Para::old` of
/// each character.
struct Shown {
    text: String,
    at: Vec<(usize, usize)>,
}

impl Shown {
    fn new(p: &Para) -> Self {
        let (mut text, mut at) = (String::new(), Vec::new());
        for (k, c) in p.old.iter().enumerate() {
            if p.page_chars.binary_search(&k).is_err() {
                at.push((text.len(), k));
                text.push(*c);
            }
        }
        Self { text, at }
    }

    /// The non-empty matches of `find` that count, as captures and the characters matched; `seen` is
    /// the number of matches so far.
    fn matches<'t>(
        &'t self,
        re: &Regex,
        find: &Find,
        seen: &mut usize,
    ) -> Vec<(Captures<'t>, Vec<usize>)> {
        let mut out = Vec::new();
        for caps in re.captures_iter(&self.text) {
            let range = caps.get_match().range();
            if range.is_empty() {
                continue;
            }
            if find.match_index.is_none_or(|n| n == *seen) {
                let byte = |b: usize| self.at.partition_point(|a| a.0 < b);
                let chars = &self.at[byte(range.start)..byte(range.end)];
                out.push((caps, chars.iter().map(|a| a.1).collect()));
            }
            *seen += 1;
        }
        out
    }
}

/// The character of the match `chars` its replacement goes before: the first one, or one further in
/// when a bookmark or comment inside the match would lose all its text otherwise. `None` when no
/// place keeps text in each of them.
fn place(p: &Para, chars: &[usize]) -> Option<usize> {
    let (first, end) = (*chars.first()?, chars.last()? + 1);
    let position = |span: &Range<usize>| {
        let unit = p.units.iter().find(|u| u.raw.contains(&span.start));
        unit.map(|u| u.chars.start)
    };
    let (mut from, mut to) = (first, end);
    for (name, id, span) in &p.markers {
        let Some(family) = name.strip_suffix("Start") else {
            continue;
        };
        let close = p.markers.iter().find(|(other, other_id, _)| {
            other.strip_suffix("End") == Some(family) && other_id == id
        });
        let range = position(span).zip(close.and_then(|c| position(&c.2)));
        if let Some((a, b)) = range.filter(|(a, b)| first <= *a && a < b && *b <= end) {
            (from, to) = (from.max(a), to.min(b));
        }
    }
    chars.iter().copied().find(|k| (from..to).contains(k))
}

/// One paragraph's characters to take out or format, and new text by the character it goes before.
struct Change<'a> {
    touched: Vec<bool>,
    new: BTreeMap<usize, String>,
    style: Option<&'a StyleRunPatch>,
}

impl Batch<'_> {
    pub(super) fn replace_text(
        &mut self,
        xml: &str,
        scope: Option<&str>,
        find: &Find,
        replace: &str,
    ) -> Result<String, DocxError> {
        let (re, replace) = (find.compile()?, replace.replace("\r\n", "\n"));
        let scope = scope.map_or(Ok(self.root.prefix().to_string()), canonical)?;
        let under = format!("{scope}/");
        let (found, paras) = scan_picked(xml, &self.part, self.root, true, HashMap::new(), |p| {
            p == scope || p.starts_with(&under)
        })?;
        if paras.is_empty() && scope != self.root.prefix() {
            return Err(DocxError::TargetNotFound(scope));
        }
        let (mut seen, mut changes) = (0, Vec::new());
        for (i, p) in &paras {
            let (path, shown) = (&found.blocks[*i].path, Shown::new(p));
            let mut change = Change {
                touched: vec![false; p.old.len()],
                new: BTreeMap::new(),
                style: None,
            };
            for (caps, chars) in shown.matches(&re, find, &mut seen) {
                let mut text = String::new();
                match find.regex {
                    true => caps.expand(&replace, &mut text),
                    false => text.push_str(&replace),
                }
                let old = caps.get_match().as_str();
                if text == old {
                    continue;
                }
                let unit = |k: &usize| &p.units[p.unit_of[*k]];
                let link = unit(&chars[0]).link;
                if let Some(k) = chars.iter().find(|k| unit(k).link != link) {
                    // the new text would be all in the link or all out of it
                    let at = unit(k).raw.start;
                    return Err(self.crossing(path, old.into(), at, "<w:hyperlink>"));
                }
                chars.iter().for_each(|k| change.touched[*k] = true);
                if text.is_empty() {
                    continue;
                }
                let Some(at) = place(p, &chars) else {
                    return invalid(format!(
                        "{path}: replacing {old:?} would leave a bookmark or comment inside it \
                         without text; replace the parts of it one by one"
                    ));
                };
                change.new.insert(at, text);
            }
            changes.push((*i, p, change));
        }
        find.check_index(seen, &scope)?;
        self.change_paragraphs(xml, &found, changes)
    }

    pub(super) fn format_span(
        &mut self,
        xml: &str,
        target: &str,
        span: &Span,
        style: &StyleRunPatch,
    ) -> Result<String, DocxError> {
        let path = canonical(target)?;
        let (found, paras) = scan_picked(xml, &self.part, self.root, true, HashMap::new(), |p| {
            p == path
        })?;
        let i = found.index(&path)?;
        let Some((_, p)) = paras.first() else {
            return invalid(format!("{path} is not a paragraph"));
        };
        let shown = Shown::new(p);
        let mut touched = vec![false; p.old.len()];
        match span {
            Span::Found(find) => {
                let mut seen = 0;
                for (_, chars) in shown.matches(&find.compile()?, find, &mut seen) {
                    chars.iter().for_each(|k| touched[*k] = true);
                }
                find.check_index(seen, &path)?;
            }
            Span::Chars(range) => match shown.at.get(range.clone()) {
                Some(chars) => chars.iter().for_each(|a| touched[a.1] = true),
                None => {
                    return invalid(format!(
                        "characters {}..{} are outside {path}, which has {}",
                        range.start,
                        range.end,
                        shown.at.len()
                    ))
                }
            },
        }
        let change = Change {
            touched,
            new: BTreeMap::new(),
            style: Some(style),
        };
        self.change_paragraphs(xml, &found, vec![(i, p, change)])
    }

    fn change_paragraphs(
        &mut self,
        xml: &str,
        found: &Scan,
        mut changes: Vec<(usize, &Para, Change)>,
    ) -> Result<String, DocxError> {
        changes.retain(|(_, _, change)| change.touched.contains(&true));
        if changes.is_empty() {
            return Ok(xml.to_string());
        }
        let blocks = changes.iter().map(|c| &found.blocks[c.0]);
        crate::sdt::guard_block_edits(xml, &self.part, self.root, blocks)?;
        let mut edits = Vec::new();
        for (i, p, change) in &changes {
            let block = &found.blocks[*i];
            edits.push((
                block.span.clone(),
                self.change_paragraph(xml, &block.path, p, change)?,
            ));
        }
        Ok(splice(xml, edits))
    }

    fn change_paragraph(
        &mut self,
        xml: &str,
        path: &str,
        p: &Para,
        change: &Change,
    ) -> Result<String, DocxError> {
        let hit = |unit: &&Unit| unit.chars.clone().any(|k| change.touched[k]);
        if let Some(unit) = p.units.iter().filter(hit).find(|u| u.run.is_none()) {
            let token = p.old[unit.chars.clone()].iter().collect();
            return Err(self.crossing(path, token, unit.raw.start, &unit.why));
        }
        let tracked = p.revised || self.track_all;
        // a cell's runs also take their look from the table style, which is not looked up
        let base = (!path.contains("/tbl[")).then(|| self.styles.para_props(p.style.as_deref()));
        let ppr = p.ppr.clone().map_or("", |r| &xml[r]);
        let mut emit = Emit::new(self, xml, p, p.tags(xml).0 + ppr);
        for unit in &p.units {
            let (link, wrap) = (unit.link.map(LinkOut::Orig), unit.ins);
            let Some(run) = unit.run.as_ref().filter(|_| hit(&unit)) else {
                emit.raw(link, wrap, &xml[unit.raw.clone()])?;
                continue;
            };
            let raw_rpr = &xml[run.rpr.clone()];
            let (live, record) = split_change(xml, run.rpr.clone());
            let styled = |style| {
                let old = Some(live.as_str()).filter(|l| !l.is_empty());
                crate::styles_edit::patch_rpr(old, &emit.batch.part, style)
            };
            let styled = change.style.map(styled).transpose()?;
            let read = |rpr| RunProps::read(rpr, &run.foreign);
            let look = styled.as_deref().map(read).transpose()?;
            let same = |new| (emit.batch.styles).same_look(&run.props, &new, base.as_ref());
            if tracked && look.is_some_and(same) {
                // a format that the run already shows is no revision
                emit.raw(link, wrap, &xml[unit.raw.clone()])?;
                continue;
            }
            let (open, joined) = emit.run_tags(run, wrap)?;
            for piece in &run.pieces {
                let (k, raw) = match piece {
                    Piece::Raw(raw) => (None, raw),
                    Piece::Ch(k, raw) => (Some(*k), raw),
                };
                // an element that is kept as written, or the character of a text element
                let raw = Some(&xml[raw.clone()]).filter(|r| !r.is_empty());
                let new = k.and_then(|k| change.new.get(&k));
                for c in new.map_or("", String::as_str).chars() {
                    let mode = if tracked { Mode::Ins } else { Mode::Text };
                    emit.put(mode, link.clone(), None, (&joined, &live), None, c)?;
                }
                let old = k.filter(|k| change.touched[*k]);
                let (mode, rpr, prev) = match (old, &styled) {
                    (None, _) => (Mode::Text, raw_rpr.to_string(), None),
                    (Some(_), Some(rpr)) => {
                        // with tracking off, text of a pending insertion records no new change
                        let quiet = !tracked || (wrap.is_some() && !emit.batch.track_all);
                        let prev = match record.clone() {
                            None if quiet || live == *rpr => None,
                            None => Some(PrevRpr::Fresh(live.clone())),
                            // one run holds one record: ours, from the look recorded first
                            Some(record) if emit.batch.track_all && live != *rpr => {
                                let old = crate::revisions::recorded_rpr(xml, record, "")?;
                                Some(PrevRpr::Fresh(old))
                            }
                            Some(record) => Some(PrevRpr::Record(record)),
                        };
                        (Mode::Text, rpr.clone(), prev)
                    }
                    (Some(_), None) if tracked => (Mode::Del, raw_rpr.to_string(), None),
                    (Some(_), None) => continue,
                };
                match (raw, k) {
                    (Some(raw), _) => {
                        emit.element(mode, link.clone(), wrap, (open, rpr), prev, raw)?
                    }
                    (None, Some(k)) => {
                        emit.put(mode, link.clone(), wrap, (open, &rpr), prev, p.old[k])?
                    }
                    (None, None) => {}
                }
            }
        }
        emit.finish()
    }
}
